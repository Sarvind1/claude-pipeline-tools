"""
Multi-Agent Router for Folders_Report.xlsx
==========================================
Architecture (cheapest-first gating):

  GATE 0  Resume check     — inline, zero cost  → skip already-processed rows
  GATE 1  Duplicate check  — inline difflib      → Col F, skip if dup
  GATE 2  Python scan      — inline os.walk      → early exit if no .py files
  GATE 3  folder-validator — Haiku via claude CLI → Col G, skip if not Python repo
  GATE 4  repo-reviewer    — Sonnet via claude CLI → Col H + Col I

Uses `claude -p` (Claude Code CLI) — no ANTHROPIC_API_KEY needed.
Excel is written after EVERY row before moving on (resume-safe).

Usage:
  source .venv/bin/activate
  python3 router.py                      # full run
  python3 router.py --dry-run            # no API calls, no Excel writes (first 10 rows)
  python3 router.py --dry-run --limit 5  # dry run on first 5 rows only
  python3 router.py --limit 20           # live run, first 20 rows only
"""

import os
import sys
import time
import json
import difflib
import subprocess
import openpyxl
from datetime import datetime

# ── Config ────────────────────────────────────────────────────────────────────

EXCEL_PATH   = "/Users/teq-admin/Downloads/teq-admin_Folders_Report.xlsx"
FOLDERS_ROOT = "/Users/teq-admin"
LOG_PATH     = "/Users/teq-admin/Downloads/router_audit.jsonl"   # one JSON line per CLI call

# Model routing: cheap model for classification, capable model for analysis
MODEL_CLASSIFIER = "claude-haiku-4-5-20251001"   # folder-validator
MODEL_ANALYST    = "claude-sonnet-4-6"            # repo-reviewer

# Duplicate detection threshold (0–1). 0.85 = 85% name similarity triggers dup flag.
DUP_THRESHOLD = 0.85

# Max tokens passed to repo-reviewer (keep context lean)
MAX_FILE_CHARS = 12000  # chars sampled from .py files (increased to reduce truncation errors)
MAX_FILES_READ = 8      # max .py files to read per repo

# Retry config
MAX_RETRIES = 3
RETRY_DELAY = 5  # seconds


# ── Excel helpers ─────────────────────────────────────────────────────────────

def load_workbook():
    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb.active
    return wb, ws

def save_row(wb, ws, row, f_val, g_val, h_val, i_val):
    ws.cell(row, 6).value = f_val
    ws.cell(row, 7).value = g_val
    ws.cell(row, 8).value = h_val
    ws.cell(row, 9).value = i_val
    wb.save(EXCEL_PATH)


# ── GATE 1: Duplicate detection (no LLM) ─────────────────────────────────────

def is_duplicate(current_name, current_size, prev_name, prev_size):
    """Compare current row against previous row using name similarity + size."""
    if not prev_name:
        return False, "No"

    # Normalise: lowercase, strip common suffixes
    def normalise(s):
        return s.lower().strip()

    ratio = difflib.SequenceMatcher(
        None, normalise(current_name), normalise(prev_name)
    ).ratio()

    name_match = ratio >= DUP_THRESHOLD
    size_match = current_size == prev_size and current_size is not None

    if name_match or size_match:
        reason = []
        if name_match:
            reason.append(f"name similarity {ratio:.0%}")
        if size_match:
            reason.append("identical size")
        return True, f"Yes – likely duplicate ({', '.join(reason)})"

    return False, "No"


# ── GATE 2: Python file scan (no LLM) ────────────────────────────────────────

SKIP_DIRS = {
    ".venv", "venv", "env", "__pycache__", "node_modules",
    "site-packages", ".git", "dist", "build", ".tox", "eggs"
}

def find_python_files(folder_path, max_depth=5):
    """Return list of .py file paths, respecting depth limit and skip dirs."""
    py_files = []
    base_depth = folder_path.rstrip(os.sep).count(os.sep)

    for root, dirs, files in os.walk(folder_path):
        # Depth guard
        current_depth = root.count(os.sep) - base_depth
        if current_depth >= max_depth:
            dirs.clear()
            continue

        # Skip irrelevant dirs in-place
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS]

        # Skip if this root is itself a venv
        if os.path.exists(os.path.join(root, "pyvenv.cfg")):
            dirs.clear()
            continue

        for f in files:
            if f.endswith(".py"):
                py_files.append(os.path.join(root, f))

    return py_files

POSITIVE_SIGNALS = {"requirements.txt", "setup.py", "pyproject.toml",
                    "setup.cfg", "Pipfile", "main.py", "app.py",
                    "run.py", "lambda_function.py", "lambda_handler.py"}

def has_project_signals(folder_path):
    """Check for common Python project entry-point files."""
    try:
        entries = set(os.listdir(folder_path))
        return bool(entries & POSITIVE_SIGNALS)
    except OSError:
        return False


# ── GATE 3: folder-validator (Haiku) ─────────────────────────────────────────

FOLDER_VALIDATOR_SYSTEM = """You are a Python repository validator.
Given a folder path, a list of Python files found in it, and optional project signals,
decide whether this is a valid Python CODE repository (not just a venv, data dump, or scratch folder).

Rules:
- A valid Python repo has meaningful .py files that form an application or library.
- Virtual environments (.venv/venv/env with pyvenv.cfg) are NOT repos.
- Folders with only auto-generated files (__init__.py alone, migrations only) are borderline.
- Folders with requirements.txt / setup.py / pyproject.toml AND .py files = strong yes.

Respond in this exact format (two lines only):
VERDICT: Yes  OR  VERDICT: No
REASON: <one sentence>"""

def write_audit(entry: dict):
    """Append one JSON line to the audit log."""
    with open(LOG_PATH, "a", encoding="utf-8") as f:
        f.write(json.dumps(entry) + "\n")


def call_claude_cli(prompt, model, gate, folder):
    """Call claude CLI in print mode. Logs every call to router_audit.jsonl."""
    started_at = datetime.utcnow().isoformat()
    t0 = time.monotonic()

    try:
        result = subprocess.run(
            ["claude", "-p", "--model", model],
            input=prompt,
            capture_output=True,
            text=True,
            timeout=120
        )
        elapsed = round(time.monotonic() - t0, 2)

        if result.returncode != 0:
            err = result.stderr.strip() or "non-zero exit code"
            write_audit({
                "ts": started_at, "gate": gate, "folder": folder,
                "model": model, "status": "error", "error": err,
                "elapsed_s": elapsed,
                "prompt_chars": len(prompt), "output_chars": 0
            })
            raise RuntimeError(err)

        output = result.stdout.strip()
        write_audit({
            "ts": started_at, "gate": gate, "folder": folder,
            "model": model, "status": "ok", "elapsed_s": elapsed,
            "prompt_chars": len(prompt), "output_chars": len(output),
            "output": output          # full response stored for audit
        })
        return output

    except subprocess.TimeoutExpired:
        elapsed = round(time.monotonic() - t0, 2)
        write_audit({
            "ts": started_at, "gate": gate, "folder": folder,
            "model": model, "status": "timeout", "elapsed_s": elapsed,
            "prompt_chars": len(prompt), "output_chars": 0
        })
        raise RuntimeError("claude CLI timed out")


def call_folder_validator(folder_name, py_files, has_signals):
    file_list = "\n".join(
        f"  {os.path.relpath(f, FOLDERS_ROOT)}" for f in py_files[:20]
    )
    if len(py_files) > 20:
        file_list += f"\n  ... and {len(py_files) - 20} more .py files"

    prompt = (
        f"{FOLDER_VALIDATOR_SYSTEM}\n\n"
        f"Folder: {folder_name}\n"
        f"Python files found ({len(py_files)} total):\n{file_list}\n"
        f"Project signals (requirements.txt / setup.py / etc.): {'Yes' if has_signals else 'No'}"
    )

    for attempt in range(MAX_RETRIES):
        try:
            text = call_claude_cli(prompt, MODEL_CLASSIFIER, gate="G3_folder_validator", folder=folder_name)
            verdict_line = next((l for l in text.splitlines() if l.startswith("VERDICT:")), "")
            reason_line  = next((l for l in text.splitlines() if l.startswith("REASON:")), "")
            verdict = "Yes" if "yes" in verdict_line.lower() else "No"
            reason  = reason_line.replace("REASON:", "").strip()
            return f"{verdict} – {reason}"
        except Exception as e:
            if attempt < MAX_RETRIES - 1:
                time.sleep(RETRY_DELAY)
            else:
                return f"Error – {e}"


# ── GATE 4: repo-reviewer (Sonnet) ───────────────────────────────────────────

REPO_REVIEWER_SYSTEM = """You are a senior software engineer reviewing a Python repository.
You will be given the folder name, the folder-validator's assessment, and samples from key Python files.

Answer two questions concisely:
1. What does this repo do? (1–2 sentences, focus on purpose and key functionality)
2. Is the code itself correct and complete? Judge the CODE QUALITY only — not runtime environment.

Rules for question 2:
- ASSUME environment variables (API keys, DB URLs, AWS credentials) are set at runtime. Do NOT penalise for missing env vars.
- ASSUME external services (AWS Lambda, NetSuite, SharePoint, PostgreSQL, Playwright) are available in the deployment environment. Do NOT penalise for external dependencies.
- Judge: syntax correctness, logic soundness, whether functions are complete (not stubbed out), whether imports resolve within the repo.
- Use "Yes" if code is syntactically correct, logic is sound, and functions appear complete.
- Use "Partial" only if you see actual code issues: broken logic, incomplete functions, clear bugs, missing internal imports.
- Use "No" only if there are definitive syntax errors or the code is clearly non-functional.
- Use "Unclear" only if the sample is too small to judge — and say why.

Respond in this exact format (two lines only):
WHAT: <1-2 sentences>
WORKING: Yes|Partial|No|Unclear – <brief reason focused on code quality, not environment>"""

def sample_file_content(py_files):
    """Read a sample of code from the most relevant .py files."""
    # Prioritise entry-point files
    priority = ["main.py", "app.py", "run.py", "lambda_function.py", "lambda_handler.py"]
    sorted_files = sorted(
        py_files,
        key=lambda f: (0 if os.path.basename(f) in priority else 1, os.path.getsize(f)),
        reverse=False
    )[:MAX_FILES_READ]

    samples = []
    total_chars = 0
    for fpath in sorted_files:
        if total_chars >= MAX_FILE_CHARS:
            break
        try:
            with open(fpath, "r", encoding="utf-8", errors="ignore") as fh:
                content = fh.read(MAX_FILE_CHARS - total_chars)
            rel = os.path.relpath(fpath, FOLDERS_ROOT)
            samples.append(f"# --- {rel} ---\n{content}")
            total_chars += len(content)
        except OSError:
            continue

    return "\n\n".join(samples)

def call_repo_reviewer(folder_name, validator_verdict, py_files):
    code_sample = sample_file_content(py_files)

    prompt = (
        f"{REPO_REVIEWER_SYSTEM}\n\n"
        f"Folder: {folder_name}\n"
        f"folder-validator says: {validator_verdict}\n\n"
        f"Code sample:\n{code_sample}"
    )

    for attempt in range(MAX_RETRIES):
        try:
            text = call_claude_cli(prompt, MODEL_ANALYST, gate="G4_repo_reviewer", folder=folder_name)
            what_line    = next((l for l in text.splitlines() if l.startswith("WHAT:")), "")
            working_line = next((l for l in text.splitlines() if l.startswith("WORKING:")), "")
            what    = what_line.replace("WHAT:", "").strip()
            working = working_line.replace("WORKING:", "").strip()
            return what, working
        except Exception as e:
            if attempt < MAX_RETRIES - 1:
                time.sleep(RETRY_DELAY)
            else:
                return f"Error – {e}", f"Error – {e}"


# ── Main router loop ──────────────────────────────────────────────────────────

def main():
    # ── CLI args ──────────────────────────────────────────────────────────────
    dry_run = "--dry-run" in sys.argv
    limit   = None
    for arg in sys.argv[1:]:
        if arg.startswith("--limit="):
            limit = int(arg.split("=")[1])
        elif arg == "--limit" and sys.argv.index(arg) + 1 < len(sys.argv):
            try:
                limit = int(sys.argv[sys.argv.index(arg) + 1])
            except (ValueError, IndexError):
                pass

    if dry_run:
        limit = limit or 10
        print("=" * 60)
        print("DRY RUN MODE — no API calls, no Excel writes")
        print(f"Processing first {limit} unprocessed rows only")
        print("=" * 60 + "\n")
    else:
        # Verify claude CLI is reachable
        try:
            subprocess.run(["claude", "--version"], capture_output=True, check=True)
        except (FileNotFoundError, subprocess.CalledProcessError):
            print("ERROR: 'claude' CLI not found. Make sure Claude Code is installed.")
            sys.exit(1)

    wb, ws = load_workbook()
    total_rows = ws.max_row - 1  # exclude header

    stats = {"skipped_resume": 0, "skipped_dup": 0, "skipped_no_py": 0,
             "not_python_repo": 0, "reviewed": 0, "errors": 0}

    prev_name   = None
    prev_size   = None
    rows_run    = 0     # counts rows actually processed (not resumed)

    if not dry_run:
        print(f"Starting router — {total_rows} rows to process\n")

    for row in range(2, ws.max_row + 1):
        row_num   = ws.cell(row, 1).value
        folder    = ws.cell(row, 2).value
        size      = ws.cell(row, 5).value
        col_f     = ws.cell(row, 6).value

        if not folder:
            prev_name, prev_size = None, None
            continue

        folder_path = os.path.join(FOLDERS_ROOT, folder)

        # ── GATE 0: Resume — already processed ───────────────────────────────
        if col_f is not None:
            stats["skipped_resume"] += 1
            prev_name, prev_size = folder, size
            if not dry_run:
                print(f"  [{row_num:>3}] {folder:<40} SKIP (already done)")
            continue

        # Respect --limit (counts unprocessed rows only)
        if limit and rows_run >= limit:
            continue

        rows_run += 1
        print(f"\n{'─'*60}")
        print(f"  Row {row_num} | {folder}")
        print(f"{'─'*60}")

        # ── GATE 1: Duplicate check (inline, no LLM) ─────────────────────────
        is_dup, f_val = is_duplicate(folder, size, prev_name, prev_size)
        prev_name, prev_size = folder, size

        print(f"  GATE 1 — Duplicate check")
        print(f"           Prev: {prev_name!r}  |  Curr: {folder!r}")
        print(f"           Result → Col F = {f_val!r}")

        if is_dup:
            print(f"  ✖ STOPPED at Gate 1 — duplicate, skipping G/H/I")
            if not dry_run:
                save_row(wb, ws, row, f_val,
                         "Skipped (duplicate)", "Skipped (duplicate)", "Skipped (duplicate)")
            stats["skipped_dup"] += 1
            continue

        # ── GATE 2: Python file scan (inline, no LLM) ────────────────────────
        print(f"\n  GATE 2 — Python file scan")
        if not os.path.isdir(folder_path):
            print(f"           Folder not found on disk: {folder_path}")
            print(f"  ✖ STOPPED at Gate 2 — missing folder")
            if not dry_run:
                save_row(wb, ws, row, f_val,
                         "No – folder not found on disk", "N/A", "N/A")
            continue

        py_files = find_python_files(folder_path)
        signals  = has_project_signals(folder_path)
        print(f"           .py files found: {len(py_files)}")
        print(f"           Project signals (requirements.txt etc.): {signals}")
        if py_files:
            for pf in py_files[:5]:
                print(f"             • {os.path.relpath(pf, FOLDERS_ROOT)}")
            if len(py_files) > 5:
                print(f"             ... and {len(py_files)-5} more")

        if not py_files:
            print(f"  ✖ STOPPED at Gate 2 — no .py files, Col G = 'No – no Python files found'")
            if not dry_run:
                save_row(wb, ws, row, f_val,
                         "No – no Python files found",
                         "N/A – not a Python repo", "N/A – not a Python repo")
            stats["skipped_no_py"] += 1
            continue

        # ── GATE 3: folder-validator (Haiku) ─────────────────────────────────
        print(f"\n  GATE 3 — folder-validator ({MODEL_CLASSIFIER})")
        if dry_run:
            g_val = f"[DRY RUN] Would call Haiku with {len(py_files)} .py files"
            print(f"           {g_val}")
            print(f"  → GATE 4 would run if Haiku returns Yes")
            continue

        g_val = call_folder_validator(folder, py_files, signals)
        is_valid_repo = g_val.lower().startswith("yes")
        print(f"           Result → Col G = {g_val!r}")

        if not is_valid_repo:
            print(f"  ✖ STOPPED at Gate 3 — not a valid Python repo")
            save_row(wb, ws, row, f_val, g_val,
                     "N/A – not a Python repo", "N/A – not a Python repo")
            stats["not_python_repo"] += 1
            continue

        # ── GATE 4: repo-reviewer (Sonnet) ───────────────────────────────────
        print(f"\n  GATE 4 — repo-reviewer ({MODEL_ANALYST})")
        h_val, i_val = call_repo_reviewer(folder, g_val, py_files)
        print(f"           Col H = {h_val!r}")
        print(f"           Col I = {i_val!r}")
        save_row(wb, ws, row, f_val, g_val, h_val, i_val)
        stats["reviewed"] += 1
        print(f"  ✔ Row complete — written to Excel")

    # ── Summary ──────────────────────────────────────────────────────────────
    print("\n" + "=" * 60)
    print("DRY RUN SUMMARY" if dry_run else "DONE")
    print(f"  Already done (resumed):  {stats['skipped_resume']}")
    print(f"  Duplicates skipped:      {stats['skipped_dup']}")
    print(f"  No Python files:         {stats['skipped_no_py']}")
    print(f"  Not a Python repo:       {stats['not_python_repo']}")
    print(f"  Fully reviewed:          {stats['reviewed']}")
    print(f"  Errors:                  {stats['errors']}")
    if dry_run:
        print(f"\n  Gates 3 & 4 were NOT called (dry run).")
        print(f"  Re-run without --dry-run to process for real.")
    else:
        print(f"\nResults saved to: {EXCEL_PATH}")


if __name__ == "__main__":
    main()
