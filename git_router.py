"""
git_router.py
=============
Excel-row router for pushing repos to GitHub.

Architecture:
  GATE 0  Resume check      — skip rows already fully processed
  GATE 1  Path validation   — verify folder exists on disk
  GATE 2  repo_inspector    — run helper script, build context for Agent 1
  GATE 3  Agent 1 (Haiku)   — Repo Presenter: README, .gitignore, commit msg → Col B
  GATE 4  Agent 2 (Sonnet)  — Git Pusher: init, create GitHub repo, push → Col C

GitHub auth: SSH via gh CLI (account: Sarvind1) — no token needed.
Audit log:   git_router_audit.jsonl

Usage:
  source .venv/bin/activate
  python3 git_router.py                      # full run
  python3 git_router.py --dry-run            # no changes, no pushes (first 5 rows)
  python3 git_router.py --dry-run --limit 3
  python3 git_router.py --limit 2            # live run, first N unprocessed rows
"""

import os
import sys
import json
import time
import subprocess
import openpyxl
from datetime import datetime

# ── Config ────────────────────────────────────────────────────────────────────

EXCEL_PATH     = "/Users/teq-admin/Downloads/Git_Folder_Paths_OG.xlsx"
INSPECTOR_PATH = "/Users/teq-admin/Downloads/repo_inspector.py"
LOG_PATH       = "/Users/teq-admin/Downloads/git_router_audit.jsonl"
REPOS_ROOT     = "/Users/teq-admin"   # Excel col A = folder name only

GITHUB_USER    = "Sarvind1"   # gh CLI authenticated account

MODEL_AGENT1   = "claude-haiku-4-5-20251001"   # Repo Presenter (fast, cheap)
MODEL_AGENT2   = "claude-sonnet-4-6"            # Git Pusher (needs reasoning)

MAX_RETRIES    = 3
RETRY_DELAY    = 5


# ── Excel helpers ─────────────────────────────────────────────────────────────

def load_wb():
    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb.active
    return wb, ws

def save_row(wb, ws, row, b_val, c_val):
    ws.cell(row, 2).value = b_val
    ws.cell(row, 3).value = c_val
    wb.save(EXCEL_PATH)

def save_col_b(wb, ws, row, b_val):
    ws.cell(row, 2).value = b_val
    wb.save(EXCEL_PATH)


# ── Audit log ─────────────────────────────────────────────────────────────────

def write_audit(entry):
    with open(LOG_PATH, "a", encoding="utf-8") as f:
        f.write(json.dumps(entry) + "\n")


# ── CLI call ──────────────────────────────────────────────────────────────────

def call_claude_cli(prompt, model, gate, folder, with_tools=False, cwd=None):
    """
    Call claude CLI in print mode.
    with_tools=True: enables Bash tool so agent can execute shell commands directly.
    """
    started_at = datetime.utcnow().isoformat()
    t0 = time.monotonic()

    cmd = ["claude", "-p", "--model", model]
    if with_tools:
        cmd += [
            "--allowedTools", "Bash",
            "--permission-mode", "bypassPermissions"
        ]

    try:
        result = subprocess.run(
            cmd,
            input=prompt,
            capture_output=True,
            text=True,
            timeout=300,
            cwd=cwd
        )
        elapsed = round(time.monotonic() - t0, 2)
        if result.returncode != 0:
            err = result.stderr.strip() or "non-zero exit code"
            write_audit({"ts": started_at, "gate": gate, "folder": folder,
                         "model": model, "status": "error", "error": err, "elapsed_s": elapsed})
            raise RuntimeError(err)
        output = result.stdout.strip()
        write_audit({"ts": started_at, "gate": gate, "folder": folder,
                     "model": model, "status": "ok", "elapsed_s": elapsed,
                     "prompt_chars": len(prompt), "output_chars": len(output),
                     "output": output})
        return output
    except subprocess.TimeoutExpired:
        elapsed = round(time.monotonic() - t0, 2)
        write_audit({"ts": started_at, "gate": gate, "folder": folder,
                     "model": model, "status": "timeout", "elapsed_s": elapsed})
        raise RuntimeError("claude CLI timed out")


# ── GATE 2: repo_inspector ────────────────────────────────────────────────────

def run_inspector(folder_path):
    """Run repo_inspector.py and return its stdout report."""
    result = subprocess.run(
        [sys.executable, INSPECTOR_PATH, folder_path],
        capture_output=True, text=True, timeout=60
    )
    if result.returncode != 0:
        raise RuntimeError(f"repo_inspector failed: {result.stderr.strip()}")
    return result.stdout


# ── GATE 3: Agent 1 — Repo Presenter ─────────────────────────────────────────

AGENT1_PROMPT = """You are a senior software engineer preparing a code repository for GitHub publication.
You have Bash tool access to read and edit files directly.

Repo path: {folder_path}

You will receive a REPO INSPECTOR REPORT with the file tree, flagged files, detected secrets, and code samples.

Execute ALL of the following tasks IN ORDER:

## 1. Read key files
Use Bash to read the full content of any files flagged for secrets before editing them.

## 2. Remove hardcoded secrets
For EVERY secret/credential found in the inspector report:
- Open the file with Bash
- Replace the hardcoded value with os.environ.get("VAR_NAME")
- Use a descriptive env var name (e.g. AWS_ACCESS_KEY_ID, SLACK_TOKEN, REDSHIFT_PASSWORD)
- Save the file
- Also add `import os` at the top if not already present

Example transformation:
  BEFORE: api_key = "sk-abc123xyz"
  AFTER:  api_key = os.environ.get("ANTHROPIC_API_KEY")

Do this for ALL flagged files. Do not leave any hardcoded secrets in the codebase.

## 3. Create .env.example
Create a file at {folder_path}/.env.example listing all env vars you just introduced:
  AWS_ACCESS_KEY_ID=your_value_here
  SLACK_TOKEN=your_value_here
  etc.
If no secrets were removed, still create a minimal .env.example with a comment.

## 4. Write README.md
Write a complete README.md to {folder_path}/README.md:
- Project title and 2-3 sentence description
- Key features (bullet points)
- Tech stack / dependencies
- Setup instructions including: copy .env.example to .env and fill in values
- Usage example

## 5. Write .gitignore
Write a complete .gitignore to {folder_path}/.gitignore covering:
- All flagged files/extensions from the inspector report
- Standard Python: __pycache__/, *.pyc, .venv/, venv/, env/, *.egg-info/, dist/, build/
- Secrets: .env, .env.*, *.env, creds.txt, credentials*, *secret*
- OS: .DS_Store, Thumbs.db
- Large data files specific to this repo

## 6. Output structured summary
After completing all tasks above, output EXACTLY this format (nothing before COMMIT_MESSAGE):

COMMIT_MESSAGE
<one-line commit message, max 72 chars>

GITHUB_REPO_NAME
<meaningful-repo-name-in-lowercase-with-hyphens>

SECRETS_REMOVED
<list of files edited and what was replaced, or "None">

SUMMARY
<2-3 sentences: what you did, what the repo does, confirmation that git history was wiped>

--- INSPECTOR REPORT BELOW ---
{inspector_report}"""


def call_agent1(inspector_report, folder_name, folder_path):
    prompt = AGENT1_PROMPT.format(
        folder_path=folder_path,
        inspector_report=inspector_report
    )
    return call_claude_cli(
        prompt, MODEL_AGENT1,
        gate="G3_agent1_presenter", folder=folder_name,
        with_tools=True, cwd=folder_path
    )


def parse_agent1_output(output):
    """
    Agent 1 now writes files directly via Bash tools.
    We only parse the structured summary lines from its text output.
    """
    def extract_next_line(tag):
        """Get the first non-empty line AFTER the tag line."""
        lines = output.splitlines()
        for i, line in enumerate(lines):
            if line.strip() == tag or line.strip().startswith(tag):
                inline = line.strip()[len(tag):].strip()
                if inline:
                    return inline
                for j in range(i + 1, min(i + 5, len(lines))):
                    val = lines[j].strip()
                    if val and not val.startswith("#"):
                        return val
        return ""

    commit    = extract_next_line("COMMIT_MESSAGE")
    repo_name = extract_next_line("GITHUB_REPO_NAME")
    secrets   = extract_next_line("SECRETS_REMOVED") or extract_next_line("SECRETS_WARNING")
    summary   = extract_next_line("SUMMARY")

    return commit, repo_name, secrets, summary



# ── GATE 4: Agent 2 — Git Pusher (claude -p with Bash tools) ─────────────────

AGENT2_PROMPT = """You are a DevOps engineer pushing a local repository to GitHub.

GitHub auth: SSH via `gh` CLI, account: {github_user}. Already authenticated — no setup needed.
Working directory: {folder_path}
Commit message: {commit_message}
Suggested repo name: {repo_slug}
Agent 1 summary: {summary}

Execute these steps using Bash commands:

1. Check git status: `git -C "{folder_path}" status`
   - If not a git repo: `git -C "{folder_path}" init && git -C "{folder_path}" checkout -b main`
   - If already a repo: `git -C "{folder_path}" checkout -B main`

2. Stage all files: `git -C "{folder_path}" add .`

3. Commit: `git -C "{folder_path}" commit -m "{commit_message}"`
   - If "nothing to commit", continue anyway.

4. Check for existing remote: `git -C "{folder_path}" remote -v`
   - If NO remote: create repo and push in one shot:
     `gh repo create {github_user}/{repo_slug} --public --source="{folder_path}" --remote=origin --push`
     If that fails because repo already exists, add remote and push:
     `git -C "{folder_path}" remote add origin git@github.com:{github_user}/{repo_slug}.git`
     `git -C "{folder_path}" push -u origin main`
   - If remote EXISTS: `git -C "{folder_path}" push -u origin main`
     If push rejected (non-fast-forward): `git -C "{folder_path}" pull --rebase origin main` then push again.

5. IF the push is rejected by GitHub push protection (error mentions "secret scanning" or "GH013"):
   This means old git commits contain hardcoded secrets. Fix by wiping history and re-pushing:
   a. `rm -rf "{folder_path}/.git"`
   b. `git -C "{folder_path}" init && git -C "{folder_path}" checkout -b main`
   c. `git -C "{folder_path}" add .`
   d. `git -C "{folder_path}" commit -m "{commit_message}"`
   e. `gh repo create {github_user}/{repo_slug} --public --source="{folder_path}" --remote=origin --push`
      If repo already exists: add remote and force-push (safe here — we intentionally wiped history):
      `git -C "{folder_path}" remote add origin git@github.com:{github_user}/{repo_slug}.git`
      `git -C "{folder_path}" push --force -u origin main`

6. Get the final URL: `gh repo view {github_user}/{repo_slug} --json url -q .url`

Report each command and its key output as you go.

End your response with exactly one of:
RESULT: SUCCESS - <github_url>
RESULT: FAILED - <reason>"""


def call_agent2(folder_path, commit_message, summary, folder_name, repo_name=None):
    repo_slug = repo_name or folder_name.lower().replace(" ", "-").replace("_", "-")
    safe_msg  = commit_message.replace('"', '\\"') if commit_message else f"Initial commit: {folder_name}"

    prompt = AGENT2_PROMPT.format(
        github_user=GITHUB_USER,
        folder_path=folder_path,
        commit_message=safe_msg,
        summary=summary or "",
        repo_slug=repo_slug
    )
    return call_claude_cli(
        prompt, MODEL_AGENT2,
        gate="G4_agent2_pusher", folder=folder_name,
        with_tools=True, cwd=folder_path
    )


# ── Main router loop ──────────────────────────────────────────────────────────

def normalise_path(raw):
    """Col A contains folder name only — prepend REPOS_ROOT."""
    if not raw:
        return raw
    raw = str(raw).strip()
    # If someone accidentally pastes a full path, use it as-is
    if raw.startswith("/"):
        return raw
    return os.path.join(REPOS_ROOT, raw)


def main():
    # ── CLI args ──────────────────────────────────────────────────────────────
    dry_run = "--dry-run" in sys.argv
    limit   = None
    args = sys.argv[1:]
    for i, arg in enumerate(args):
        if arg == "--limit" and i + 1 < len(args):
            try: limit = int(args[i + 1])
            except ValueError: pass
        elif arg.startswith("--limit="):
            try: limit = int(arg.split("=")[1])
            except ValueError: pass

    if dry_run:
        limit = limit or 5
        print("=" * 60)
        print("DRY RUN — no files written, no git commands executed")
        print(f"Processing first {limit} unprocessed rows")
        print("=" * 60 + "\n")
    else:
        try:
            subprocess.run(["claude", "--version"], capture_output=True, check=True)
            subprocess.run(["gh", "auth", "status"], capture_output=True, check=True)
        except (FileNotFoundError, subprocess.CalledProcessError) as e:
            print(f"ERROR: Pre-flight check failed: {e}")
            sys.exit(1)

    wb, ws = load_wb()
    total  = ws.max_row - 1
    done   = 0

    print(f"git_router — {total} rows in {EXCEL_PATH}\n")

    for row in range(2, ws.max_row + 1):
        raw_path = ws.cell(row, 1).value
        col_b    = ws.cell(row, 2).value
        col_c    = ws.cell(row, 3).value

        if not raw_path:
            continue

        folder_path = normalise_path(raw_path)
        folder_name = os.path.basename(folder_path)

        # ── GATE 0: Resume ────────────────────────────────────────────────────
        if col_b and col_c:
            print(f"  SKIP (done): {folder_name}")
            continue

        if limit and done >= limit:
            continue

        done += 1
        print(f"\n{'═'*60}")
        print(f"  Row {row} | {folder_name}")
        print(f"{'═'*60}")

        # ── GATE 1: Path check ────────────────────────────────────────────────
        print(f"  GATE 1 — Path check: {folder_path}")
        if not os.path.isdir(folder_path):
            msg = f"ERROR – folder not found: {folder_path}"
            print(f"  ✖ {msg}")
            save_row(wb, ws, row, msg, msg)
            continue
        print(f"  ✓ Folder exists")

        # ── GATE 2: repo_inspector ────────────────────────────────────────────
        print(f"\n  GATE 2 — Running repo_inspector...")
        if dry_run:
            print(f"  [DRY RUN] Would run: python3 repo_inspector.py {folder_path}")
            print(f"  [DRY RUN] Skipping Gates 3 & 4")
            continue
        try:
            inspector_report = run_inspector(folder_path)
            print(f"  ✓ Inspector report: {len(inspector_report)} chars")
        except Exception as e:
            msg = f"ERROR – inspector failed: {e}"
            print(f"  ✖ {msg}")
            save_row(wb, ws, row, msg, "Not attempted")
            continue

        # ── GATE 3: Agent 1 — Repo Presenter (reads/edits files directly) ───────
        print(f"\n  GATE 3 — Agent 1 ({MODEL_AGENT1} + Bash): preparing repo & removing secrets...")
        try:
            agent1_raw = call_agent1(inspector_report, folder_name, folder_path)
            commit_msg, repo_name, secrets_removed, summary = parse_agent1_output(agent1_raw)

            # Fallback repo name: slugify folder name
            if not repo_name:
                repo_name = folder_name.lower().replace(" ", "-").replace("_", "-")

            print(f"  ✓ Commit msg: {commit_msg!r}")
            print(f"  ✓ GitHub repo name: {repo_name!r}")
            if secrets_removed and secrets_removed.lower() != "none":
                print(f"  ✓ Secrets removed: {secrets_removed[:80]}")
            else:
                print(f"  ✓ No secrets found")

            # Save Agent 1's summary to Col B immediately
            col_b_value = f"Repo: {repo_name} | Commit: {commit_msg} | {summary}"
            if secrets_removed and secrets_removed.lower() != "none":
                col_b_value += f" | Secrets removed: {secrets_removed}"
            save_col_b(wb, ws, row, col_b_value)

        except Exception as e:
            msg = f"ERROR – Agent 1 failed: {e}"
            print(f"  ✖ {msg}")
            save_row(wb, ws, row, msg, "Not attempted")
            continue

        # ── GATE 4: Agent 2 — Git Pusher ──────────────────────────────────────
        print(f"\n  GATE 4 — Agent 2 ({MODEL_AGENT2} + Bash): pushing to GitHub...")
        try:
            agent2_out = call_agent2(folder_path, commit_msg, summary, folder_name, repo_name)
            result_line = next(
                (l for l in agent2_out.splitlines() if l.startswith("RESULT:")),
                "RESULT: UNKNOWN — check audit log"
            )
            print(f"  {result_line}")
            col_c_value = agent2_out[:1000]
            save_row(wb, ws, row, col_b_value, col_c_value)
            print(f"  ✔ Row complete — written to Excel")

        except Exception as e:
            msg = f"RESULT: FAILED - {e}"
            print(f"  ✖ {msg}")
            save_row(wb, ws, row, col_b_value, msg)

    # ── Summary ───────────────────────────────────────────────────────────────
    print(f"\n{'='*60}")
    print("DRY RUN COMPLETE" if dry_run else "DONE")
    print(f"Rows processed: {done}")
    if not dry_run:
        print(f"Audit log: {LOG_PATH}")
        print(f"Excel: {EXCEL_PATH}")


if __name__ == "__main__":
    main()
