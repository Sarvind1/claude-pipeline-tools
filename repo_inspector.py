"""
repo_inspector.py
=================
Helper script for Agent 1 (Repo Presenter).
Given a folder path, produces a structured report that Agent 1 uses to:
  - Understand the repo structure and purpose
  - Identify files that should be gitignored
  - Detect secrets / sensitive patterns
  - Know whether README and .gitignore already exist

Usage:
  python3 repo_inspector.py /path/to/repo

Output: plain text report printed to stdout (piped into Agent 1's prompt)
"""

import os
import sys
import re
import json

# ── Config ────────────────────────────────────────────────────────────────────

SKIP_DIRS = {".git", "__pycache__", "node_modules", "site-packages",
             ".venv", "venv", "env", "dist", "build", ".tox"}

# Files/patterns to flag for .gitignore
IGNORE_PATTERNS = {
    "extensions": {
        ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tiff", ".ico", ".svg",   # images
        ".xlsx", ".xls", ".csv",                                              # spreadsheets
        ".pdf",                                                               # PDFs
        ".zip", ".tar", ".gz", ".rar", ".7z",                                # archives
        ".db", ".sqlite", ".sqlite3",                                         # databases
        ".pyc", ".pyo",                                                       # compiled python
        ".log",                                                               # logs
        ".DS_Store",                                                          # macOS
    },
    "names": {
        ".env", ".env.local", ".env.production", ".env.development",
        "__pycache__", ".venv", "venv", "env",
        ".DS_Store", "Thumbs.db",
        "*.log",
    },
    # JSON files that are NOT config (i.e. data files, usually large)
    "json_data_min_kb": 50,   # JSON files > 50KB treated as data, not config
}

# Config JSONs that should NOT be gitignored
CONFIG_JSON_NAMES = {
    "package.json", "package-lock.json", "tsconfig.json", "jsconfig.json",
    ".eslintrc.json", ".prettierrc.json", "pyproject.toml", "composer.json",
    "appsettings.json", "manifest.json", "settings.json",
}

# Secret detection patterns
SECRET_PATTERNS = [
    (r'(?i)(api_key|apikey|api_secret)\s*=\s*["\']([^"\']{8,})["\']',  "API Key"),
    (r'(?i)(secret_key|secret)\s*=\s*["\']([^"\']{8,})["\']',          "Secret Key"),
    (r'(?i)(password|passwd|pwd)\s*=\s*["\']([^"\']{4,})["\']',        "Password"),
    (r'(?i)(access_token|auth_token|bearer)\s*=\s*["\']([^"\']{8,})["\']', "Token"),
    (r'(?i)(aws_access_key_id)\s*=\s*["\']([A-Z0-9]{16,})["\']',       "AWS Key"),
    (r'(?i)(aws_secret_access_key)\s*=\s*["\']([^"\']{20,})["\']',     "AWS Secret"),
    (r'sk-[a-zA-Z0-9]{32,}',                                            "OpenAI/Anthropic Key"),
    (r'ghp_[a-zA-Z0-9]{36}',                                            "GitHub Token"),
]

LARGE_FILE_KB = 500   # files > 500KB flagged as large
CODE_SAMPLE_CHARS = 2000   # chars to sample from each key code file
MAX_CODE_FILES = 6


# ── Helpers ───────────────────────────────────────────────────────────────────

def human_size(b):
    for unit in ("B", "KB", "MB", "GB"):
        if b < 1024:
            return f"{b:.1f} {unit}"
        b /= 1024
    return f"{b:.1f} GB"


def walk_repo(root):
    """Walk repo, yield (rel_path, abs_path, size_bytes, is_dir)."""
    entries = []
    base_depth = root.rstrip(os.sep).count(os.sep)
    for dirpath, dirs, files in os.walk(root):
        depth = dirpath.count(os.sep) - base_depth
        if depth > 6:
            dirs.clear()
            continue
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS]
        for fname in files:
            abs_path = os.path.join(dirpath, fname)
            rel_path = os.path.relpath(abs_path, root)
            try:
                size = os.path.getsize(abs_path)
            except OSError:
                size = 0
            entries.append((rel_path, abs_path, size, False))
    return entries


def detect_secrets(abs_path):
    """Scan a file for secret patterns. Returns list of (pattern_name, line_no)."""
    hits = []
    try:
        with open(abs_path, "r", encoding="utf-8", errors="ignore") as f:
            for lineno, line in enumerate(f, 1):
                # Skip obvious env var reads (os.environ.get)
                if "os.environ" in line or "os.getenv" in line:
                    continue
                for pattern, label in SECRET_PATTERNS:
                    if re.search(pattern, line):
                        hits.append((label, lineno))
                        break
    except OSError:
        pass
    return hits


def sample_code(abs_path, max_chars=CODE_SAMPLE_CHARS):
    try:
        with open(abs_path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read(max_chars)
    except OSError:
        return ""


# ── Main report ───────────────────────────────────────────────────────────────

def inspect(repo_path):
    repo_path = os.path.abspath(repo_path)
    if not os.path.isdir(repo_path):
        print(f"ERROR: Not a directory: {repo_path}")
        sys.exit(1)

    repo_name = os.path.basename(repo_path)
    entries   = walk_repo(repo_path)

    # Categorise
    large_files   = []
    secret_files  = []
    ignore_flags  = []   # (rel_path, reason)
    code_files    = []   # .py files for sampling
    readme_exists = False
    gitignore_exists = False
    git_initialized  = os.path.isdir(os.path.join(repo_path, ".git"))
    existing_gitignore = ""

    for rel, abs_p, size, _ in entries:
        fname = os.path.basename(rel)
        ext   = os.path.splitext(fname)[1].lower()

        if fname.lower() in ("readme.md", "readme.txt", "readme.rst"):
            readme_exists = True
        if fname == ".gitignore":
            gitignore_exists = True
            try:
                with open(abs_p) as f:
                    existing_gitignore = f.read()
            except OSError:
                pass

        # Large file check
        if size > LARGE_FILE_KB * 1024:
            large_files.append((rel, size))

        # Extension-based ignore flags
        if ext in IGNORE_PATTERNS["extensions"]:
            ignore_flags.append((rel, f"{ext} file ({human_size(size)})"))

        # Data JSON (large, not a known config)
        if ext == ".json" and fname not in CONFIG_JSON_NAMES:
            if size > IGNORE_PATTERNS["json_data_min_kb"] * 1024:
                ignore_flags.append((rel, f"large data JSON ({human_size(size)})"))

        # .env files
        if fname.startswith(".env"):
            ignore_flags.append((rel, "environment/secrets file"))

        # Secret scan (only text-ish files under 200KB)
        if ext in (".py", ".js", ".ts", ".env", ".yaml", ".yml", ".json", ".txt", ".sh", ".config") \
                and size < 200 * 1024:
            hits = detect_secrets(abs_p)
            if hits:
                secret_files.append((rel, hits))

        # Code files for sampling
        if ext == ".py":
            code_files.append((rel, abs_p, size))

    # Sort code files: entry points first, then by size desc
    priority_names = {"main.py", "app.py", "run.py", "lambda_function.py",
                      "lambda_handler.py", "index.py", "server.py", "streamlit_app.py"}
    code_files.sort(key=lambda x: (0 if os.path.basename(x[0]) in priority_names else 1, -x[2]))

    # ── Print report ──────────────────────────────────────────────────────────

    print(f"=== REPO INSPECTOR REPORT: {repo_name} ===")
    print(f"Path: {repo_path}")
    print(f"Git initialized: {git_initialized}")
    print(f"README exists: {readme_exists}")
    print(f".gitignore exists: {gitignore_exists}")
    print(f"Total files scanned: {len(entries)}")
    print()

    # Full file tree (capped at 80 entries)
    print("── FILE TREE ──")
    shown = 0
    for rel, _, size, _ in sorted(entries, key=lambda x: x[0]):
        if shown >= 80:
            print(f"  ... and {len(entries)-80} more files")
            break
        marker = "⚠" if size > LARGE_FILE_KB * 1024 else " "
        print(f"  {marker} {rel:<60} {human_size(size):>10}")
        shown += 1
    print()

    # Files to gitignore
    print("── FILES TO CONSIDER FOR .GITIGNORE ──")
    if ignore_flags:
        for rel, reason in ignore_flags:
            print(f"  • {rel}  [{reason}]")
    else:
        print("  None flagged.")
    print()

    # Large files
    print("── LARGE FILES (>500KB) ──")
    if large_files:
        for rel, size in sorted(large_files, key=lambda x: -x[1]):
            print(f"  • {rel}  ({human_size(size)})")
    else:
        print("  None.")
    print()

    # Secrets
    print("── POTENTIAL SECRETS / HARDCODED CREDENTIALS ──")
    if secret_files:
        for rel, hits in secret_files:
            for label, lineno in hits:
                print(f"  ⚠ {rel}  line {lineno}: {label}")
    else:
        print("  None detected.")
    print()

    # Existing .gitignore
    print("── EXISTING .GITIGNORE CONTENTS ──")
    if gitignore_exists and existing_gitignore.strip():
        print(existing_gitignore.strip())
    else:
        print("  (none)")
    print()

    # Code samples
    print("── CODE SAMPLES (for README generation) ──")
    for rel, abs_p, size in code_files[:MAX_CODE_FILES]:
        sample = sample_code(abs_p)
        truncated = len(sample) == CODE_SAMPLE_CHARS and size > CODE_SAMPLE_CHARS
        print(f"\n--- {rel} {'[truncated]' if truncated else ''} ---")
        print(sample)
    print()

    print("=== END OF REPORT ===")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python3 repo_inspector.py /path/to/repo")
        sys.exit(1)
    inspect(sys.argv[1])
