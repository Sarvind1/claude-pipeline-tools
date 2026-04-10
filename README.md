# Claude Pipeline Tools

A collection of Python utilities for automated analysis and GitHub publication of code repositories using the Claude API and Excel-based workflows.

## Overview

This project provides a pipeline for:
- **Repository scanning** — inspect Python projects for structure, secrets, and code quality
- **Batch processing** — manage Excel-based workflows for analyzing multiple folders
- **GitHub automation** — prepare repos for publication and push to GitHub with metadata

## Key Features

- **Multi-agent routing** — cheapest-first gating with Haiku for classification and Sonnet for analysis
- **Secret detection** — identify hardcoded credentials using regex patterns
- **Duplicate detection** — skip near-duplicate folders using fuzzy name matching
- **Resume-safe processing** — Excel is written after every row, allowing interruption and resumption
- **Audit logging** — JSON-line audit logs for all API calls and operations
- **Automated git handling** — initializes repos, creates GitHub repos, handles push protection

## Tech Stack

- **Python 3.7+**
- **Dependencies**: `openpyxl` (Excel handling), `subprocess` (CLI integration)
- **Claude AI**: Uses `claude` CLI (Claude Code) for LLM calls
- **Git**: Uses `gh` CLI for GitHub operations

## Project Files

| File | Purpose |
|------|---------|
| `router.py` | Main router for analyzing folders (4 gates: resume, duplicates, Python scan, validation, review) |
| `git_router.py` | Secondary router for pushing repos to GitHub (Agent 1: Repo Presenter, Agent 2: Git Pusher) |
| `process_rows.py` | Legacy row orchestrator with inline repo analysis |
| `repo_inspector.py` | Helper script that scans a folder and generates a detailed report (file tree, secrets, code samples) |
| `generate_folders_excel.py` | Utility to generate initial Excel report from file system |

## Setup

### Prerequisites

- Python 3.7+
- Claude Code CLI installed (`claude --version`)
- GitHub CLI authenticated (`gh auth status`)

### Installation

```bash
# Clone the repository
git clone https://github.com/your-username/claude-pipeline-tools.git
cd claude-pipeline-tools

# Create virtual environment
python3 -m venv .venv
source .venv/bin/activate

# Install dependencies
pip install openpyxl
```

### Configuration

No secrets or environment variables are required—the tools use the `claude` CLI which is already authenticated.

For direct API usage, copy `.env.example` to `.env` and fill in any credentials:
```bash
cp .env.example .env
# Edit .env with your credentials if extending the project
```

## Usage

### 1. Generate Initial Folder Report

```bash
source .venv/bin/activate
python3 generate_folders_excel.py
```

Outputs: `Folders_Report.xlsx` with folder metadata.

### 2. Analyze Repositories

```bash
python3 router.py                    # Full analysis run
python3 router.py --dry-run          # Test first 10 rows
python3 router.py --limit 20         # Process first 20 rows
```

**Processing gates:**
- **GATE 0**: Resume check (skip already processed)
- **GATE 1**: Duplicate detection (name similarity + size)
- **GATE 2**: Python file scan (has .py files?)
- **GATE 3**: Folder validation (Haiku) — is it a real Python repo?
- **GATE 4**: Code review (Sonnet) — what does it do? Is it working?

Results are written to `Folders_Report.xlsx` columns F–I.

### 3. Push Repositories to GitHub

Requires an Excel file with folder paths (e.g., `Git_Folder_Paths.xlsx`):

```bash
python3 git_router.py                # Full push run
python3 git_router.py --dry-run      # Test first 5 rows
python3 git_router.py --limit 2      # Push first 2 unprocessed repos
```

**Processing gates:**
- **GATE 0**: Resume check
- **GATE 1**: Folder exists check
- **GATE 2**: Run `repo_inspector.py` to analyze repo
- **GATE 3**: Agent 1 (Haiku) — prepare repo (README, .gitignore, commit message)
- **GATE 4**: Agent 2 (Sonnet) — git init, create GitHub repo, push

Results are written to Excel columns B–C with commit messages and GitHub URLs.

### 4. Inspect a Single Repository

```bash
python3 repo_inspector.py /path/to/repo
```

Outputs a detailed report including:
- File tree
- Files to gitignore
- Detected secrets (if any)
- Code samples from Python files

## Architecture

### Router Gates (Cheapest-First)

Each router uses **nested gates** to minimize API costs:

1. **Inline checks** (zero cost) — resume, duplicates, file scans
2. **Haiku classification** (cheap) — folder validator
3. **Sonnet analysis** (expensive) — repo reviewer, git pusher

This design ensures expensive LLM calls only happen when necessary.

### Multi-Agent Pattern

Both routers delegate to **Claude Code CLI agents** via prompts. Agents have full Bash tool access and can:
- Read/write files
- Run shell commands
- Make decisions and report results

Results are parsed from structured output sections (e.g., `COMMIT_MESSAGE`, `SUMMARY`).

## Audit Logging

All API calls are logged to JSON-line files:

- `router_audit.jsonl` — router.py calls
- `git_router_audit.jsonl` — git_router.py calls

Each log entry includes: timestamp, gate, folder, model, status, elapsed time, prompt/output sizes.

## Error Handling

The routers include **retry logic** (up to 3 attempts with 5s delays) for transient failures.

- **Non-critical failures** (duplicate, no Python files) → skip and continue
- **Critical failures** (inspector, agent calls) → save error to Excel, continue next row

## Security

- **No hardcoded secrets** in this codebase
- **Credential handling**:
  - `claude` CLI uses local authentication
  - `gh` CLI uses SSH keys (GitHub account: Sarvind1)
  - Environment variables (if used) must be set at runtime

## Contributing

To extend this project:

1. Add new gates or validation logic in router files
2. Modify `repo_inspector.py` for different detection patterns
3. Update Agent prompts in `git_router.py` for different GitHub workflows
4. Run tests with `--dry-run` before enabling live operations

## License

This project is provided as-is for automated repository analysis and publication.

## Contact

For issues or questions, see the audit logs (`*_audit.jsonl`) for detailed execution traces.
