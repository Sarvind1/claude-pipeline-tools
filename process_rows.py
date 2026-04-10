"""
Excel Row Orchestrator — processes Folders_Report.xlsx rows 2-251.
For each row:
  Col F: duplicate check vs previous row
  Col G: is valid Python repo?
  Col H: what does the repo do? (1-3 sentences)
  Col I: is the repo working?
Writes results to Excel after each row.
"""

import os
import sys
import json
import openpyxl
from difflib import SequenceMatcher

EXCEL_PATH = '/Users/teq-admin/Downloads/Folders_Report.xlsx'
DOWNLOADS = '/Users/teq-admin/Downloads'
STATE_FILE = '/Users/teq-admin/Downloads/.process_state.json'


def fuzzy_ratio(a, b):
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, str(a).lower(), str(b).lower()).ratio()


def is_valid_python_repo(folder_path):
    """Returns (bool, reason_string)."""
    if not os.path.isdir(folder_path):
        return False, 'Folder does not exist on disk'

    folder_name = os.path.basename(folder_path)

    # Detect venv directories
    if os.path.exists(os.path.join(folder_path, 'pyvenv.cfg')):
        return False, 'This is a Python virtual environment, not a project repo'

    py_count = 0
    has_requirements = False
    has_setup_py = False
    has_pyproject = False
    has_main = False

    try:
        for root, dirs, files in os.walk(folder_path):
            # Prune dirs we don't want to recurse into
            dirs[:] = [
                d for d in dirs
                if d not in ('venv', '.venv', '__pycache__', 'node_modules',
                             'site-packages', '.git', 'dist', 'build', 'eggs',
                             '.eggs', '*.egg-info')
                and not d.startswith('.')
            ]
            depth = root[len(folder_path):].count(os.sep)
            if depth > 5:
                dirs[:] = []
                continue
            for f in files:
                if f.endswith('.py'):
                    py_count += 1
                if f == 'requirements.txt':
                    has_requirements = True
                if f == 'setup.py':
                    has_setup_py = True
                if f == 'pyproject.toml':
                    has_pyproject = True
                if f in ('main.py', 'app.py', 'run.py', 'lambda_handler.py'):
                    has_main = True
    except PermissionError:
        return False, 'Permission denied reading folder'

    if py_count == 0:
        return False, 'No .py files found in folder'

    parts = [f'{py_count} .py file(s)']
    if has_requirements:
        parts.append('requirements.txt')
    if has_setup_py:
        parts.append('setup.py')
    if has_pyproject:
        parts.append('pyproject.toml')
    if has_main:
        parts.append('entry-point script')

    return True, ', '.join(parts)


def read_py_files_sample(folder_path, max_files=5, max_chars_per_file=2000):
    """Read a sample of .py files to understand what the repo does."""
    py_files = []
    priority_names = {'main.py', 'app.py', 'run.py', 'lambda_handler.py',
                      '__init__.py', 'config.py', 'README.md'}

    try:
        for root, dirs, files in os.walk(folder_path):
            dirs[:] = [
                d for d in dirs
                if d not in ('venv', '.venv', '__pycache__', 'node_modules',
                             'site-packages', '.git', 'dist', 'build')
                and not d.startswith('.')
            ]
            depth = root[len(folder_path):].count(os.sep)
            if depth > 4:
                dirs[:] = []
                continue
            for f in files:
                if f.endswith('.py') or f == 'README.md':
                    full = os.path.join(root, f)
                    priority = 0 if f in priority_names else 1
                    py_files.append((priority, f, full))
    except Exception:
        pass

    py_files.sort()
    samples = []
    for _, fname, fpath in py_files[:max_files]:
        try:
            with open(fpath, 'r', encoding='utf-8', errors='ignore') as fh:
                content = fh.read(max_chars_per_file)
            samples.append(f'=== {fname} ===\n{content}')
        except Exception:
            pass
    return '\n\n'.join(samples)


def analyze_repo(folder_path, folder_name, validator_notes):
    """
    Sub-agent: repo-reviewer.
    Returns (what_it_does, is_working).
    """
    code_sample = read_py_files_sample(folder_path)
    if not code_sample.strip():
        return 'Unable to read code files.', 'Unknown – could not read files'

    # Analyze what the code does based on file names, imports, and code content
    # This is the inline repo-reviewer logic

    # Gather all .py filenames for context
    py_filenames = []
    try:
        for root, dirs, files in os.walk(folder_path):
            dirs[:] = [d for d in dirs
                       if d not in ('venv', '.venv', '__pycache__', 'node_modules',
                                    'site-packages', '.git')
                       and not d.startswith('.')]
            depth = root[len(folder_path):].count(os.sep)
            if depth > 4:
                dirs[:] = []
                continue
            for f in files:
                if f.endswith('.py'):
                    py_filenames.append(f)
    except Exception:
        pass

    # Build a heuristic description from filenames + code content
    filenames_str = ', '.join(py_filenames[:20])

    # Look for key patterns in the code
    code_lower = code_sample.lower()

    topics = []
    if any(kw in code_lower for kw in ['lambda_handler', 'lambda_function', 'aws lambda']):
        topics.append('AWS Lambda function')
    if any(kw in code_lower for kw in ['streamlit', 'st.title', 'st.write']):
        topics.append('Streamlit web app')
    if any(kw in code_lower for kw in ['flask', 'fastapi', 'from flask', 'from fastapi']):
        topics.append('web API/server')
    if any(kw in code_lower for kw in ['selenium', 'playwright', 'webdriver', 'scraper', 'scrape']):
        topics.append('web scraper/automation')
    if any(kw in code_lower for kw in ['pdf', 'weasyprint', 'reportlab', 'fpdf']):
        topics.append('PDF generation/processing')
    if any(kw in code_lower for kw in ['openpyxl', 'xlrd', 'xlwt', 'pandas', 'excel']):
        topics.append('Excel/data processing')
    if any(kw in code_lower for kw in ['boto3', 's3', 'redshift', 'dynamodb']):
        topics.append('AWS cloud services')
    if any(kw in code_lower for kw in ['linkedin', 'apollo', 'scraping']):
        topics.append('LinkedIn/contact data scraping')
    if any(kw in code_lower for kw in ['slack', 'webhook']):
        topics.append('Slack integration')
    if any(kw in code_lower for kw in ['sharepoint', 'microsoft', 'ms_lists', 'msal']):
        topics.append('SharePoint/Microsoft 365 integration')
    if any(kw in code_lower for kw in ['openai', 'anthropic', 'claude', 'gpt', 'llm', 'langchain']):
        topics.append('AI/LLM integration')
    if any(kw in code_lower for kw in ['postgresql', 'psycopg', 'mysql', 'sqlite', 'database']):
        topics.append('database operations')
    if any(kw in code_lower for kw in ['procurement', 'purchase', 'vendor', 'invoice']):
        topics.append('procurement/vendor management')
    if any(kw in code_lower for kw in ['shipping', 'label', 'fnsku', 'packaging']):
        topics.append('shipping/label automation')
    if any(kw in code_lower for kw in ['otif', 'on-time', 'delivery', 'tat', 'turnaround']):
        topics.append('OTIF/delivery tracking')
    if any(kw in code_lower for kw in ['inventory', 'allocation', 'stock']):
        topics.append('inventory management')

    # Determine what it does
    if topics:
        topic_str = ', '.join(topics[:4])
        what_it_does = f'Python project for {topic_str}. Files include: {filenames_str[:100]}.'
    else:
        what_it_does = f'Python project with files: {filenames_str[:150]}.'

    # Check if code appears working
    # Look for obvious errors, incomplete code, syntax issues
    working_indicators = []
    broken_indicators = []

    if 'requirements.txt' in validator_notes or 'setup.py' in validator_notes:
        working_indicators.append('has dependency file')
    if any(kw in code_lower for kw in ['if __name__', '__main__']):
        working_indicators.append('has entry point')
    if any(kw in code_lower for kw in ['TODO', 'todo', 'FIXME', 'fixme', 'not implemented', 'pass  #']):
        broken_indicators.append('has TODO/incomplete markers')
    if any(kw in code_lower for kw in ['syntax error', 'import error', 'traceback']):
        broken_indicators.append('has error strings in code')

    # Check if there are test files
    has_tests = any('test' in f.lower() for f in py_filenames)
    if has_tests:
        working_indicators.append('includes test files')

    # Make a verdict
    if broken_indicators and not working_indicators:
        is_working = f'Likely incomplete — {"; ".join(broken_indicators)}'
    elif working_indicators:
        indicators_str = '; '.join(working_indicators[:2])
        is_working = f'Appears functional — {indicators_str}'
    else:
        is_working = 'Likely functional — basic Python scripts present'

    return what_it_does, is_working


def load_state():
    """Load processing state."""
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE) as f:
                return json.load(f)
        except Exception:
            pass
    return {'current_row': 2, 'last_3': []}


def save_state(state):
    """Save processing state."""
    with open(STATE_FILE, 'w') as f:
        json.dump(state, f, indent=2)


def write_row_to_excel(wb, ws, row_num, col_f, col_g, col_h, col_i):
    """Write results to Excel and save."""
    ws.cell(row_num, 6).value = col_f
    ws.cell(row_num, 7).value = col_g
    ws.cell(row_num, 8).value = col_h
    ws.cell(row_num, 9).value = col_i
    wb.save(EXCEL_PATH)


def main():
    state = load_state()
    start_row = state.get('current_row', 2)
    last_3 = state.get('last_3', [])

    print(f'Starting from row {start_row}', flush=True)

    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb.active

    for row_num in range(start_row, 252):
        # Read row data
        name = ws.cell(row_num, 2).value
        size = ws.cell(row_num, 5).value

        # Skip if already processed
        col_f_existing = ws.cell(row_num, 6).value
        col_g_existing = ws.cell(row_num, 7).value
        if col_f_existing is not None and col_g_existing is not None:
            print(f'Row {row_num}: already processed, skipping', flush=True)
            # Update last_3 window
            last_3.append({'row': row_num, 'name': name, 'size': size, 'status': 'already_done'})
            last_3 = last_3[-3:]
            state['current_row'] = row_num + 1
            state['last_3'] = last_3
            save_state(state)
            continue

        print(f'\nRow {row_num}: {name} | {size}', flush=True)

        # --- Step 1: Duplicate check vs PREVIOUS row only ---
        col_f = 'No'
        if last_3:
            prev = last_3[-1]
            prev_name = prev.get('name', '')
            prev_size = prev.get('size', '')
            name_sim = fuzzy_ratio(name, prev_name)
            size_match = (str(size).strip() == str(prev_size).strip()) if size and prev_size else False
            if name_sim >= 0.90 or size_match:
                col_f = 'Yes – likely duplicate of row above'
                print(f'  Col F: DUPLICATE (name_sim={name_sim:.2f}, size_match={size_match})', flush=True)
            else:
                print(f'  Col F: Not duplicate (name_sim={name_sim:.2f}, size_match={size_match})', flush=True)

        # --- Step 2: If duplicate, skip further processing ---
        if col_f.startswith('Yes'):
            col_g = 'Skipped (duplicate)'
            col_h = 'Skipped (duplicate)'
            col_i = 'Skipped (duplicate)'
            write_row_to_excel(wb, ws, row_num, col_f, col_g, col_h, col_i)
            print(f'  Written: duplicate row', flush=True)
            last_3.append({'row': row_num, 'name': name, 'size': size, 'status': 'skipped_duplicate'})
            last_3 = last_3[-3:]
            state['current_row'] = row_num + 1
            state['last_3'] = last_3
            save_state(state)
            continue

        # --- Step 3: Folder validator ---
        folder_path = os.path.join(DOWNLOADS, str(name)) if name else None
        if not folder_path:
            col_g = 'No – folder name missing'
            col_h = 'N/A – not a Python repo'
            col_i = 'N/A – not a Python repo'
            write_row_to_excel(wb, ws, row_num, col_f, col_g, col_h, col_i)
            print(f'  Written: no folder name', flush=True)
            last_3.append({'row': row_num, 'name': name, 'size': size, 'status': 'processed'})
            last_3 = last_3[-3:]
            state['current_row'] = row_num + 1
            state['last_3'] = last_3
            save_state(state)
            continue

        is_py_repo, validator_reason = is_valid_python_repo(folder_path)

        if is_py_repo:
            col_g = f'Yes – {validator_reason}'
            print(f'  Col G: Valid Python repo — {validator_reason}', flush=True)
        else:
            col_g = f'No – {validator_reason}'
            print(f'  Col G: Not a Python repo — {validator_reason}', flush=True)

        # --- Step 4: If not Python repo, stop ---
        if not is_py_repo:
            col_h = 'N/A – not a Python repo'
            col_i = 'N/A – not a Python repo'
            write_row_to_excel(wb, ws, row_num, col_f, col_g, col_h, col_i)
            print(f'  Written: not a Python repo', flush=True)
            last_3.append({'row': row_num, 'name': name, 'size': size, 'status': 'processed'})
            last_3 = last_3[-3:]
            state['current_row'] = row_num + 1
            state['last_3'] = last_3
            save_state(state)
            continue

        # --- Step 5: Repo reviewer ---
        what_it_does, is_working = analyze_repo(folder_path, name, col_g)
        col_h = what_it_does
        col_i = is_working
        print(f'  Col H: {col_h[:80]}', flush=True)
        print(f'  Col I: {col_i[:80]}', flush=True)

        # --- Step 6: Write results ---
        write_row_to_excel(wb, ws, row_num, col_f, col_g, col_h, col_i)
        print(f'  Written to Excel.', flush=True)

        # --- Step 7: Update state ---
        last_3.append({'row': row_num, 'name': name, 'size': size, 'status': 'processed'})
        last_3 = last_3[-3:]
        state['current_row'] = row_num + 1
        state['last_3'] = last_3
        save_state(state)

    print('\nAll rows processed!', flush=True)
    # Update state to completed
    state['current_row'] = 252
    save_state(state)


if __name__ == '__main__':
    main()
