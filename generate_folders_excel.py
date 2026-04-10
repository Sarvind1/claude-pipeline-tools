#!/usr/bin/env python3
"""
Generate an Excel (.xlsx) file listing all folders in the Downloads directory
with Name, Created Date, Last Modified Date, and Folder Size.
"""

import os
import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter

DOWNLOADS_DIR = "/Users/teq-admin/Downloads"
OUTPUT_FILE = "/Users/teq-admin/Downloads/Folders_Report.xlsx"


def get_folder_size(path):
    total = 0
    try:
        for dirpath, dirnames, filenames in os.walk(path):
            for f in filenames:
                fp = os.path.join(dirpath, f)
                try:
                    total += os.path.getsize(fp)
                except (OSError, FileNotFoundError):
                    pass
    except (OSError, PermissionError):
        pass
    return total


def format_size(size_bytes):
    if size_bytes == 0:
        return "0 B"
    for unit in ['B', 'KB', 'MB', 'GB', 'TB']:
        if size_bytes < 1024.0:
            return f"{size_bytes:.2f} {unit}"
        size_bytes /= 1024.0
    return f"{size_bytes:.2f} PB"


def format_date(timestamp):
    return datetime.datetime.fromtimestamp(timestamp).strftime("%Y-%m-%d %H:%M:%S")


def get_created_date(path):
    stat = os.stat(path)
    if hasattr(stat, 'st_birthtime'):
        return format_date(stat.st_birthtime)
    return format_date(stat.st_ctime)


def get_folders():
    folders = []
    entries = sorted(os.scandir(DOWNLOADS_DIR), key=lambda e: e.name.lower())
    all_dirs = [e for e in entries if e.is_dir(follow_symlinks=False)]
    total = len(all_dirs)

    for i, entry in enumerate(all_dirs, 1):
        print(f"  [{i}/{total}] {entry.name}")
        stat = entry.stat(follow_symlinks=False)
        size_bytes = get_folder_size(entry.path)
        folders.append({
            "name": entry.name,
            "created": get_created_date(entry.path),
            "modified": format_date(stat.st_mtime),
            "size": format_size(size_bytes),
        })

    return folders


def build_excel(folders, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Folders Report"

    # Styles
    header_font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill("solid", fgColor="2F5496")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="BFBFBF")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    alt_fill = PatternFill("solid", fgColor="DCE6F1")

    headers = ["#", "Folder Name", "Created Date", "Last Modified Date", "Folder Size"]
    col_widths = [6, 48, 22, 22, 14]

    # Header row
    for ci, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = cell_border
        ws.column_dimensions[get_column_letter(ci)].width = w

    ws.row_dimensions[1].height = 20

    # Data rows
    data_align = Alignment(vertical="center")
    for ri, folder in enumerate(folders, 2):
        is_alt = (ri % 2 == 0)
        row_fill = alt_fill if is_alt else None

        values = [ri - 1, folder["name"], folder["created"], folder["modified"], folder["size"]]
        for ci, val in enumerate(values, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.border = cell_border
            cell.alignment = data_align
            if row_fill:
                cell.fill = row_fill

    # Freeze header row
    ws.freeze_panes = "A2"

    # Auto filter
    ws.auto_filter.ref = f"A1:E{len(folders) + 1}"

    wb.save(output_path)
    print(f"\nSaved: {output_path}")
    print(f"Total folders: {len(folders)}")


if __name__ == "__main__":
    print(f"Scanning: {DOWNLOADS_DIR}\n")
    folders = get_folders()
    print(f"\nBuilding Excel file...")
    build_excel(folders, OUTPUT_FILE)
