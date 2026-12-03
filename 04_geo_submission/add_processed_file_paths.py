#!/usr/bin/env python3
"""
Add full paths to processed data files in the second 'processed data file' column.
This script will populate column 16 with "encore/FILENAME" format.
"""

import openpyxl
import os
from pathlib import Path

def add_processed_file_paths(filename):
    """
    Add full relative paths to processed data files in second column.

    Args:
        filename: Path to GEO submission Excel file
    """
    print(f"\n{'='*80}")
    print(f"Adding processed file paths to: {filename}")
    print(f"{'='*80}\n")

    # Create backup
    backup_file = filename.replace('.xlsx', '_before_paths.xlsx')
    if not Path(backup_file).exists():
        import shutil
        shutil.copy(filename, backup_file)
        print(f"Backup created: {backup_file}\n")

    # Load workbook
    wb = openpyxl.load_workbook(filename)
    ws = wb['Metadata']

    # Find header row
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    if not header_row:
        print("ERROR: Could not find header row")
        return

    print(f"Found header at row {header_row}")

    # Column indices
    # Column 15: processed data file (just filename)
    # Column 16: processed data file (will add full path)
    col_processed_1 = 15
    col_processed_2 = 16

    print(f"\nColumn 15 header: {ws.cell(row=header_row, column=col_processed_1).value}")
    print(f"Column 16 header: {ws.cell(row=header_row, column=col_processed_2).value}")

    # Process each row
    updated_count = 0
    current_row = header_row + 1

    while True:
        library_name = ws.cell(row=current_row, column=1).value

        if not library_name:
            break

        # Get filename from column 15
        processed_file = ws.cell(row=current_row, column=col_processed_1).value

        if processed_file:
            # Add "encore/" prefix for column 16
            full_path = f"encore/{processed_file}"

            # Verify file exists
            if not Path(full_path).exists():
                print(f"  WARNING: File not found: {full_path}")

            # Set value in column 16
            ws.cell(row=current_row, column=col_processed_2).value = full_path
            updated_count += 1

            if updated_count <= 5:  # Show first 5
                print(f"  Row {current_row}: {library_name}")
                print(f"    Column 15: {processed_file}")
                print(f"    Column 16: {full_path}")

        current_row += 1

    total_rows = current_row - header_row - 1
    print(f"\nProcessed {total_rows} rows")
    print(f"Updated column 16 for {updated_count} rows")

    # Save workbook
    wb.save(filename)
    print(f"\nUpdated file saved to: {filename}")
    print(f"Backup saved to: {backup_file}")

    return updated_count

def verify_processed_files(filename):
    """
    Verify that all processed files exist.
    """
    print(f"\n{'='*80}")
    print("Verifying processed file existence")
    print(f"{'='*80}\n")

    wb = openpyxl.load_workbook(filename)
    ws = wb['Metadata']

    # Find header row
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    missing_files = []
    existing_files = []

    current_row = header_row + 1
    while True:
        library_name = ws.cell(row=current_row, column=1).value
        if not library_name:
            break

        # Check both columns
        file1 = ws.cell(row=current_row, column=15).value
        file2 = ws.cell(row=current_row, column=16).value

        if file2 and not Path(file2).exists():
            missing_files.append({
                'row': current_row,
                'library': library_name,
                'file': file2
            })
        elif file2:
            existing_files.append(file2)

        current_row += 1

    print(f"Total files checked: {len(existing_files) + len(missing_files)}")
    print(f"Existing files: {len(existing_files)}")
    print(f"Missing files: {len(missing_files)}")

    if missing_files:
        print("\nMissing files:")
        for item in missing_files[:10]:
            print(f"  Row {item['row']}: {item['file']} (for {item['library']})")
        if len(missing_files) > 10:
            print(f"  ... and {len(missing_files) - 10} more")

    return len(missing_files) == 0

def main():
    filename = 'GEO_submission_encore_BY.xlsx'

    # Add processed file paths
    updated = add_processed_file_paths(filename)

    # Verify files exist
    all_exist = verify_processed_files(filename)

    print(f"\n{'='*80}")
    print("Summary")
    print(f"{'='*80}")
    print(f"Updated rows: {updated}")

    if all_exist:
        print("✓ All processed files exist!")
    else:
        print("✗ Some processed files are missing (see details above)")

if __name__ == "__main__":
    main()
