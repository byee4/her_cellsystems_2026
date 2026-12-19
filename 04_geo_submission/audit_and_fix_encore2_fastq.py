#!/usr/bin/env python3
"""
Audit and fix GEO_submission_encore2_BY.xlsx for duplicate fastq file assignments.
Each row should have a unique fastq.gz file corresponding to its specific replicate.
"""

import pandas as pd
import openpyxl
import glob
from pathlib import Path
from collections import defaultdict

def audit_excel_for_duplicates(filename):
    """
    Audit Excel file to find rows with duplicate fastq files.
    """
    print(f"{'='*80}")
    print(f"Auditing {filename} for duplicate fastq files")
    print(f"{'='*80}\n")

    wb = openpyxl.load_workbook(filename)
    ws = wb['Metadata']

    # Find header row
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    # Collect fastq files and their rows
    fastq_to_rows = defaultdict(list)
    total_rows = 0

    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        fastq_file = ws.cell(row=current_row, column=17).value

        if fastq_file:
            fastq_to_rows[fastq_file].append((current_row, lib_name))

        total_rows += 1
        current_row += 1

    # Find duplicates
    duplicates = {fastq: rows for fastq, rows in fastq_to_rows.items() if len(rows) > 1}

    print(f"Total rows: {total_rows}")
    print(f"Unique fastq files: {len(fastq_to_rows)}")
    print(f"Duplicate fastq files: {len(duplicates)}\n")

    if duplicates:
        print(f"Duplicates found (showing first 10):")
        for i, (fastq, rows) in enumerate(list(duplicates.items())[:10]):
            print(f"\n  {fastq}:")
            for row, lib_name in rows:
                print(f"    Row {row}: {lib_name}")

        if len(duplicates) > 10:
            print(f"\n  ... and {len(duplicates) - 10} more duplicate files")

    return duplicates

def get_correct_fastq_mapping_from_csvs():
    """Map library names to FASTQ basenames from reviewed encore2 CSVs.

    Reads ``encore2/*.reviewed.csv`` relative to the working directory. Input
    columns include Experiment, Input_replicate, CLIP_replicate and input/CLIP
    FASTQ columns (detected case-insensitively by their names). Missing FASTQ
    paths or replicate values are omitted; incomplete files are skipped.

    Returns:
        Dict mapping ``<experiment>_INPUT_rep<n>`` and
        ``<experiment>_IP_rep<n>`` to FASTQ basenames.
    """
    print(f"\n{'='*80}")
    print("Building correct fastq mapping from CSV files")
    print(f"{'='*80}\n")

    csv_files = glob.glob('encore2/*.reviewed.csv')
    library_to_fastq = {}

    for csv_file in csv_files:
        print(f"Reading {csv_file}...")
        df = pd.read_csv(csv_file)

        # Find required columns
        if 'Experiment' not in df.columns:
            continue

        # Find fastq columns
        input_fastq_col = None
        clip_fastq_col = None
        for col in df.columns:
            if 'input_fastq' in col.lower():
                input_fastq_col = col
            if 'clip_fastq' in col.lower():
                clip_fastq_col = col

        if not input_fastq_col or not clip_fastq_col:
            continue

        # Process each row
        for _, row in df.iterrows():
            experiment = row['Experiment']
            input_rep = row.get('Input_replicate', None)
            clip_rep = row.get('CLIP_replicate', None)

            # Construct library names and map to fastq files
            # INPUT replicate
            if pd.notna(input_rep) and pd.notna(row[input_fastq_col]):
                input_lib_name = f"{experiment}_INPUT_rep{int(input_rep)}"
                fastq_path = row[input_fastq_col]
                fastq_basename = Path(fastq_path).name
                library_to_fastq[input_lib_name] = fastq_basename

            # IP/CLIP replicate
            if pd.notna(clip_rep) and pd.notna(row[clip_fastq_col]):
                ip_lib_name = f"{experiment}_IP_rep{int(clip_rep)}"
                fastq_path = row[clip_fastq_col]
                fastq_basename = Path(fastq_path).name
                library_to_fastq[ip_lib_name] = fastq_basename

    print(f"\nTotal library -> fastq mappings: {len(library_to_fastq)}")

    # Show some examples
    print(f"\nSample mappings (first 10):")
    for i, (lib, fastq) in enumerate(list(library_to_fastq.items())[:10]):
        print(f"  {lib} -> {fastq}")

    return library_to_fastq

def fix_excel_with_correct_fastq(filename, library_to_fastq):
    """
    Fix Excel file with correct fastq files from CSV mapping.
    """
    print(f"\n{'='*80}")
    print(f"Fixing {filename} with correct fastq files")
    print(f"{'='*80}\n")

    # Create backup
    backup_file = filename.replace('.xlsx', '_before_fastq_fix.xlsx')
    import shutil
    shutil.copy(filename, backup_file)
    print(f"Backup created: {backup_file}\n")

    wb = openpyxl.load_workbook(filename)
    ws = wb['Metadata']

    # Find header row
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    stats = {
        'total_rows': 0,
        'updated': 0,
        'not_found_in_csv': 0,
        'file_not_exist': 0,
        'already_correct': 0
    }

    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        current_fastq = ws.cell(row=current_row, column=17).value
        stats['total_rows'] += 1

        # Look up correct fastq from mapping
        if lib_name in library_to_fastq:
            correct_fastq = library_to_fastq[lib_name]

            # Check if file exists in encore2/raw/
            if not Path(f'encore2/raw/{correct_fastq}').exists():
                stats['file_not_exist'] += 1
                if stats['file_not_exist'] <= 5:
                    print(f"  WARNING: File doesn't exist: encore2/raw/{correct_fastq}")
            elif current_fastq == correct_fastq:
                stats['already_correct'] += 1
            else:
                # Update the cell
                ws.cell(row=current_row, column=17).value = correct_fastq
                stats['updated'] += 1

                if stats['updated'] <= 10:  # Show first 10
                    print(f"  Row {current_row}: {lib_name}")
                    print(f"    Old: {current_fastq}")
                    print(f"    New: {correct_fastq}")
        else:
            stats['not_found_in_csv'] += 1
            if stats['not_found_in_csv'] <= 5:
                print(f"  WARNING: Library not found in CSV: {lib_name}")

        current_row += 1

    if stats['updated'] > 10:
        print(f"  ... and {stats['updated'] - 10} more updates")

    print(f"\nUpdate statistics:")
    print(f"  Total rows: {stats['total_rows']}")
    print(f"  Updated: {stats['updated']}")
    print(f"  Already correct: {stats['already_correct']}")
    print(f"  Not found in CSV: {stats['not_found_in_csv']}")
    print(f"  File doesn't exist: {stats['file_not_exist']}")

    # Save workbook
    wb.save(filename)
    print(f"\nUpdated Excel file saved")

    return stats

def verify_no_duplicates(filename):
    """
    Verify that all fastq files are now unique.
    """
    print(f"\n{'='*80}")
    print("Verification: Checking for duplicate fastq files")
    print(f"{'='*80}\n")

    wb = openpyxl.load_workbook(filename)
    ws = wb['Metadata']

    # Find header row
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    # Collect fastq files
    fastq_to_rows = defaultdict(list)

    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        fastq_file = ws.cell(row=current_row, column=17).value

        if fastq_file:
            fastq_to_rows[fastq_file].append((current_row, lib_name))

        current_row += 1

    # Find duplicates
    duplicates = {fastq: rows for fastq, rows in fastq_to_rows.items() if len(rows) > 1}

    print(f"Total unique fastq files: {len(fastq_to_rows)}")
    print(f"Duplicate fastq files: {len(duplicates)}")

    if duplicates:
        print(f"\n❌ Still have duplicates:")
        for fastq, rows in list(duplicates.items())[:10]:
            print(f"\n  {fastq}:")
            for row, lib_name in rows:
                print(f"    Row {row}: {lib_name}")
    else:
        print(f"\n✓ All fastq files are unique!")

    return len(duplicates) == 0

def main():
    filename = 'GEO_submission_encore2_BY.xlsx'

    # Step 1: Audit for duplicates
    duplicates = audit_excel_for_duplicates(filename)

    if not duplicates:
        print("\n✓ No duplicates found! File is already correct.")
        return

    # Step 2: Get correct mapping from CSVs
    library_to_fastq = get_correct_fastq_mapping_from_csvs()

    # Step 3: Fix Excel file
    stats = fix_excel_with_correct_fastq(filename, library_to_fastq)

    # Step 4: Verify fix
    success = verify_no_duplicates(filename)

    # Summary
    print(f"\n{'='*80}")
    print("Summary")
    print(f"{'='*80}")
    print(f"Original duplicates: {len(duplicates)}")
    print(f"Rows updated: {stats['updated']}")
    print(f"Final status: {'✓ All fastq files are unique' if success else '❌ Still have duplicates'}")

if __name__ == "__main__":
    main()
