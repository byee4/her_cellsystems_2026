#!/usr/bin/env python3
"""
Filter GEO submission Excel file to only include experiments that PASSED Manual_QC
"""

import pandas as pd
import openpyxl
from pathlib import Path

def get_passed_experiments(csv_files):
    """Return experiments marked PASS across csv_files.

    csv_files is a list of CSV paths with Experiment and Manual_QC columns.
    Duplicate experiment names are collapsed into the returned set. PASS is
    case sensitive in this ENCORE reader. CSV and column errors propagate.
    """
    passed_experiments = set()

    for csv_file in csv_files:
        print(f"Reading {csv_file}...")
        df = pd.read_csv(csv_file)

        # Get experiments that passed
        passed = df[df['Manual_QC'] == 'PASS']['Experiment'].unique()
        passed_experiments.update(passed)

        print(f"  Found {len(passed)} unique experiments that PASSED")

        # Also show what failed
        failed = df[df['Manual_QC'] != 'PASS']['Experiment'].unique()
        print(f"  Found {len(failed)} unique experiments that FAILED")

    return passed_experiments

def extract_experiment_from_library_name(library_name):
    """Return the experiment prefix of library_name.

    A library is RBP_CELLLINE_ACCESSION_TYPE_repN; return its first three
    underscore-separated components. Empty or shorter names return None.
    """
    if not library_name:
        return None

    parts = library_name.split('_')
    if len(parts) >= 3:
        # Return RBP_CELLLINE_ACCESSION (first 3 parts)
        return '_'.join(parts[:3])

    return None

def filter_geo_submission(input_file, output_file, passed_experiments):
    """Filter a GEO Metadata worksheet to passed_experiments.

    input_file and output_file are .xlsx paths; passed_experiments is a set
    of RBP_CELLLINE_ACCESSION names. Locate the *library name header and keep
    passing libraries until the first empty library cell, retaining other
    metadata sheets. Rename the original to *_before_filter.xlsx, then save
    output_file. Return (kept_count, removed_count), or None if no header
    exists. Workbook, filesystem and worksheet errors propagate.
    """
    print(f"\n{'='*80}")
    print(f"Filtering {input_file}")
    print(f"{'='*80}\n")

    # Create backup
    backup_file = input_file.replace('.xlsx', '_before_filter.xlsx')
    Path(input_file).rename(backup_file)
    print(f"Backup created: {backup_file}\n")

    # Load workbook from backup
    wb = openpyxl.load_workbook(backup_file)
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

    # Identify rows to delete
    rows_to_delete = []
    kept_count = 0
    removed_count = 0

    current_row = header_row + 1

    while True:
        library_name = ws.cell(row=current_row, column=1).value

        if not library_name:
            break

        experiment = extract_experiment_from_library_name(library_name)

        if experiment and experiment in passed_experiments:
            kept_count += 1
        else:
            rows_to_delete.append(current_row)
            removed_count += 1

        current_row += 1

    print(f"\nTotal rows processed: {kept_count + removed_count}")
    print(f"Rows to keep: {kept_count}")
    print(f"Rows to remove: {removed_count}")

    # Show some examples of what will be removed
    if rows_to_delete:
        print(f"\nSample rows to be removed (first 10):")
        for row in rows_to_delete[:10]:
            library_name = ws.cell(row=row, column=1).value
            experiment = extract_experiment_from_library_name(library_name)
            print(f"  Row {row}: {library_name} (Experiment: {experiment})")
        if len(rows_to_delete) > 10:
            print(f"  ... and {len(rows_to_delete) - 10} more")

    # Delete rows in reverse order to maintain row indices
    print(f"\nDeleting {len(rows_to_delete)} rows...")
    for row in reversed(rows_to_delete):
        ws.delete_rows(row, 1)

    # Save filtered workbook
    wb.save(output_file)
    print(f"\nFiltered file saved to: {output_file}")
    print(f"Backup saved to: {backup_file}")

    return kept_count, removed_count

def main():
    # CSV files with Manual_QC information
    csv_files = [
        'encore/Skipper_manifest_HepG2_20230727.csv.wexpt.csv',
        'encore/Skipper_manifest_K562_20230727.csv.wexpt.csv'
    ]

    print("="*80)
    print("Getting list of experiments that PASSED Manual_QC")
    print("="*80)
    print()

    # Get passed experiments
    passed_experiments = get_passed_experiments(csv_files)

    print(f"\n{'='*80}")
    print(f"Total unique experiments that PASSED: {len(passed_experiments)}")
    print(f"{'='*80}")

    # Filter the GEO submission file
    input_file = 'GEO_submission_encore_BY.xlsx'
    output_file = 'GEO_submission_encore_BY.xlsx'

    kept, removed = filter_geo_submission(input_file, output_file, passed_experiments)

    print(f"\n{'='*80}")
    print("Summary")
    print(f"{'='*80}")
    print(f"Total experiments that PASSED QC: {len(passed_experiments)}")
    print(f"Samples kept in GEO submission file: {kept}")
    print(f"Samples removed from GEO submission file: {removed}")
    print(f"\nFiltered file: {output_file}")

if __name__ == "__main__":
    main()
