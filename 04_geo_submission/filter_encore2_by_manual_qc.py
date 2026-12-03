#!/usr/bin/env python3
"""
Filter GEO_submission_encore2_BY.xlsx to only include experiments that PASSED Manual_QC.
Handle case-insensitive column names.
"""

import pandas as pd
import openpyxl
from pathlib import Path
import glob

def get_passed_experiments_encore2(csv_pattern):
    """
    Get list of experiments that passed Manual_QC from encore2 CSV files.

    Args:
        csv_pattern: Glob pattern to find CSV files

    Returns:
        set: Set of experiment names that passed QC
    """
    passed_experiments = set()
    csv_files = glob.glob(csv_pattern)

    for csv_file in csv_files:
        print(f"Reading {csv_file}...")
        df = pd.read_csv(csv_file)

        # Find Manual_QC column (case-insensitive)
        qc_column = None
        for col in df.columns:
            if col.lower() == 'manual_qc':
                qc_column = col
                break

        if not qc_column:
            print(f"  WARNING: No Manual_QC column found, skipping")
            continue

        # Get experiments that passed (case-insensitive comparison)
        passed = df[df[qc_column].str.upper() == 'PASS']['Experiment'].unique()
        passed_experiments.update(passed)

        print(f"  Found {len(passed)} unique experiments that PASSED")

        # Also show what failed
        failed = df[df[qc_column].str.upper() != 'PASS']['Experiment'].unique()
        print(f"  Found {len(failed)} unique experiments that FAILED")

    return passed_experiments

def extract_experiment_from_library_name(library_name):
    """
    Extract experiment identifier from library name.

    Library name format: RBP_CELLLINE_ACCESSION_TYPE_repN
    Experiment format: RBP_CELLLINE_ACCESSION

    Example: KHSRP_K562_5001_IP_rep1 -> KHSRP_K562_5001
    """
    if not library_name:
        return None

    parts = library_name.split('_')
    if len(parts) >= 3:
        # Return RBP_CELLLINE_ACCESSION (first 3 parts)
        return '_'.join(parts[:3])

    return None

def filter_geo_submission(input_file, output_file, passed_experiments):
    """
    Filter GEO submission Excel file to only include passed experiments.

    Args:
        input_file: Path to input Excel file
        output_file: Path to output Excel file
        passed_experiments: Set of experiment names that passed QC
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
    csv_pattern = 'encore2/*.reviewed.csv'

    print("="*80)
    print("Getting list of experiments that PASSED Manual_QC")
    print("="*80)
    print()

    # Get passed experiments
    passed_experiments = get_passed_experiments_encore2(csv_pattern)

    print(f"\n{'='*80}")
    print(f"Total unique experiments that PASSED: {len(passed_experiments)}")
    print(f"{'='*80}")

    # Filter the GEO submission file
    input_file = 'GEO_submission_encore2_BY.xlsx'
    output_file = 'GEO_submission_encore2_BY.xlsx'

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
