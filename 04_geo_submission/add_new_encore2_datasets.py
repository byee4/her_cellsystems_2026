#!/usr/bin/env python3
"""
Add new PASS datasets to GEO_submission_encore2_BY.xlsx.
- Find all PASS datasets from encore2/*.reviewed.csv files
- Compare with what's already in the Excel file
- Add new PASS datasets
- Verify all file paths exist and remove invalid ones
"""

import pandas as pd
import openpyxl
import glob
import os
from pathlib import Path
import re

def get_all_pass_experiments_from_csvs():
    """Collect unique PASS experiments from ``encore2/*.reviewed.csv``.

    Input CSVs contain Experiment, RBP, Cells, and a Manual_QC column (matched
    case-insensitively). QC values are compared case-insensitively with PASS.
    Files without a QC column are skipped. Paths are relative to the working
    directory; the input files are read only.

    Returns:
        Dict keyed by experiment, with experiment, rbp, cells, and csv_source
        fields from the first matching row for each experiment.
    """
    all_experiments = {}
    csv_files = glob.glob('encore2/*.reviewed.csv')

    print("="*80)
    print("Reading PASS experiments from encore2 CSV files")
    print("="*80)

    for csv_file in csv_files:
        print(f"\nReading {csv_file}...")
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

        # Get PASS experiments
        passed_df = df[df[qc_column].str.upper() == 'PASS']
        experiments = passed_df['Experiment'].unique()

        print(f"  Found {len(experiments)} PASS experiments")

        # Store experiment details
        for experiment in experiments:
            if experiment not in all_experiments:
                exp_data = passed_df[passed_df['Experiment'] == experiment].iloc[0]
                all_experiments[experiment] = {
                    'experiment': experiment,
                    'rbp': exp_data['RBP'],
                    'cells': exp_data['Cells'],
                    'csv_source': csv_file
                }

    print(f"\nTotal unique PASS experiments: {len(all_experiments)}")
    return all_experiments

def get_experiments_in_excel(filename):
    """
    Get list of experiments already in the Excel file.
    """
    print(f"\n{'='*80}")
    print(f"Reading existing experiments from {filename}")
    print(f"{'='*80}\n")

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
        return set()

    # Get all experiments from Excel
    experiments_in_excel = set()
    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        parts = lib_name.split('_')
        if len(parts) >= 3:
            experiment = '_'.join(parts[:3])
            experiments_in_excel.add(experiment)
        current_row += 1

    print(f"Found {len(experiments_in_excel)} experiments already in Excel")
    return experiments_in_excel

def add_new_experiments_to_excel(filename, new_experiments):
    """
    Add new experiments to the Excel file.

    Args:
        filename: Path to Excel file
        new_experiments: Dict of experiments to add
    """
    print(f"\n{'='*80}")
    print(f"Adding {len(new_experiments)} new experiments to {filename}")
    print(f"{'='*80}\n")

    # Create backup
    backup_file = filename.replace('.xlsx', '_before_new_datasets.xlsx')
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

    # Find last row
    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        current_row += 1

    # current_row now points to the first empty row
    insert_row = current_row

    added_count = 0

    for exp_name, exp_data in sorted(new_experiments.items()):
        rbp = exp_data['rbp']
        cells = exp_data['cells']
        accession = exp_name.split('_')[2] if len(exp_name.split('_')) >= 3 else 'unknown'

        # Each experiment has 4 rows: IP_rep1, INPUT_rep1, IP_rep2, INPUT_rep2
        for rep in [1, 2]:
            for sample_type in ['IP', 'INPUT']:
                # Library name
                lib_name = f"{exp_name}_{sample_type}_rep{rep}"

                # Title with accession number
                title = f"{rbp} ({accession}) eCLIP in {cells} cells, {sample_type} replicate {rep}"

                # Description
                if sample_type == 'IP':
                    description = f"eCLIP immunoprecipitation sample for {rbp}, biological replicate {rep}"
                else:
                    description = f"eCLIP size-matched input control for {rbp}, biological replicate {rep}"

                # Determine instrument model (default based on accession range)
                if accession.startswith('50'):  # 50xx range
                    instrument = 'NovaSeq X Plus'
                else:
                    instrument = 'Illumina HiSeq 4000'

                # Write row
                ws.cell(row=insert_row, column=1).value = lib_name
                ws.cell(row=insert_row, column=2).value = title
                ws.cell(row=insert_row, column=3).value = 'iCLIP'
                ws.cell(row=insert_row, column=4).value = 'Homo sapiens'
                ws.cell(row=insert_row, column=5).value = None  # tissue
                ws.cell(row=insert_row, column=6).value = cells
                ws.cell(row=insert_row, column=7).value = None  # cell type
                ws.cell(row=insert_row, column=8).value = None  # genotype
                ws.cell(row=insert_row, column=9).value = None  # treatment
                ws.cell(row=insert_row, column=10).value = None  # batch
                ws.cell(row=insert_row, column=11).value = 'total RNA'
                ws.cell(row=insert_row, column=12).value = 'single'
                ws.cell(row=insert_row, column=13).value = instrument
                ws.cell(row=insert_row, column=14).value = description

                # Processed files will be added later after verification
                ws.cell(row=insert_row, column=15).value = None
                ws.cell(row=insert_row, column=16).value = None

                # Raw file will be added later after verification
                ws.cell(row=insert_row, column=17).value = None

                insert_row += 1
                added_count += 1

    print(f"Added {added_count} rows for {len(new_experiments)} experiments")

    # Save workbook
    wb.save(filename)
    print(f"\nUpdated Excel file saved to: {filename}")

    return added_count

def verify_and_fix_file_paths(filename):
    """
    Verify all file paths in the Excel file exist.
    Remove paths that don't exist (leave blank).
    """
    print(f"\n{'='*80}")
    print(f"Verifying file paths in {filename}")
    print(f"{'='*80}\n")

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
        'col15_checked': 0,
        'col15_removed': 0,
        'col16_checked': 0,
        'col16_removed': 0,
        'col17_checked': 0,
        'col17_removed': 0
    }

    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        stats['total_rows'] += 1

        # Extract experiment name
        parts = lib_name.split('_')
        if len(parts) >= 3:
            experiment = '_'.join(parts[:3])

            # Check column 15 (processed file - just filename)
            col15_val = ws.cell(row=current_row, column=15).value
            if col15_val:
                stats['col15_checked'] += 1
                # Check if file exists in encore2/
                if not Path(f"encore2/{col15_val}").exists():
                    ws.cell(row=current_row, column=15).value = None
                    stats['col15_removed'] += 1

            # Check column 16 (processed file - with path)
            col16_val = ws.cell(row=current_row, column=16).value
            if col16_val:
                stats['col16_checked'] += 1
                if not Path(col16_val).exists():
                    ws.cell(row=current_row, column=16).value = None
                    stats['col16_removed'] += 1

            # Check column 17 (raw file)
            col17_val = ws.cell(row=current_row, column=17).value
            if col17_val:
                stats['col17_checked'] += 1
                # Check in encore2/raw/
                if not Path(f"encore2/raw/{col17_val}").exists():
                    ws.cell(row=current_row, column=17).value = None
                    stats['col17_removed'] += 1

        current_row += 1

    print(f"Checked {stats['total_rows']} rows")
    print(f"\nColumn 15 (processed file):")
    print(f"  Checked: {stats['col15_checked']}")
    print(f"  Removed (not found): {stats['col15_removed']}")
    print(f"\nColumn 16 (processed file with path):")
    print(f"  Checked: {stats['col16_checked']}")
    print(f"  Removed (not found): {stats['col16_removed']}")
    print(f"\nColumn 17 (raw file):")
    print(f"  Checked: {stats['col17_checked']}")
    print(f"  Removed (not found): {stats['col17_removed']}")

    # Save workbook
    wb.save(filename)
    print(f"\nUpdated Excel file saved with verified paths")

    return stats

def main():
    filename = 'GEO_submission_encore2_BY.xlsx'

    # Step 1: Get all PASS experiments from CSVs
    all_pass_experiments = get_all_pass_experiments_from_csvs()

    # Step 2: Get experiments already in Excel
    experiments_in_excel = get_experiments_in_excel(filename)

    # Step 3: Find new experiments to add
    new_experiments = {
        exp: data for exp, data in all_pass_experiments.items()
        if exp not in experiments_in_excel
    }

    print(f"\n{'='*80}")
    print("Analysis")
    print(f"{'='*80}")
    print(f"Total PASS experiments in CSVs: {len(all_pass_experiments)}")
    print(f"Already in Excel: {len(experiments_in_excel)}")
    print(f"New experiments to add: {len(new_experiments)}")

    if new_experiments:
        print(f"\nNew experiments:")
        for exp in sorted(new_experiments.keys()):
            print(f"  - {exp}")

        # Step 4: Add new experiments
        added = add_new_experiments_to_excel(filename, new_experiments)
    else:
        print("\nNo new experiments to add!")

    # Step 5: Verify all file paths
    stats = verify_and_fix_file_paths(filename)

    # Summary
    print(f"\n{'='*80}")
    print("Summary")
    print(f"{'='*80}")
    if new_experiments:
        print(f"✓ Added {len(new_experiments)} new experiments ({len(new_experiments)*4} rows)")
    else:
        print("✓ No new experiments added")
    print(f"✓ Verified all file paths")
    print(f"✓ Removed {stats['col15_removed'] + stats['col16_removed'] + stats['col17_removed']} invalid file paths")

if __name__ == "__main__":
    main()
