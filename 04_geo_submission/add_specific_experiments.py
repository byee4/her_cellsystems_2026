#!/usr/bin/env python3
"""
Add specific experiments to GEO_submission_encore2_BY.xlsx.
These experiments have processed files but are not yet in CSV manifests.
"""

import openpyxl
import shutil
from pathlib import Path

def add_experiments_to_excel(filename, experiments_to_add):
    """
    Add specific experiments to the Excel file.

    Args:
        filename: Path to Excel file
        experiments_to_add: List of experiment names to add
    """
    print(f"{'='*80}")
    print(f"Adding {len(experiments_to_add)} experiments to {filename}")
    print(f"{'='*80}\n")

    # Create backup
    backup_file = filename.replace('.xlsx', '_before_manual_additions.xlsx')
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

    # Get experiments already in Excel
    experiments_in_excel = set()
    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        parts = lib_name.split('_')
        if len(parts) >= 3:
            experiment = '_'.join(parts[:3])
            experiments_in_excel.add(experiment)
        current_row += 1

    # Find last row
    insert_row = current_row  # Points to first empty row

    added_count = 0
    skipped_count = 0

    for exp_name in sorted(experiments_to_add):
        # Skip if already in Excel
        if exp_name in experiments_in_excel:
            print(f"  Skipping {exp_name}: Already in Excel")
            skipped_count += 1
            continue

        # Parse experiment name: RBP_CELL_ACCESSION
        parts = exp_name.split('_')
        if len(parts) < 3:
            print(f"  ERROR: Invalid experiment name format: {exp_name}")
            continue

        rbp = parts[0]
        cells = parts[1]
        accession = parts[2]

        print(f"\n  Adding {exp_name}:")

        # Check if processed file exists
        processed_file = f"{exp_name}.reproducible_enriched_windows.tsv.gz"
        processed_path = Path(f"encore2/{processed_file}")
        has_processed = processed_path.exists()

        if has_processed:
            print(f"    ✓ Found processed file: {processed_file}")
        else:
            print(f"    ✗ No processed file found")

        # Determine instrument model based on accession range
        if accession.startswith('50'):  # 50xx range
            instrument = 'NovaSeq X Plus'
        else:
            instrument = 'Illumina HiSeq 4000'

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

                # Processed file (column 15) - only if exists
                if has_processed:
                    ws.cell(row=insert_row, column=15).value = processed_file
                else:
                    ws.cell(row=insert_row, column=15).value = None

                # Column 16 - leave blank
                ws.cell(row=insert_row, column=16).value = None

                # Raw file (column 17) - leave blank for now
                ws.cell(row=insert_row, column=17).value = None

                insert_row += 1
                added_count += 1

                print(f"      Added row: {lib_name}")

    print(f"\n{'='*80}")
    print("Summary")
    print(f"{'='*80}")
    print(f"Experiments added: {(added_count // 4)}")
    print(f"Rows added: {added_count}")
    print(f"Experiments skipped (already in Excel): {skipped_count}")

    # Save workbook
    wb.save(filename)
    print(f"\nUpdated Excel file saved to: {filename}")

    return added_count

def verify_additions(filename, experiments_added):
    """
    Verify that experiments were added correctly.
    """
    print(f"\n{'='*80}")
    print("Verification")
    print(f"{'='*80}\n")

    wb = openpyxl.load_workbook(filename)
    ws = wb['Metadata']

    # Find header row
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    # Count total rows and experiments
    total_rows = 0
    experiments = set()
    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        total_rows += 1

        parts = lib_name.split('_')
        if len(parts) >= 3:
            experiment = '_'.join(parts[:3])
            experiments.add(experiment)

        current_row += 1

    print(f"Total experiments in Excel: {len(experiments)}")
    print(f"Total samples (rows): {total_rows}")

    # Check if our experiments are present
    print(f"\nVerifying added experiments:")
    for exp in experiments_added:
        if exp in experiments:
            print(f"  ✓ {exp}")
        else:
            print(f"  ✗ {exp}: NOT FOUND!")

def main():
    filename = 'GEO_submission_encore2_BY.xlsx'

    # Experiments to add (excluding EIF2B5_K562_5020 which is already present)
    experiments_to_add = [
        'USP39_K562_5116',
        'PABPC1_K562_5117',
        'EIF2S1_K562_5130',
        'EIF2B5_K562_5020',  # Will be skipped automatically
        'EIF1_K562_5134',
        'CNOT3_K562_5133'
    ]

    # Add experiments
    added_count = add_experiments_to_excel(filename, experiments_to_add)

    # Verify
    # Only verify the ones we actually tried to add
    verify_additions(filename, experiments_to_add)

if __name__ == "__main__":
    main()
