#!/usr/bin/env python3
"""
Update processed file columns in GEO submission Excel file.
- Column 15: experiment.reproducible_enriched_windows.tsv.gz (if exists, else blank)
- Column 16: encore/experiment.reproducible_enriched_re.tsv.gz (if exists, else blank)
"""

import openpyxl
from pathlib import Path

def update_processed_files(filename):
    """
    Update both processed file columns with correct filenames.
    Leave blank if file doesn't exist.
    """
    print(f"\n{'='*80}")
    print(f"Updating processed file columns in: {filename}")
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
        return

    print(f"Found header at row {header_row}\n")

    # Statistics
    stats = {
        'total_rows': 0,
        'col15_populated': 0,
        'col15_blank': 0,
        'col16_populated': 0,
        'col16_blank': 0,
        'both_exist': 0,
        'both_missing': 0
    }

    current_row = header_row + 1

    while True:
        library_name = ws.cell(row=current_row, column=1).value

        if not library_name:
            break

        stats['total_rows'] += 1

        # Get experiment name from library name (RBP_CELLLINE_ACCESSION)
        parts = library_name.split('_')
        if len(parts) >= 3:
            experiment = '_'.join(parts[:3])

            # Check for windows file (column 15)
            windows_filename = f"{experiment}.reproducible_enriched_windows.tsv.gz"
            windows_path = f"encore/{windows_filename}"
            windows_exists = Path(windows_path).exists()

            # Check for re file (column 16)
            re_filename = f"{experiment}.reproducible_enriched_re.tsv.gz"
            re_path = f"encore/{re_filename}"
            re_exists = Path(re_path).exists()

            # Update column 15 (just filename)
            if windows_exists:
                ws.cell(row=current_row, column=15).value = windows_filename
                stats['col15_populated'] += 1
            else:
                ws.cell(row=current_row, column=15).value = None
                stats['col15_blank'] += 1

            # Update column 16 (path with encore/)
            if re_exists:
                ws.cell(row=current_row, column=16).value = re_path
                stats['col16_populated'] += 1
            else:
                ws.cell(row=current_row, column=16).value = None
                stats['col16_blank'] += 1

            # Track both states
            if windows_exists and re_exists:
                stats['both_exist'] += 1
            elif not windows_exists and not re_exists:
                stats['both_missing'] += 1

            # Show first few updates
            if stats['total_rows'] <= 5:
                print(f"Row {current_row}: {library_name} (Experiment: {experiment})")
                print(f"  Column 15: {windows_filename if windows_exists else '(blank)'} - {'✓' if windows_exists else '✗'}")
                print(f"  Column 16: {re_path if re_exists else '(blank)'} - {'✓' if re_exists else '✗'}")
                print()

        current_row += 1

    # Print statistics
    print(f"\n{'='*80}")
    print("Statistics")
    print(f"{'='*80}")
    print(f"Total rows processed: {stats['total_rows']}")
    print(f"\nColumn 15 (reproducible_enriched_windows.tsv.gz):")
    print(f"  Populated: {stats['col15_populated']}")
    print(f"  Blank: {stats['col15_blank']}")
    print(f"\nColumn 16 (encore/reproducible_enriched_re.tsv.gz):")
    print(f"  Populated: {stats['col16_populated']}")
    print(f"  Blank: {stats['col16_blank']}")
    print(f"\nBoth files status:")
    print(f"  Both exist: {stats['both_exist']}")
    print(f"  One missing: {stats['total_rows'] - stats['both_exist'] - stats['both_missing']}")
    print(f"  Both missing: {stats['both_missing']}")

    # Save workbook
    wb.save(filename)
    print(f"\nUpdated file saved to: {filename}")

    return stats

def verify_files_by_experiment(filename):
    """
    Show which experiments are missing which file types.
    """
    print(f"\n{'='*80}")
    print("Experiments with missing files")
    print(f"{'='*80}\n")

    wb = openpyxl.load_workbook(filename)
    ws = wb['Metadata']

    # Find header row
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    # Track experiments (not individual samples)
    experiments_checked = set()
    missing_windows = []
    missing_re = []

    current_row = header_row + 1
    while True:
        library_name = ws.cell(row=current_row, column=1).value
        if not library_name:
            break

        parts = library_name.split('_')
        if len(parts) >= 3:
            experiment = '_'.join(parts[:3])

            # Only check each experiment once (not all 4 samples)
            if experiment not in experiments_checked:
                experiments_checked.add(experiment)

                # Check files
                windows_path = f"encore/{experiment}.reproducible_enriched_windows.tsv.gz"
                re_path = f"encore/{experiment}.reproducible_enriched_re.tsv.gz"

                if not Path(windows_path).exists():
                    missing_windows.append(experiment)

                if not Path(re_path).exists():
                    missing_re.append(experiment)

        current_row += 1

    print(f"Total unique experiments checked: {len(experiments_checked)}")
    print(f"\nMissing reproducible_enriched_windows.tsv.gz: {len(missing_windows)}")
    if missing_windows:
        for exp in missing_windows:
            print(f"  - {exp}")

    print(f"\nMissing reproducible_enriched_re.tsv.gz: {len(missing_re)}")
    if missing_re:
        for exp in missing_re:
            print(f"  - {exp}")

def main():
    filename = 'GEO_submission_encore_BY.xlsx'

    # Update processed files
    stats = update_processed_files(filename)

    # Show which experiments are missing files
    verify_files_by_experiment(filename)

    print(f"\n{'='*80}")
    print("Summary")
    print(f"{'='*80}")
    print(f"✓ Updated {stats['total_rows']} rows")
    print(f"✓ Column 15 populated: {stats['col15_populated']} / {stats['total_rows']}")
    print(f"✓ Column 16 populated: {stats['col16_populated']} / {stats['total_rows']}")

if __name__ == "__main__":
    main()
