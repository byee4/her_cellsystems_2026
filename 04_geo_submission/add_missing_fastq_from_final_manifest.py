#!/usr/bin/env python3
"""
Add missing raw fastq.gz files for 5 experiments using Skipper_manifest_FINAL.csv.
Creates softlinks and updates GEO_submission_encore2_BY.xlsx.
"""

import pandas as pd
import openpyxl
import os
import shutil
from pathlib import Path
from collections import defaultdict

def get_fastq_files_from_final_manifest():
    """
    Get fastq file paths for missing experiments from FINAL manifest.
    Returns: {library_name: fastq_path}
    """
    csv_file = '/tscc/projects/ps-yeolab5/encode5/processing/Skipper_manifest_FINAL.csv'

    # Experiments we need
    needed_experiments = [
        'USP39_K562_5116',
        'PABPC1_K562_5117',
        'EIF2S1_K562_5130',
        'EIF1_K562_5134',
        'CNOT3_K562_5133'
    ]

    print("="*80)
    print("Reading Skipper_manifest_FINAL.csv")
    print("="*80)

    df = pd.read_csv(csv_file)
    library_to_fastq = {}

    for experiment in needed_experiments:
        exp_data = df[df['Experiment'] == experiment]

        if len(exp_data) == 0:
            print(f"WARNING: {experiment} not found in CSV")
            continue

        print(f"\n{experiment}:")

        for _, row in exp_data.iterrows():
            input_rep = int(row['Input_replicate'])
            clip_rep = int(row['CLIP_replicate'])

            # INPUT library
            input_lib_name = f"{experiment}_INPUT_rep{input_rep}"
            input_fastq = row['Input_fastq']
            library_to_fastq[input_lib_name] = input_fastq
            print(f"  {input_lib_name}: {Path(input_fastq).name}")

            # IP/CLIP library
            ip_lib_name = f"{experiment}_IP_rep{clip_rep}"
            clip_fastq = row['CLIP_fastq']
            library_to_fastq[ip_lib_name] = clip_fastq
            print(f"  {ip_lib_name}: {Path(clip_fastq).name}")

    print(f"\nTotal library -> fastq mappings: {len(library_to_fastq)}")
    return library_to_fastq

def verify_fastq_files_exist(library_to_fastq):
    """Verify that all source fastq files exist."""
    print(f"\n{'='*80}")
    print("Verifying source files exist")
    print(f"{'='*80}\n")

    missing = []
    for lib_name, fastq_path in library_to_fastq.items():
        if not Path(fastq_path).exists():
            missing.append((lib_name, fastq_path))
            print(f"  ✗ Missing: {fastq_path}")

    if missing:
        print(f"\n❌ ERROR: {len(missing)} source files not found!")
        return False
    else:
        print(f"✓ All {len(library_to_fastq)} source files exist")
        return True

def create_softlinks(library_to_fastq):
    """Create softlinks in encore2/raw/."""
    print(f"\n{'='*80}")
    print("Creating softlinks in encore2/raw/")
    print(f"{'='*80}\n")

    raw_dir = Path('encore2/raw')
    raw_dir.mkdir(exist_ok=True)

    stats = {
        'created': 0,
        'already_exist': 0
    }

    for lib_name, source_path in library_to_fastq.items():
        basename = os.path.basename(source_path)
        link_path = raw_dir / basename

        # Check if link already exists
        if link_path.exists():
            stats['already_exist'] += 1
            continue

        # Create softlink
        link_path.symlink_to(source_path)
        stats['created'] += 1

        if stats['created'] <= 10:
            print(f"  Created: {basename}")

    print(f"\nSoftlink creation summary:")
    print(f"  Created: {stats['created']}")
    print(f"  Already exist: {stats['already_exist']}")
    print(f"  Total: {stats['created'] + stats['already_exist']}")

    return stats

def update_excel_with_fastq_paths(filename, library_to_fastq):
    """Update Excel file with raw fastq paths."""
    print(f"\n{'='*80}")
    print(f"Updating {filename} with raw file paths")
    print(f"{'='*80}\n")

    # Create backup
    backup_file = filename.replace('.xlsx', '_before_final_manifest_update.xlsx')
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
        'already_filled': 0,
        'not_found': 0
    }

    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        current_fastq = ws.cell(row=current_row, column=17).value
        stats['total_rows'] += 1

        # Check if already has raw file
        if current_fastq:
            stats['already_filled'] += 1
            current_row += 1
            continue

        # Look up in our mapping
        if lib_name in library_to_fastq:
            source_path = library_to_fastq[lib_name]
            basename = os.path.basename(source_path)

            # Verify softlink exists
            if Path(f'encore2/raw/{basename}').exists():
                ws.cell(row=current_row, column=17).value = basename
                stats['updated'] += 1

                if stats['updated'] <= 10:
                    print(f"  Row {current_row}: {lib_name}")
                    print(f"    -> {basename}")
            else:
                stats['not_found'] += 1
                print(f"  WARNING: Softlink not found: {basename}")
        else:
            stats['not_found'] += 1

        current_row += 1

    if stats['updated'] > 10:
        print(f"  ... and {stats['updated'] - 10} more updates")

    print(f"\nExcel update summary:")
    print(f"  Total rows: {stats['total_rows']}")
    print(f"  Updated: {stats['updated']}")
    print(f"  Already filled: {stats['already_filled']}")
    print(f"  Not found: {stats['not_found']}")

    # Save workbook
    wb.save(filename)
    print(f"\nUpdated Excel file saved")

    return stats

def verify_fastq_uniqueness(filename):
    """Verify all fastq files are unique."""
    print(f"\n{'='*80}")
    print("Verification: Checking fastq file uniqueness")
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
    total_rows = 0
    populated_rows = 0

    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        fastq_file = ws.cell(row=current_row, column=17).value

        total_rows += 1
        if fastq_file:
            populated_rows += 1
            fastq_to_rows[fastq_file].append((current_row, lib_name))

        current_row += 1

    # Find duplicates
    duplicates = {fastq: rows for fastq, rows in fastq_to_rows.items() if len(rows) > 1}

    print(f"Total samples: {total_rows}")
    print(f"With raw files: {populated_rows} ({populated_rows*100//total_rows}%)")
    print(f"Unique fastq files: {len(fastq_to_rows)}")
    print(f"Duplicate fastq files: {len(duplicates)}")

    if duplicates:
        print(f"\n❌ Found {len(duplicates)} duplicates:")
        for fastq, rows in list(duplicates.items())[:5]:
            print(f"\n  {fastq}:")
            for row, lib_name in rows:
                print(f"    Row {row}: {lib_name}")
        return False
    else:
        print(f"\n✓ All fastq files are unique!")
        return True

def main():
    filename = 'GEO_submission_encore2_BY.xlsx'

    # Step 1: Get fastq paths from FINAL manifest
    library_to_fastq = get_fastq_files_from_final_manifest()

    if not library_to_fastq:
        print("\n❌ ERROR: No fastq files found!")
        return

    # Step 2: Verify source files exist
    if not verify_fastq_files_exist(library_to_fastq):
        print("\n❌ ERROR: Some source files are missing!")
        return

    # Step 3: Create softlinks
    softlink_stats = create_softlinks(library_to_fastq)

    # Step 4: Update Excel
    excel_stats = update_excel_with_fastq_paths(filename, library_to_fastq)

    # Step 5: Verify uniqueness
    is_unique = verify_fastq_uniqueness(filename)

    # Summary
    print(f"\n{'='*80}")
    print("Summary")
    print(f"{'='*80}")
    print(f"Experiments processed: 5")
    print(f"Fastq files mapped: {len(library_to_fastq)}")
    print(f"Softlinks created: {softlink_stats['created']}")
    print(f"Excel rows updated: {excel_stats['updated']}")
    print(f"Fastq files unique: {'✓ Yes' if is_unique else '✗ No'}")

    if is_unique and excel_stats['updated'] == 20:
        print(f"\n✓ SUCCESS: All 20 missing raw files added and verified!")
    else:
        print(f"\n⚠ WARNING: Some issues detected, please review output above")

if __name__ == "__main__":
    main()
