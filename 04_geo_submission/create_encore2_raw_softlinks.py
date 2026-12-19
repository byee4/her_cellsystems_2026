#!/usr/bin/env python3
"""
Create softlinks for raw fastq.gz files from encore2 CSV files.
Then update GEO_submission_encore2_BY.xlsx with the raw file paths.
"""

import pandas as pd
import openpyxl
import glob
import os
from pathlib import Path

def get_raw_files_from_csvs():
    """Group reviewed encore2 FASTQ paths by experiment and replicate.

    Reads ``encore2/*.reviewed.csv`` relative to the working directory. Files
    need Experiment, Sample, Input_replicate, CLIP_replicate and input/CLIP
    FASTQ columns. Incomplete files are skipped and absent paths are omitted.
    No files or symlinks are created by this reader.

    Returns:
        Nested dict ``{experiment: {replicate: {fraction: path}}}``, where
        fractions are INPUT and IP and paths retain their input spelling.
    """
    raw_file_map = {}
    csv_files = glob.glob('encore2/*.reviewed.csv')

    print("="*80)
    print("Reading raw file paths from encore2 CSV files")
    print("="*80)

    for csv_file in csv_files:
        print(f"\nReading {csv_file}...")
        df = pd.read_csv(csv_file)

        # Check for required columns
        required_cols = ['Experiment', 'Sample', 'Input_replicate', 'CLIP_replicate']
        missing = [col for col in required_cols if col not in df.columns]
        if missing:
            print(f"  WARNING: Missing columns {missing}, skipping")
            continue

        # Find fastq columns
        input_fastq_col = None
        clip_fastq_col = None
        for col in df.columns:
            if 'input_fastq' in col.lower() and 'fastq' in col.lower():
                input_fastq_col = col
            if 'clip_fastq' in col.lower() and 'fastq' in col.lower():
                clip_fastq_col = col

        if not input_fastq_col or not clip_fastq_col:
            print(f"  WARNING: Missing fastq columns, skipping")
            continue

        # Map experiment -> replicate -> sample_type -> fastq_path
        for _, row in df.iterrows():
            experiment = row['Experiment']
            input_rep = row['Input_replicate']
            clip_rep = row['CLIP_replicate']

            if experiment not in raw_file_map:
                raw_file_map[experiment] = {}

            # INPUT files
            if pd.notna(row[input_fastq_col]):
                if input_rep not in raw_file_map[experiment]:
                    raw_file_map[experiment][input_rep] = {}
                raw_file_map[experiment][input_rep]['INPUT'] = row[input_fastq_col]

            # CLIP/IP files
            if pd.notna(row[clip_fastq_col]):
                if clip_rep not in raw_file_map[experiment]:
                    raw_file_map[experiment][clip_rep] = {}
                raw_file_map[experiment][clip_rep]['IP'] = row[clip_fastq_col]

        print(f"  Collected raw file info for {len(set(df['Experiment']))} experiments")

    print(f"\nTotal experiments with raw file info: {len(raw_file_map)}")
    return raw_file_map

def create_softlinks(raw_file_map):
    """
    Create softlinks in encore2/raw/ for all raw files.
    """
    print(f"\n{'='*80}")
    print("Creating softlinks in encore2/raw/")
    print(f"{'='*80}\n")

    # Ensure encore2/raw directory exists
    raw_dir = Path('encore2/raw')
    raw_dir.mkdir(exist_ok=True)

    stats = {
        'total_files': 0,
        'created': 0,
        'already_exist': 0,
        'missing_source': 0
    }

    for experiment, reps in raw_file_map.items():
        for rep, sample_types in reps.items():
            for sample_type, source_path in sample_types.items():
                stats['total_files'] += 1

                # Get basename for the softlink
                basename = os.path.basename(source_path)
                link_path = raw_dir / basename

                # Check if source file exists
                if not Path(source_path).exists():
                    stats['missing_source'] += 1
                    if stats['missing_source'] <= 5:  # Show first 5
                        print(f"  WARNING: Source file not found: {source_path}")
                    continue

                # Check if softlink already exists
                if link_path.exists():
                    if link_path.is_symlink() and os.readlink(link_path) == source_path:
                        stats['already_exist'] += 1
                        continue
                    else:
                        # Remove existing file/link if different
                        link_path.unlink()

                # Create softlink
                link_path.symlink_to(source_path)
                stats['created'] += 1

                if stats['created'] <= 5:  # Show first 5
                    print(f"  Created: {basename} -> {source_path}")

    print(f"\nSoftlink creation summary:")
    print(f"  Total files: {stats['total_files']}")
    print(f"  Created: {stats['created']}")
    print(f"  Already exist: {stats['already_exist']}")
    print(f"  Missing source: {stats['missing_source']}")

    return stats

def update_excel_with_raw_files(filename, raw_file_map):
    """
    Update Excel file with raw file paths.
    """
    print(f"\n{'='*80}")
    print(f"Updating {filename} with raw file paths")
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
        'updated': 0,
        'not_found': 0,
        'already_filled': 0
    }

    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        stats['total_rows'] += 1

        # Check if raw file already filled
        current_val = ws.cell(row=current_row, column=17).value
        if current_val:
            stats['already_filled'] += 1
            current_row += 1
            continue

        # Parse library name: RBP_CELL_ACCESSION_TYPE_repN
        parts = lib_name.split('_')
        if len(parts) >= 5:
            experiment = '_'.join(parts[:3])
            sample_type = parts[3]  # IP or INPUT
            rep_num = int(parts[4].replace('rep', ''))

            # Look up in raw_file_map
            if experiment in raw_file_map:
                if rep_num in raw_file_map[experiment]:
                    if sample_type in raw_file_map[experiment][rep_num]:
                        source_path = raw_file_map[experiment][rep_num][sample_type]
                        basename = os.path.basename(source_path)

                        # Verify the softlink exists in encore2/raw/
                        link_path = Path('encore2/raw') / basename
                        if link_path.exists():
                            # Update Excel with just the basename
                            ws.cell(row=current_row, column=17).value = basename
                            stats['updated'] += 1

                            if stats['updated'] <= 5:  # Show first 5
                                print(f"  Row {current_row}: {lib_name} -> {basename}")
                        else:
                            stats['not_found'] += 1
                    else:
                        stats['not_found'] += 1
                else:
                    stats['not_found'] += 1
            else:
                stats['not_found'] += 1

        current_row += 1

    print(f"\nExcel update summary:")
    print(f"  Total rows: {stats['total_rows']}")
    print(f"  Updated: {stats['updated']}")
    print(f"  Already filled: {stats['already_filled']}")
    print(f"  Not found: {stats['not_found']}")

    # Save workbook
    wb.save(filename)
    print(f"\nUpdated Excel file saved")

    return stats

def verify_results(filename):
    """
    Verify the final results.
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

    total_rows = 0
    filled_raw_files = 0
    blank_raw_files = 0

    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        total_rows += 1
        raw_file = ws.cell(row=current_row, column=17).value
        if raw_file:
            filled_raw_files += 1
            # Verify file exists
            if not Path(f'encore2/raw/{raw_file}').exists():
                print(f"  WARNING: Raw file doesn't exist: {raw_file}")
        else:
            blank_raw_files += 1

        current_row += 1

    print(f"Total samples: {total_rows}")
    print(f"Raw files populated: {filled_raw_files} ({filled_raw_files*100//total_rows}%)")
    print(f"Raw files blank: {blank_raw_files} ({blank_raw_files*100//total_rows}%)")

    # Count softlinks in encore2/raw/
    raw_dir = Path('encore2/raw')
    softlinks = list(raw_dir.glob('*.fastq.gz'))
    print(f"\nTotal fastq.gz files in encore2/raw/: {len(softlinks)}")

def main():
    # Step 1: Get raw file paths from CSVs
    raw_file_map = get_raw_files_from_csvs()

    # Step 2: Create softlinks
    softlink_stats = create_softlinks(raw_file_map)

    # Step 3: Update Excel file
    excel_file = 'GEO_submission_encore2_BY.xlsx'
    excel_stats = update_excel_with_raw_files(excel_file, raw_file_map)

    # Step 4: Verify results
    verify_results(excel_file)

    # Summary
    print(f"\n{'='*80}")
    print("Summary")
    print(f"{'='*80}")
    print(f"✓ Created {softlink_stats['created']} new softlinks")
    print(f"✓ Updated {excel_stats['updated']} Excel rows with raw file paths")
    print(f"✓ Total raw files now in encore2/raw/: {softlink_stats['created'] + softlink_stats['already_exist']}")

if __name__ == "__main__":
    main()
