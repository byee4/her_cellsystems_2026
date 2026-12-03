#!/usr/bin/env python3
"""
Populate file paths in GEO_submission_encore2_BY.xlsx for all datasets.
- Column 15: reproducible_enriched_windows.tsv.gz (if exists)
- Column 16: encore2/reproducible_enriched_re.tsv.gz (if exists)
- Column 17: raw fastq.gz file from CSV (if exists)
"""

import pandas as pd
import openpyxl
import glob
from pathlib import Path

def get_raw_files_from_csvs():
    """
    Get mapping of library names to raw fastq files from CSV files.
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
        if 'Experiment' not in df.columns or 'Sample' not in df.columns:
            print(f"  WARNING: Missing required columns, skipping")
            continue

        # Find fastq columns (Input_fastq, CLIP_fastq)
        input_col = None
        clip_col = None
        for col in df.columns:
            if 'input_fastq' in col.lower():
                input_col = col
            if 'clip_fastq' in col.lower():
                clip_col = col

        if not input_col or not clip_col:
            print(f"  WARNING: Missing fastq columns, skipping")
            continue

        # Map samples to fastq files
        for _, row in df.iterrows():
            sample = row['Sample']
            experiment = row['Experiment']

            # Determine library name from sample
            # Sample format might be like: RBP_CELL_ACCESSION
            if pd.notna(row[input_col]):
                # This is an INPUT sample
                # Try to match to library names
                # We'll store by experiment and replicate
                pass

        # Alternative: just extract from file paths
        for _, row in df.iterrows():
            if pd.notna(row[input_col]):
                input_path = row[input_col]
                basename = Path(input_path).name
                # Store by basename for matching later
                raw_file_map[basename] = input_path

            if pd.notna(row[clip_col]):
                clip_path = row[clip_col]
                basename = Path(clip_path).name
                raw_file_map[basename] = clip_path

        print(f"  Collected {len(raw_file_map)} raw file paths")

    print(f"\nTotal raw file paths collected: {len(raw_file_map)}")
    return raw_file_map

def populate_file_paths(filename):
    """
    Populate all file path columns in the Excel file.
    """
    print(f"\n{'='*80}")
    print(f"Populating file paths in {filename}")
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
        'col15_populated': 0,
        'col16_populated': 0,
        'col17_populated': 0,
        'col15_blank': 0,
        'col16_blank': 0,
        'col17_blank': 0
    }

    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        stats['total_rows'] += 1

        # Extract experiment name and details
        parts = lib_name.split('_')
        if len(parts) >= 3:
            experiment = '_'.join(parts[:3])
            accession = parts[2]

            # Check for processed files
            # Column 15: reproducible_enriched_windows.tsv.gz
            windows_file = f"{experiment}.reproducible_enriched_windows.tsv.gz"
            windows_path = f"encore2/{windows_file}"
            if Path(windows_path).exists():
                ws.cell(row=current_row, column=15).value = windows_file
                stats['col15_populated'] += 1
            else:
                ws.cell(row=current_row, column=15).value = None
                stats['col15_blank'] += 1

            # Column 16: encore2/reproducible_enriched_re.tsv.gz (leave blank - doesn't exist in encore2)
            ws.cell(row=current_row, column=16).value = None
            stats['col16_blank'] += 1

            # Column 17: raw fastq file
            # Determine expected raw file name based on library name
            # Observed patterns in encore2/raw/:
            #   - ACCESSION-IP#_S#_L00#_R1_001.fastq.gz (with dash)
            #   - ACCESSION_IP#_S#_L00#_R1_001.fastq.gz (with underscore)
            #   - ACCESSION-INPUT#_S#_L00#_R1_001.fastq.gz
            #   - ACCESSION_INPUT#_S#_L00#_R1_001.fastq.gz

            # Parse library name
            if len(parts) >= 5:
                sample_type = parts[3]  # IP or INPUT
                rep_part = parts[4]  # rep1 or rep2
                rep_num = rep_part.replace('rep', '')

                # Try different naming patterns
                raw_file_found = None
                patterns_to_try = []

                # Pattern 1: ACCESSION-IP#_*.fastq.gz (with dash)
                if sample_type == 'IP':
                    patterns_to_try.append(f"{accession}-IP{rep_num}_*.fastq.gz")
                else:
                    patterns_to_try.append(f"{accession}-INPUT{rep_num}_*.fastq.gz")

                # Pattern 2: ACCESSION_IP#_*.fastq.gz (with underscore)
                if sample_type == 'IP':
                    patterns_to_try.append(f"{accession}_IP{rep_num}_*.fastq.gz")
                else:
                    patterns_to_try.append(f"{accession}_INPUT{rep_num}_*.fastq.gz")

                # Pattern 3: Any file with accession number
                patterns_to_try.append(f"{accession}*{rep_num}*.fastq.gz")

                # Try each pattern
                for pattern in patterns_to_try:
                    matches = list(Path('encore2/raw').glob(pattern))
                    if matches:
                        # Filter to ensure it matches the sample type
                        for match in matches:
                            fname = match.name.upper()
                            is_ip = 'IP' in fname and 'INPUT' not in fname
                            is_input = 'INPUT' in fname

                            if (sample_type == 'IP' and is_ip) or (sample_type == 'INPUT' and is_input):
                                # Check replicate number matches
                                if rep_num in match.name:
                                    raw_file_found = match.name
                                    break
                    if raw_file_found:
                        break

                if raw_file_found:
                    ws.cell(row=current_row, column=17).value = raw_file_found
                    stats['col17_populated'] += 1
                else:
                    ws.cell(row=current_row, column=17).value = None
                    stats['col17_blank'] += 1

        current_row += 1

    print(f"Processed {stats['total_rows']} rows")
    print(f"\nColumn 15 (reproducible_enriched_windows.tsv.gz):")
    print(f"  Populated: {stats['col15_populated']}")
    print(f"  Blank: {stats['col15_blank']}")
    print(f"\nColumn 16 (encore2/reproducible_enriched_re.tsv.gz):")
    print(f"  Populated: {stats['col16_populated']}")
    print(f"  Blank: {stats['col16_blank']}")
    print(f"\nColumn 17 (raw fastq file):")
    print(f"  Populated: {stats['col17_populated']}")
    print(f"  Blank: {stats['col17_blank']}")

    # Save workbook
    wb.save(filename)
    print(f"\nUpdated Excel file saved")

    return stats

def main():
    filename = 'GEO_submission_encore2_BY.xlsx'

    # Populate file paths
    stats = populate_file_paths(filename)

    # Summary
    print(f"\n{'='*80}")
    print("Summary")
    print(f"{'='*80}")
    print(f"Total rows: {stats['total_rows']}")
    print(f"Processed file windows populated: {stats['col15_populated']} / {stats['total_rows']}")
    print(f"Processed file re populated: {stats['col16_populated']} / {stats['total_rows']}")
    print(f"Raw files populated: {stats['col17_populated']} / {stats['total_rows']}")

if __name__ == "__main__":
    main()
