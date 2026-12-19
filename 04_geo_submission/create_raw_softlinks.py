#!/usr/bin/env python3
"""
Script to create softlinks to raw fastq.gz files from CSV metadata files.
Creates 'raw' folders for encore and encore2 projects with softlinks to raw files.
Reports missing files in missing_files.txt
"""

import pandas as pd
import os
import glob
from pathlib import Path

def process_project(project_name, csv_pattern):
    """
    Process a project: extract fastq paths, verify existence, create softlinks.

    Args:
        project_name: Name of project (encore or encore2)
        csv_pattern: Glob pattern to find CSV files
    """
    print(f"\n{'='*60}")
    print(f"Processing {project_name} project")
    print(f"{'='*60}")

    # Find all CSV files
    csv_files = glob.glob(csv_pattern)
    print(f"Found {len(csv_files)} CSV files:")
    for csv in csv_files:
        print(f"  - {csv}")

    # Collect all fastq paths
    all_fastq_paths = set()

    for csv_file in csv_files:
        print(f"\nProcessing {csv_file}...")
        df = pd.read_csv(csv_file)

        # Extract Input_fastq and CLIP_fastq columns
        if 'Input_fastq' in df.columns:
            input_paths = df['Input_fastq'].dropna().unique()
            all_fastq_paths.update(input_paths)
            print(f"  Found {len(input_paths)} unique Input_fastq paths")

        if 'CLIP_fastq' in df.columns:
            clip_paths = df['CLIP_fastq'].dropna().unique()
            all_fastq_paths.update(clip_paths)
            print(f"  Found {len(clip_paths)} unique CLIP_fastq paths")

    print(f"\nTotal unique fastq.gz paths for {project_name}: {len(all_fastq_paths)}")

    # Verify existence and categorize
    existing_files = []
    missing_files = []

    print(f"\nVerifying file existence...")
    for path in sorted(all_fastq_paths):
        if os.path.exists(path):
            existing_files.append(path)
        else:
            missing_files.append(path)

    print(f"  Existing files: {len(existing_files)}")
    print(f"  Missing files: {len(missing_files)}")

    return existing_files, missing_files

def create_raw_folder_with_softlinks(project_name, existing_files):
    """Create a project's raw directory and symlink the supplied existing files.

    Args:
        project_name: Project directory, normally encore or encore2, relative
            to the working directory.
        existing_files: Existing source paths, normally absolute, whose
            basenames become links under ``<project_name>/raw``. Repeated
            calls skip links already pointing to the same source.

    Returns:
        None. Prints counts of created and already-existing links; source
        files are unchanged.
    """
    raw_dir = f"{project_name}/raw"

    # Create raw directory
    os.makedirs(raw_dir, exist_ok=True)
    print(f"\nCreated directory: {raw_dir}")

    # Create softlinks
    print(f"Creating softlinks...")
    created_count = 0
    skipped_count = 0

    for file_path in existing_files:
        basename = os.path.basename(file_path)
        link_path = os.path.join(raw_dir, basename)

        # Check if softlink already exists
        if os.path.exists(link_path):
            if os.path.islink(link_path) and os.readlink(link_path) == file_path:
                skipped_count += 1
                continue
            else:
                # Remove existing file/link if it's different
                os.remove(link_path)

        # Create softlink
        os.symlink(file_path, link_path)
        created_count += 1

    print(f"  Created: {created_count} softlinks")
    print(f"  Skipped (already exist): {skipped_count} softlinks")
    print(f"  Total files in {raw_dir}: {len(existing_files)}")

def write_missing_files_report(missing_files_encore, missing_files_encore2):
    """
    Write missing files report to missing_files.txt
    """
    report_file = "missing_files.txt"

    with open(report_file, 'w') as f:
        f.write("Missing Raw FastQ Files Report\n")
        f.write("="*70 + "\n\n")

        f.write(f"ENCORE Project - Missing Files: {len(missing_files_encore)}\n")
        f.write("-"*70 + "\n")
        for path in sorted(missing_files_encore):
            f.write(f"{path}\n")

        f.write(f"\n\nENCORE2 Project - Missing Files: {len(missing_files_encore2)}\n")
        f.write("-"*70 + "\n")
        for path in sorted(missing_files_encore2):
            f.write(f"{path}\n")

        f.write(f"\n\nSummary\n")
        f.write("-"*70 + "\n")
        f.write(f"Total missing files (encore): {len(missing_files_encore)}\n")
        f.write(f"Total missing files (encore2): {len(missing_files_encore2)}\n")
        f.write(f"Total missing files (all): {len(missing_files_encore) + len(missing_files_encore2)}\n")

    print(f"\nMissing files report written to: {report_file}")

def main():
    # Process encore project
    encore_existing, encore_missing = process_project(
        "encore",
        "encore/*.csv"
    )

    # Process encore2 project
    encore2_existing, encore2_missing = process_project(
        "encore2",
        "encore2/*.csv"
    )

    # Create raw folders and softlinks
    print(f"\n{'='*60}")
    print("Creating raw folders and softlinks")
    print(f"{'='*60}")

    create_raw_folder_with_softlinks("encore", encore_existing)
    create_raw_folder_with_softlinks("encore2", encore2_existing)

    # Write missing files report
    if encore_missing or encore2_missing:
        print(f"\n{'='*60}")
        print("Writing missing files report")
        print(f"{'='*60}")
        write_missing_files_report(encore_missing, encore2_missing)
    else:
        print("\nNo missing files found!")

    print(f"\n{'='*60}")
    print("Summary")
    print(f"{'='*60}")
    print(f"Encore project:")
    print(f"  - Softlinks created: {len(encore_existing)}")
    print(f"  - Missing files: {len(encore_missing)}")
    print(f"\nEncore2 project:")
    print(f"  - Softlinks created: {len(encore2_existing)}")
    print(f"  - Missing files: {len(encore2_missing)}")
    print(f"\nRaw folders created:")
    print(f"  - encore/raw")
    print(f"  - encore2/raw")

if __name__ == "__main__":
    main()
