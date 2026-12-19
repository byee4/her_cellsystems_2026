#!/usr/bin/env python3
"""
Script to update GEO submission Excel files to include accession numbers in titles.
This ensures all titles are unique.
"""

import openpyxl
import re
from pathlib import Path

def extract_accession_from_library_name(library_name):
    """Return the 4- or 5-digit accession in library_name.

    The accession must occur between underscores, for example
    ALPHA_K562_4001_IP_rep1 returns 4001. Empty or unmatched names return None.
    """
    if not library_name:
        return None

    # Pattern to match accession number (4-5 digits)
    match = re.search(r'_(\d{4,5})_', library_name)
    if match:
        return match.group(1)
    return None

def update_geo_submission_file(filename):
    """Insert accessions into GEO sample titles in filename.

    filename is an .xlsx workbook with a Metadata sheet, a SAMPLES marker
    and a *library name header. Insert each accession after the leading RBP
    name, or prefix the title; titles already containing it in brackets or
    parentheses are preserved. Save the updated workbook and *_backup.xlsx.
    Return (updated_count, skipped_count), or None without required markers.
    Workbook and filesystem errors propagate.
    """
    print(f"\n{'='*70}")
    print(f"Processing: {filename}")
    print(f"{'='*70}")

    # Load workbook
    wb = openpyxl.load_workbook(filename)
    ws = wb['Metadata']

    # Find SAMPLES section
    samples_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == 'SAMPLES':
            samples_row = i
            break

    if not samples_row:
        print("ERROR: Could not find SAMPLES section")
        return

    print(f"Found SAMPLES section at row {samples_row}")

    # Find header row (should be a few rows after SAMPLES)
    header_row = None
    for i in range(samples_row + 1, samples_row + 20):
        cell_value = ws.cell(row=i, column=1).value
        if cell_value and str(cell_value).strip() == '*library name':
            header_row = i
            break

    if not header_row:
        print("ERROR: Could not find header row")
        return

    print(f"Found header row at row {header_row}")

    # Process data rows
    updated_count = 0
    skipped_count = 0
    current_row = header_row + 1

    while True:
        library_name = ws.cell(row=current_row, column=1).value
        current_title = ws.cell(row=current_row, column=2).value

        # Stop if we hit an empty row
        if not library_name:
            break

        # Extract accession number
        accession = extract_accession_from_library_name(library_name)

        if not accession:
            print(f"  Row {current_row}: Could not extract accession from '{library_name}', skipping")
            skipped_count += 1
            current_row += 1
            continue

        # Check if accession already in title
        if f"({accession})" in current_title or f"[{accession}]" in current_title:
            skipped_count += 1
            current_row += 1
            continue

        # Extract RBP name (first part before cell line)
        # Example: DEK_HepG2_4020_IP_rep1 -> DEK
        rbp_match = re.match(r'^([^_]+)_', library_name)
        rbp_name = rbp_match.group(1) if rbp_match else ""

        # Update title to include accession number
        # Pattern: "RBP eCLIP in CELLLINE cells, TYPE replicate N"
        # New pattern: "RBP (ACCESSION) eCLIP in CELLLINE cells, TYPE replicate N"

        if rbp_name and current_title.startswith(rbp_name):
            # Insert accession after RBP name
            new_title = current_title.replace(rbp_name, f"{rbp_name} ({accession})", 1)
        else:
            # Fallback: add accession at the beginning
            new_title = f"({accession}) {current_title}"

        # Update cell
        ws.cell(row=current_row, column=2).value = new_title
        updated_count += 1

        if updated_count <= 5:  # Show first 5 updates
            print(f"  Row {current_row}:")
            print(f"    Old: {current_title}")
            print(f"    New: {new_title}")

        current_row += 1

    print(f"\nProcessed {current_row - header_row - 1} rows")
    print(f"  Updated: {updated_count} titles")
    print(f"  Skipped: {skipped_count} titles (already have accession or error)")

    # Save updated file
    # Create backup first
    backup_file = filename.replace('.xlsx', '_backup.xlsx')
    wb.save(backup_file)
    print(f"\nBackup saved to: {backup_file}")

    # Save to original file
    wb.save(filename)
    print(f"Updated file saved to: {filename}")

    return updated_count, skipped_count

def verify_unique_titles(filename):
    """Print whether sample titles in filename are unique.

    filename is an .xlsx workbook with a Metadata sheet and a *library name
    header. Report duplicates among nonempty titles before the first empty
    library cell. Return None without modifying the workbook. Workbook and
    filesystem errors propagate.
    """
    wb = openpyxl.load_workbook(filename)
    ws = wb['Metadata']

    # Find header row
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    if not header_row:
        return

    # Collect all titles
    titles = []
    current_row = header_row + 1
    while True:
        library_name = ws.cell(row=current_row, column=1).value
        title = ws.cell(row=current_row, column=2).value

        if not library_name:
            break

        if title:
            titles.append(title)

        current_row += 1

    # Check for duplicates
    unique_titles = set(titles)

    print(f"\n{'='*70}")
    print(f"Title uniqueness check for {Path(filename).name}")
    print(f"{'='*70}")
    print(f"Total titles: {len(titles)}")
    print(f"Unique titles: {len(unique_titles)}")

    if len(titles) == len(unique_titles):
        print("✓ All titles are unique!")
    else:
        print("✗ WARNING: Duplicate titles found!")
        # Find duplicates
        from collections import Counter
        title_counts = Counter(titles)
        duplicates = {title: count for title, count in title_counts.items() if count > 1}
        print(f"\nDuplicate titles ({len(duplicates)}):")
        for title, count in duplicates.items():
            print(f"  [{count}x] {title}")

def main():
    files_to_update = [
        'GEO_submission_encore.xlsx',
        'GEO_submission_encore2.xlsx'
    ]

    total_updated = 0
    total_skipped = 0

    for filename in files_to_update:
        if Path(filename).exists():
            updated, skipped = update_geo_submission_file(filename)
            total_updated += updated
            total_skipped += skipped
        else:
            print(f"\nWARNING: File not found: {filename}")

    print(f"\n{'='*70}")
    print("Summary")
    print(f"{'='*70}")
    print(f"Total titles updated: {total_updated}")
    print(f"Total titles skipped: {total_skipped}")

    # Verify uniqueness
    print(f"\n{'='*70}")
    print("Verifying title uniqueness...")
    print(f"{'='*70}")

    for filename in files_to_update:
        if Path(filename).exists():
            verify_unique_titles(filename)

if __name__ == "__main__":
    main()
