#!/usr/bin/env python3
"""
Fix all processed file names to use "_re" instead of "_windows"
All files in encore/ use reproducible_enriched_re.tsv.gz
"""

import openpyxl
from pathlib import Path
import re

def fix_all_processed_files(filename):
    """
    Fix all entries to use correct filename pattern (_re instead of _windows).
    """
    print(f"\n{'='*80}")
    print(f"Fixing all processed file names in: {filename}")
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

    # Process each row
    fixed_count = 0
    error_count = 0
    current_row = header_row + 1

    while True:
        library_name = ws.cell(row=current_row, column=1).value

        if not library_name:
            break

        # Get experiment name from library name (RBP_CELLLINE_ACCESSION)
        parts = library_name.split('_')
        if len(parts) >= 3:
            experiment = '_'.join(parts[:3])

            # Current values
            col15_value = ws.cell(row=current_row, column=15).value
            col16_value = ws.cell(row=current_row, column=16).value

            # Correct values - use _re.tsv.gz instead of _windows.tsv.gz
            correct_filename = f"{experiment}.reproducible_enriched_re.tsv.gz"
            correct_path = f"encore/{correct_filename}"

            # Only update if different from current value
            needs_update = (col15_value != correct_filename) or (col16_value != correct_path)

            if needs_update:
                # Verify file exists
                if Path(correct_path).exists():
                    # Update both columns
                    ws.cell(row=current_row, column=15).value = correct_filename
                    ws.cell(row=current_row, column=16).value = correct_path

                    if fixed_count < 5:  # Show first 5
                        print(f"Row {current_row}: {library_name}")
                        print(f"  Column 15: {col15_value} -> {correct_filename}")
                        print(f"  Column 16: {col16_value} -> {correct_path}")
                        print(f"  ✓ File exists\n")

                    fixed_count += 1
                else:
                    print(f"ERROR Row {current_row}: File not found: {correct_path}")
                    error_count += 1

        current_row += 1

    total_rows = current_row - header_row - 1
    print(f"Processed {total_rows} rows")
    print(f"Fixed {fixed_count} rows")
    print(f"Errors: {error_count} rows")

    # Save workbook
    wb.save(filename)
    print(f"\nUpdated file saved to: {filename}")

    return fixed_count, error_count

def main():
    filename = 'GEO_submission_encore_BY.xlsx'
    fixed, errors = fix_all_processed_files(filename)

    print(f"\n{'='*80}")
    print("Summary")
    print(f"{'='*80}")
    print(f"Fixed rows: {fixed}")
    print(f"Errors: {errors}")

    if errors == 0:
        print("✓ All processed files fixed successfully!")
    else:
        print("✗ Some files could not be fixed (see errors above)")

if __name__ == "__main__":
    main()
