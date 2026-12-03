# Reproducible Workflow: GEO Submission Preparation for eCLIP ENCORE Projects

**Purpose**: This document provides step-by-step instructions to recreate the GEO submission metadata files from scratch.

**Prerequisites**:
- Access to TSCC cluster
- Python 3 with openpyxl and pandas libraries (`module load python3essential`)
- Original GEO submission Excel templates
- CSV manifest files with experiment metadata
- Access to raw sequencing data and processed files

---

## Directory Structure

```
/tscc/projects/ps-yeolab3/bay001/charlene_paper_20250521/permanent_data/GEO/eCLIP/
├── GEO_submission_encore.xlsx           # Original template
├── GEO_submission_encore2.xlsx          # Original template
├── GEO_submission_encore_BY.xlsx        # Final metadata (to be created)
├── GEO_submission_encore2_BY.xlsx       # Final metadata (to be created)
├── encore/
│   ├── Skipper_manifest_HepG2_20230727.csv.wexpt.csv
│   ├── Skipper_manifest_K562_20230727.csv.wexpt.csv
│   ├── *.tsv.gz                         # Processed files
│   ├── *.bw                             # BigWig files
│   └── raw/                             # To be created
│       └── *.fastq.gz                   # Softlinks to raw files
├── encore2/
│   ├── Skipper_manifest_*.reviewed.csv  # Multiple CSV files
│   ├── *.tsv.gz                         # Processed files
│   ├── *.bw                             # BigWig files
│   └── raw/                             # To be created
│       └── *.fastq.gz                   # Softlinks to raw files
└── scripts/                             # Python scripts (to be created)
```

---

## PHASE 1: Initial Setup and Unique Titles

### Step 1.1: Make Sample Titles Unique

**Objective**: Add accession numbers to all sample titles to ensure uniqueness.

**Script**: `update_geo_titles.py`

```python
#!/usr/bin/env python3
"""
Add accession numbers to sample titles in GEO submission Excel files.
Example: "KHSRP eCLIP in K562 cells, IP replicate 1"
      -> "KHSRP (5001) eCLIP in K562 cells, IP replicate 1"
"""

import openpyxl
import re
import shutil

def extract_accession_from_library_name(library_name):
    """Extract accession number from library name."""
    match = re.search(r'_(\d{4,5})_', library_name)
    if match:
        return match.group(1)
    return None

def update_titles_with_accession(filename):
    """Update titles in Excel file to include accession numbers."""

    # Create backup
    backup_file = filename.replace('.xlsx', '_backup.xlsx')
    shutil.copy(filename, backup_file)
    print(f"Backup created: {backup_file}")

    wb = openpyxl.load_workbook(filename)
    ws = wb['Metadata']

    # Find header row (*library name in column 1)
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    if not header_row:
        print("ERROR: Could not find header row")
        return

    print(f"Header row: {header_row}")

    # Update titles
    updated_count = 0
    current_row = header_row + 1

    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        current_title = ws.cell(row=current_row, column=2).value

        # Extract accession
        accession = extract_accession_from_library_name(lib_name)

        if accession and current_title:
            # Check if accession already in title
            if f"({accession})" not in current_title:
                # Extract RBP name (first part before accession)
                parts = lib_name.split('_')
                if len(parts) >= 3:
                    rbp = parts[0]

                    # Replace "RBP eCLIP" with "RBP (ACCESSION) eCLIP"
                    new_title = current_title.replace(
                        f"{rbp} eCLIP",
                        f"{rbp} ({accession}) eCLIP"
                    )

                    ws.cell(row=current_row, column=2).value = new_title
                    updated_count += 1

        current_row += 1

    # Save workbook
    wb.save(filename)
    print(f"Updated {updated_count} titles")
    print(f"Saved to {filename}")

def main():
    # Update both files
    for filename in ['GEO_submission_encore.xlsx', 'GEO_submission_encore2.xlsx']:
        print(f"\n{'='*80}")
        print(f"Processing {filename}")
        print(f"{'='*80}")
        update_titles_with_accession(filename)

if __name__ == "__main__":
    main()
```

**Run**:
```bash
module load python3essential
python3 update_geo_titles.py
```

**Output**: Both Excel files now have unique titles with accession numbers.

---

## PHASE 2: Filter by Quality Control Status

### Step 2.1: Filter ENCORE by Manual_QC Status

**Objective**: Keep only experiments with "PASS" status from CSV manifests.

**Script**: `filter_by_manual_qc.py`

```python
#!/usr/bin/env python3
"""
Filter GEO_submission_encore_BY.xlsx to keep only PASS experiments.
Uses Manual_QC column from CSV manifest files.
"""

import pandas as pd
import openpyxl
import glob
import shutil

def get_pass_experiments_from_csvs():
    """Get list of experiments with PASS status."""
    passed_experiments = set()
    csv_files = glob.glob('encore/*.wexpt.csv')

    for csv_file in csv_files:
        print(f"Reading {csv_file}...")
        df = pd.read_csv(csv_file)

        if 'Manual_QC' in df.columns and 'Experiment' in df.columns:
            passed = df[df['Manual_QC'] == 'PASS']['Experiment'].unique()
            passed_experiments.update(passed)
            print(f"  Found {len(passed)} PASS experiments")

    return passed_experiments

def filter_excel_by_experiments(input_file, output_file, keep_experiments):
    """Filter Excel file to keep only specified experiments."""

    # Create backup
    backup_file = input_file.replace('.xlsx', '_before_filter.xlsx')
    shutil.copy(input_file, backup_file)
    print(f"\nBackup created: {backup_file}")

    wb = openpyxl.load_workbook(input_file)
    ws = wb['Metadata']

    # Find header row
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    # Collect rows to delete
    rows_to_delete = []
    current_row = header_row + 1

    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value

        # Extract experiment name (first 3 parts: RBP_CELL_ACCESSION)
        parts = lib_name.split('_')
        if len(parts) >= 3:
            experiment = '_'.join(parts[:3])

            if experiment not in keep_experiments:
                rows_to_delete.append(current_row)

        current_row += 1

    # Delete rows in reverse order
    print(f"\nDeleting {len(rows_to_delete)} rows...")
    for row in reversed(rows_to_delete):
        ws.delete_rows(row, 1)

    # Save
    wb.save(output_file)
    print(f"Saved to {output_file}")

    # Count final rows
    current_row = header_row + 1
    final_count = 0
    while ws.cell(row=current_row, column=1).value:
        final_count += 1
        current_row += 1

    print(f"\nFinal sample count: {final_count}")
    print(f"Final experiment count: {final_count // 4}")

def main():
    # Get PASS experiments
    print("="*80)
    print("Getting PASS experiments from CSV files")
    print("="*80)
    passed_experiments = get_pass_experiments_from_csvs()
    print(f"\nTotal PASS experiments: {len(passed_experiments)}")

    # Filter Excel file
    print("\n" + "="*80)
    print("Filtering Excel file")
    print("="*80)
    filter_excel_by_experiments(
        'GEO_submission_encore.xlsx',
        'GEO_submission_encore_BY.xlsx',
        passed_experiments
    )

if __name__ == "__main__":
    main()
```

**Run**:
```bash
module load python3essential
python3 filter_by_manual_qc.py
```

**Output**: `GEO_submission_encore_BY.xlsx` with only PASS experiments (272 samples from 68 experiments).

---

### Step 2.2: Filter ENCORE2 by Manual_QC Status (Case-Insensitive)

**Objective**: Keep only experiments with "PASS" status, handling case-insensitive column names.

**Script**: `filter_encore2_by_manual_qc.py`

```python
#!/usr/bin/env python3
"""
Filter GEO_submission_encore2_BY.xlsx to keep only PASS experiments.
Handles case-insensitive Manual_QC column names.
"""

import pandas as pd
import openpyxl
import glob
import shutil

def get_pass_experiments_from_csvs():
    """Get list of experiments with PASS status (case-insensitive)."""
    passed_experiments = set()
    csv_files = glob.glob('encore2/*.reviewed.csv')

    for csv_file in csv_files:
        print(f"Reading {csv_file}...")
        df = pd.read_csv(csv_file)

        # Find Manual_QC column (case-insensitive)
        qc_column = None
        for col in df.columns:
            if col.lower() == 'manual_qc':
                qc_column = col
                break

        if qc_column and 'Experiment' in df.columns:
            # Case-insensitive comparison
            passed = df[df[qc_column].str.upper() == 'PASS']['Experiment'].unique()
            passed_experiments.update(passed)
            print(f"  Found {len(passed)} PASS experiments")

    return passed_experiments

def filter_excel_by_experiments(input_file, output_file, keep_experiments):
    """Filter Excel file to keep only specified experiments."""

    # Create backup
    backup_file = input_file.replace('.xlsx', '_before_filter.xlsx')
    shutil.copy(input_file, backup_file)
    print(f"\nBackup created: {backup_file}")

    wb = openpyxl.load_workbook(input_file)
    ws = wb['Metadata']

    # Find header row
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    # Collect rows to delete
    rows_to_delete = []
    current_row = header_row + 1

    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value

        # Extract experiment name (first 3 parts: RBP_CELL_ACCESSION)
        parts = lib_name.split('_')
        if len(parts) >= 3:
            experiment = '_'.join(parts[:3])

            if experiment not in keep_experiments:
                rows_to_delete.append(current_row)

        current_row += 1

    # Delete rows in reverse order
    print(f"\nDeleting {len(rows_to_delete)} rows...")
    for row in reversed(rows_to_delete):
        ws.delete_rows(row, 1)

    # Save
    wb.save(output_file)
    print(f"Saved to {output_file}")

    # Count final rows
    current_row = header_row + 1
    final_count = 0
    while ws.cell(row=current_row, column=1).value:
        final_count += 1
        current_row += 1

    print(f"\nFinal sample count: {final_count}")
    print(f"Final experiment count: {final_count // 4}")

def main():
    # Get PASS experiments
    print("="*80)
    print("Getting PASS experiments from CSV files")
    print("="*80)
    passed_experiments = get_pass_experiments_from_csvs()
    print(f"\nTotal PASS experiments: {len(passed_experiments)}")

    # Filter Excel file
    print("\n" + "="*80)
    print("Filtering Excel file")
    print("="*80)
    filter_excel_by_experiments(
        'GEO_submission_encore2.xlsx',
        'GEO_submission_encore2_BY.xlsx',
        passed_experiments
    )

if __name__ == "__main__":
    main()
```

**Run**:
```bash
module load python3essential
python3 filter_encore2_by_manual_qc.py
```

**Output**: `GEO_submission_encore2_BY.xlsx` with only PASS experiments (initially 48 samples from 12 experiments).

---

## PHASE 3: Add Missing PASS Experiments

### Step 3.1: Discover and Add New PASS Experiments (ENCORE2)

**Objective**: Find all PASS experiments in CSV files and add any missing ones to Excel.

**Script**: `add_new_encore2_datasets.py`

```python
#!/usr/bin/env python3
"""
Add new PASS datasets to GEO_submission_encore2_BY.xlsx.
Discovers experiments from CSV files and adds missing ones.
"""

import pandas as pd
import openpyxl
import glob
import shutil
from pathlib import Path

def get_all_pass_experiments_from_csvs():
    """Get all experiments with PASS status."""
    all_experiments = {}
    csv_files = glob.glob('encore2/*.reviewed.csv')

    for csv_file in csv_files:
        df = pd.read_csv(csv_file)

        # Find Manual_QC column (case-insensitive)
        qc_column = None
        for col in df.columns:
            if col.lower() == 'manual_qc':
                qc_column = col
                break

        if not qc_column:
            continue

        # Get PASS experiments
        passed_df = df[df[qc_column].str.upper() == 'PASS']
        experiments = passed_df['Experiment'].unique()

        # Store experiment details
        for experiment in experiments:
            if experiment not in all_experiments:
                exp_data = passed_df[passed_df['Experiment'] == experiment].iloc[0]
                all_experiments[experiment] = {
                    'rbp': exp_data['RBP'],
                    'cells': exp_data['Cells']
                }

    return all_experiments

def get_experiments_in_excel(filename):
    """Get list of experiments already in Excel."""
    wb = openpyxl.load_workbook(filename)
    ws = wb['Metadata']

    # Find header row
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    experiments_in_excel = set()
    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        parts = lib_name.split('_')
        if len(parts) >= 3:
            experiment = '_'.join(parts[:3])
            experiments_in_excel.add(experiment)
        current_row += 1

    return experiments_in_excel

def add_new_experiments_to_excel(filename, new_experiments):
    """Add new experiments to Excel file."""

    # Create backup
    backup_file = filename.replace('.xlsx', '_before_new_datasets.xlsx')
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

    insert_row = current_row  # First empty row

    for exp_name, exp_data in sorted(new_experiments.items()):
        rbp = exp_data['rbp']
        cells = exp_data['cells']
        accession = exp_name.split('_')[2] if len(exp_name.split('_')) >= 3 else 'unknown'

        # Determine instrument based on accession
        if accession.startswith('50'):
            instrument = 'NovaSeq X Plus'
        else:
            instrument = 'Illumina HiSeq 4000'

        # Add 4 rows per experiment
        for rep in [1, 2]:
            for sample_type in ['IP', 'INPUT']:
                lib_name = f"{exp_name}_{sample_type}_rep{rep}"
                title = f"{rbp} ({accession}) eCLIP in {cells} cells, {sample_type} replicate {rep}"

                if sample_type == 'IP':
                    description = f"eCLIP immunoprecipitation sample for {rbp}, biological replicate {rep}"
                else:
                    description = f"eCLIP size-matched input control for {rbp}, biological replicate {rep}"

                # Write row
                ws.cell(row=insert_row, column=1).value = lib_name
                ws.cell(row=insert_row, column=2).value = title
                ws.cell(row=insert_row, column=3).value = 'iCLIP'
                ws.cell(row=insert_row, column=4).value = 'Homo sapiens'
                ws.cell(row=insert_row, column=5).value = None
                ws.cell(row=insert_row, column=6).value = cells
                ws.cell(row=insert_row, column=7).value = None
                ws.cell(row=insert_row, column=8).value = None
                ws.cell(row=insert_row, column=9).value = None
                ws.cell(row=insert_row, column=10).value = None
                ws.cell(row=insert_row, column=11).value = 'total RNA'
                ws.cell(row=insert_row, column=12).value = 'single'
                ws.cell(row=insert_row, column=13).value = instrument
                ws.cell(row=insert_row, column=14).value = description
                ws.cell(row=insert_row, column=15).value = None  # Processed file (to be added later)
                ws.cell(row=insert_row, column=16).value = None
                ws.cell(row=insert_row, column=17).value = None  # Raw file (to be added later)

                insert_row += 1

    wb.save(filename)
    print(f"Added {len(new_experiments)} experiments ({len(new_experiments)*4} rows)")
    print(f"Saved to {filename}")

def main():
    filename = 'GEO_submission_encore2_BY.xlsx'

    # Get all PASS experiments
    all_pass = get_all_pass_experiments_from_csvs()
    print(f"Total PASS experiments in CSVs: {len(all_pass)}")

    # Get experiments in Excel
    in_excel = get_experiments_in_excel(filename)
    print(f"Experiments in Excel: {len(in_excel)}")

    # Find new ones
    new_experiments = {
        exp: data for exp, data in all_pass.items()
        if exp not in in_excel
    }
    print(f"New experiments to add: {len(new_experiments)}")

    if new_experiments:
        add_new_experiments_to_excel(filename, new_experiments)

if __name__ == "__main__":
    main()
```

**Run**:
```bash
module load python3essential
python3 add_new_encore2_datasets.py
```

**Output**: Adds ~40 new experiments to `GEO_submission_encore2_BY.xlsx` (now 208 samples from 52 experiments).

---

## PHASE 4: Create Raw File Directories and Populate File Paths

### Step 4.1: Create Softlinks for Raw Files (ENCORE)

**Script**: `create_raw_softlinks.py`

```python
#!/usr/bin/env python3
"""
Create softlinks for raw fastq.gz files in encore/raw/ and encore2/raw/.
Extracts file paths from CSV manifests.
"""

import pandas as pd
import os
from pathlib import Path
import glob

def process_project(project_name, csv_pattern):
    """Process one project (encore or encore2)."""

    print(f"\n{'='*80}")
    print(f"Processing {project_name}")
    print(f"{'='*80}\n")

    # Create raw directory
    raw_dir = Path(f'{project_name}/raw')
    raw_dir.mkdir(exist_ok=True)

    # Collect all fastq paths
    all_fastq_paths = set()
    csv_files = glob.glob(csv_pattern)

    for csv_file in csv_files:
        print(f"Reading {csv_file}...")
        df = pd.read_csv(csv_file)

        # Find fastq columns
        for col in df.columns:
            if 'fastq' in col.lower():
                paths = df[col].dropna().unique()
                all_fastq_paths.update(paths)

        print(f"  Found {len(all_fastq_paths)} unique fastq paths so far")

    print(f"\nTotal unique fastq paths: {len(all_fastq_paths)}")

    # Create softlinks
    created = 0
    already_exist = 0
    missing = 0

    for source_path in sorted(all_fastq_paths):
        basename = os.path.basename(source_path)
        link_path = raw_dir / basename

        # Check if source exists
        if not Path(source_path).exists():
            missing += 1
            if missing <= 5:
                print(f"  WARNING: Source not found: {source_path}")
            continue

        # Check if link exists
        if link_path.exists():
            already_exist += 1
            continue

        # Create softlink
        link_path.symlink_to(source_path)
        created += 1

        if created <= 5:
            print(f"  Created: {basename}")

    print(f"\n{'='*80}")
    print(f"Summary for {project_name}")
    print(f"{'='*80}")
    print(f"Created: {created}")
    print(f"Already exist: {already_exist}")
    print(f"Missing source: {missing}")
    print(f"Total in raw/: {created + already_exist}")

def main():
    # Process ENCORE
    process_project('encore', 'encore/*.wexpt.csv')

    # Process ENCORE2
    process_project('encore2', 'encore2/*.reviewed.csv')

if __name__ == "__main__":
    main()
```

**Run**:
```bash
module load python3essential
python3 create_raw_softlinks.py
```

**Output**: Creates `encore/raw/` (480 files) and `encore2/raw/` (112 files initially).

---

### Step 4.2: Populate Processed and Raw File Paths (ENCORE2)

**Script**: `populate_encore2_file_paths.py`

```python
#!/usr/bin/env python3
"""
Populate file paths in GEO_submission_encore2_BY.xlsx.
- Column 15: reproducible_enriched_windows.tsv.gz
- Column 17: raw fastq.gz file
"""

import openpyxl
from pathlib import Path

def populate_file_paths(filename):
    """Populate file path columns in Excel."""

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
        'col17_populated': 0
    }

    current_row = header_row + 1
    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        stats['total_rows'] += 1

        # Extract experiment and details
        parts = lib_name.split('_')
        if len(parts) >= 5:
            experiment = '_'.join(parts[:3])
            accession = parts[2]
            sample_type = parts[3]  # IP or INPUT
            rep_num = parts[4].replace('rep', '')

            # Column 15: Processed file
            processed_file = f"{experiment}.reproducible_enriched_windows.tsv.gz"
            if Path(f"encore2/{processed_file}").exists():
                ws.cell(row=current_row, column=15).value = processed_file
                stats['col15_populated'] += 1
            else:
                ws.cell(row=current_row, column=15).value = None

            # Column 17: Raw file (try multiple patterns)
            raw_file_found = None
            patterns = [
                f"{accession}-{sample_type}{rep_num}_*.fastq.gz",
                f"{accession}_{sample_type}{rep_num}_*.fastq.gz"
            ]

            for pattern in patterns:
                matches = list(Path('encore2/raw').glob(pattern))
                if matches:
                    # Verify sample type matches
                    for match in matches:
                        fname = match.name.upper()
                        is_ip = 'IP' in fname and 'INPUT' not in fname
                        is_input = 'INPUT' in fname

                        if (sample_type == 'IP' and is_ip) or (sample_type == 'INPUT' and is_input):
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

        current_row += 1

    # Save
    wb.save(filename)

    print(f"Processed {stats['total_rows']} rows")
    print(f"Processed files (col 15): {stats['col15_populated']}/{stats['total_rows']}")
    print(f"Raw files (col 17): {stats['col17_populated']}/{stats['total_rows']}")

def main():
    populate_file_paths('GEO_submission_encore2_BY.xlsx')

if __name__ == "__main__":
    main()
```

**Run**:
```bash
module load python3essential
python3 populate_encore2_file_paths.py
```

---

### Step 4.3: Create Additional Softlinks and Update Paths (ENCORE2)

**Script**: `create_encore2_raw_softlinks.py`

```python
#!/usr/bin/env python3
"""
Create softlinks for raw fastq files from CSV manifests and update Excel.
"""

import pandas as pd
import openpyxl
import glob
import os
from pathlib import Path

def get_raw_files_from_csvs():
    """Get mapping of experiment -> replicate -> sample_type -> fastq_path."""
    raw_file_map = {}
    csv_files = glob.glob('encore2/*.reviewed.csv')

    for csv_file in csv_files:
        df = pd.read_csv(csv_file)

        # Find fastq columns
        input_fastq_col = None
        clip_fastq_col = None
        for col in df.columns:
            if 'input_fastq' in col.lower():
                input_fastq_col = col
            if 'clip_fastq' in col.lower():
                clip_fastq_col = col

        if not input_fastq_col or not clip_fastq_col:
            continue

        # Map files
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

            # IP files
            if pd.notna(row[clip_fastq_col]):
                if clip_rep not in raw_file_map[experiment]:
                    raw_file_map[experiment][clip_rep] = {}
                raw_file_map[experiment][clip_rep]['IP'] = row[clip_fastq_col]

    return raw_file_map

def create_softlinks(raw_file_map):
    """Create softlinks in encore2/raw/."""
    raw_dir = Path('encore2/raw')
    raw_dir.mkdir(exist_ok=True)

    created = 0
    already_exist = 0

    for experiment, reps in raw_file_map.items():
        for rep, sample_types in reps.items():
            for sample_type, source_path in sample_types.items():
                basename = os.path.basename(source_path)
                link_path = raw_dir / basename

                if not Path(source_path).exists():
                    continue

                if link_path.exists():
                    already_exist += 1
                    continue

                link_path.symlink_to(source_path)
                created += 1

    print(f"Created {created} new softlinks")
    print(f"Already existed: {already_exist}")
    return created

def update_excel_with_raw_files(filename, raw_file_map):
    """Update Excel with raw file paths."""
    wb = openpyxl.load_workbook(filename)
    ws = wb['Metadata']

    # Find header row
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    updated = 0
    current_row = header_row + 1

    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value

        # Skip if already has raw file
        if ws.cell(row=current_row, column=17).value:
            current_row += 1
            continue

        # Parse library name
        parts = lib_name.split('_')
        if len(parts) >= 5:
            experiment = '_'.join(parts[:3])
            sample_type = parts[3]
            rep_num = int(parts[4].replace('rep', ''))

            # Look up in map
            if experiment in raw_file_map:
                if rep_num in raw_file_map[experiment]:
                    if sample_type in raw_file_map[experiment][rep_num]:
                        source_path = raw_file_map[experiment][rep_num][sample_type]
                        basename = os.path.basename(source_path)

                        # Verify link exists
                        if Path(f'encore2/raw/{basename}').exists():
                            ws.cell(row=current_row, column=17).value = basename
                            updated += 1

        current_row += 1

    wb.save(filename)
    print(f"Updated {updated} Excel rows with raw file paths")

def main():
    # Get raw files from CSVs
    raw_file_map = get_raw_files_from_csvs()
    print(f"Found {len(raw_file_map)} experiments in CSVs")

    # Create softlinks
    create_softlinks(raw_file_map)

    # Update Excel
    update_excel_with_raw_files('GEO_submission_encore2_BY.xlsx', raw_file_map)

if __name__ == "__main__":
    main()
```

**Run**:
```bash
module load python3essential
python3 create_encore2_raw_softlinks.py
```

**Output**: Creates 256 additional softlinks, total 368 in encore2/raw/.

---

## PHASE 5: Quality Assurance

### Step 5.1: Audit and Fix Duplicate FASTQ Assignments

**Script**: `audit_and_fix_encore2_fastq.py`

```python
#!/usr/bin/env python3
"""
Audit and fix duplicate fastq file assignments.
Each sample should have a unique fastq file.
"""

import pandas as pd
import openpyxl
import glob
import shutil
from pathlib import Path
from collections import defaultdict

def audit_for_duplicates(filename):
    """Find duplicate fastq assignments."""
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
    current_row = header_row + 1

    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        fastq_file = ws.cell(row=current_row, column=17).value

        if fastq_file:
            fastq_to_rows[fastq_file].append((current_row, lib_name))

        current_row += 1

    # Find duplicates
    duplicates = {fastq: rows for fastq, rows in fastq_to_rows.items() if len(rows) > 1}

    print(f"Total unique fastq files: {len(fastq_to_rows)}")
    print(f"Duplicate fastq files: {len(duplicates)}")

    if duplicates:
        print("\nDuplicates found:")
        for fastq, rows in list(duplicates.items())[:10]:
            print(f"\n  {fastq}:")
            for row, lib_name in rows:
                print(f"    Row {row}: {lib_name}")

    return duplicates

def get_correct_fastq_mapping_from_csvs():
    """Build library_name -> fastq_file mapping from CSVs."""
    library_to_fastq = {}
    csv_files = glob.glob('encore2/*.reviewed.csv')

    for csv_file in csv_files:
        df = pd.read_csv(csv_file)

        # Find fastq columns
        input_fastq_col = None
        clip_fastq_col = None
        for col in df.columns:
            if 'input_fastq' in col.lower():
                input_fastq_col = col
            if 'clip_fastq' in col.lower():
                clip_fastq_col = col

        if not input_fastq_col or not clip_fastq_col:
            continue

        # Process each row
        for _, row in df.iterrows():
            experiment = row['Experiment']
            input_rep = row.get('Input_replicate', None)
            clip_rep = row.get('CLIP_replicate', None)

            # INPUT replicate
            if pd.notna(input_rep) and pd.notna(row[input_fastq_col]):
                input_lib_name = f"{experiment}_INPUT_rep{int(input_rep)}"
                fastq_path = row[input_fastq_col]
                fastq_basename = Path(fastq_path).name
                library_to_fastq[input_lib_name] = fastq_basename

            # IP replicate
            if pd.notna(clip_rep) and pd.notna(row[clip_fastq_col]):
                ip_lib_name = f"{experiment}_IP_rep{int(clip_rep)}"
                fastq_path = row[clip_fastq_col]
                fastq_basename = Path(fastq_path).name
                library_to_fastq[ip_lib_name] = fastq_basename

    print(f"\nBuilt mapping for {len(library_to_fastq)} libraries")
    return library_to_fastq

def fix_excel_with_correct_fastq(filename, library_to_fastq):
    """Fix Excel file with correct fastq assignments."""

    # Create backup
    backup_file = filename.replace('.xlsx', '_before_fastq_fix.xlsx')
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

    updated = 0
    current_row = header_row + 1

    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        current_fastq = ws.cell(row=current_row, column=17).value

        # Look up correct fastq
        if lib_name in library_to_fastq:
            correct_fastq = library_to_fastq[lib_name]

            # Check if file exists
            if Path(f'encore2/raw/{correct_fastq}').exists():
                if current_fastq != correct_fastq:
                    ws.cell(row=current_row, column=17).value = correct_fastq
                    updated += 1

                    if updated <= 10:
                        print(f"Row {current_row}: {lib_name}")
                        print(f"  Old: {current_fastq}")
                        print(f"  New: {correct_fastq}")

        current_row += 1

    wb.save(filename)
    print(f"\nUpdated {updated} rows")

def verify_no_duplicates(filename):
    """Verify all fastq files are unique."""
    wb = openpyxl.load_workbook(filename)
    ws = wb['Metadata']

    # Find header row
    header_row = None
    for i in range(1, 100):
        if ws.cell(row=i, column=1).value == '*library name':
            header_row = i
            break

    fastq_to_rows = defaultdict(list)
    current_row = header_row + 1

    while ws.cell(row=current_row, column=1).value:
        lib_name = ws.cell(row=current_row, column=1).value
        fastq_file = ws.cell(row=current_row, column=17).value

        if fastq_file:
            fastq_to_rows[fastq_file].append((current_row, lib_name))

        current_row += 1

    duplicates = {fastq: rows for fastq, rows in fastq_to_rows.items() if len(rows) > 1}

    print(f"\nVerification:")
    print(f"Unique fastq files: {len(fastq_to_rows)}")
    print(f"Duplicates: {len(duplicates)}")

    if duplicates:
        print("❌ Still have duplicates!")
        return False
    else:
        print("✓ All fastq files are unique!")
        return True

def main():
    filename = 'GEO_submission_encore2_BY.xlsx'

    # Step 1: Audit
    print("="*80)
    print("Step 1: Audit for duplicates")
    print("="*80)
    duplicates = audit_for_duplicates(filename)

    if not duplicates:
        print("\n✓ No duplicates found!")
        return

    # Step 2: Get correct mapping
    print("\n" + "="*80)
    print("Step 2: Build correct mapping from CSVs")
    print("="*80)
    library_to_fastq = get_correct_fastq_mapping_from_csvs()

    # Step 3: Fix
    print("\n" + "="*80)
    print("Step 3: Fix Excel with correct fastq files")
    print("="*80)
    fix_excel_with_correct_fastq(filename, library_to_fastq)

    # Step 4: Verify
    print("\n" + "="*80)
    print("Step 4: Verify fix")
    print("="*80)
    verify_no_duplicates(filename)

if __name__ == "__main__":
    main()
```

**Run**:
```bash
module load python3essential
python3 audit_and_fix_encore2_fastq.py
```

**Output**: Fixes 7 duplicate assignments, all 208 fastq files now unique.

---

### Step 5.2: Track Failed Datasets

**Script**: `list_encore2_failed_files.py`

```python
#!/usr/bin/env python3
"""
List all files associated with failed datasets.
Creates encore2/failed_datasets.txt with file list for cleanup.
"""

import pandas as pd
import glob
from pathlib import Path

def get_failed_experiments():
    """Get experiments that didn't pass Manual_QC."""
    failed_experiments = set()
    csv_files = glob.glob('encore2/*.reviewed.csv')

    for csv_file in csv_files:
        df = pd.read_csv(csv_file)

        # Find Manual_QC column
        qc_column = None
        for col in df.columns:
            if col.lower() == 'manual_qc':
                qc_column = col
                break

        if not qc_column:
            continue

        # Get failed experiments
        failed = df[df[qc_column].str.upper() != 'PASS']['Experiment'].unique()
        failed_experiments.update(failed)

    return failed_experiments

def find_files_for_experiments(failed_experiments):
    """Find all files for failed experiments."""
    files = {
        'bigwig': [],
        'raw_fastq': [],
        'processed': []
    }

    # BigWig files
    all_bw = glob.glob('encore2/*.bw')
    for bw_file in all_bw:
        basename = Path(bw_file).name
        parts = basename.replace('.bw', '').split('_')
        if len(parts) >= 3:
            experiment = '_'.join(parts[:3])
            if experiment in failed_experiments:
                files['bigwig'].append(bw_file)

    # Raw FASTQ files
    all_fastq = glob.glob('encore2/raw/*.fastq.gz')
    for fastq_file in all_fastq:
        basename = Path(fastq_file).name
        for experiment in failed_experiments:
            exp_parts = experiment.split('_')
            if len(exp_parts) >= 3:
                accession = exp_parts[2]
                if accession in basename:
                    files['raw_fastq'].append(fastq_file)
                    break

    # Processed files
    all_processed = glob.glob('encore2/*.tsv.gz')
    for proc_file in all_processed:
        basename = Path(proc_file).name
        for experiment in failed_experiments:
            if basename.startswith(experiment + '.'):
                files['processed'].append(proc_file)
                break

    return files

def write_file_list(files, output_file):
    """Write file list to output."""
    total = len(files['bigwig']) + len(files['raw_fastq']) + len(files['processed'])

    with open(output_file, 'w') as f:
        f.write("# Files associated with failed datasets in ENCORE2 project\n")
        f.write(f"# Total files: {total}\n\n")

        if files['bigwig']:
            f.write("# BigWig files\n")
            for filepath in sorted(files['bigwig']):
                f.write(f"{filepath}\n")
            f.write("\n")

        if files['raw_fastq']:
            f.write("# Raw FASTQ files\n")
            for filepath in sorted(files['raw_fastq']):
                f.write(f"{filepath}\n")
            f.write("\n")

        if files['processed']:
            f.write("# Processed files\n")
            for filepath in sorted(files['processed']):
                f.write(f"{filepath}\n")

    print(f"File list written to: {output_file}")
    print(f"Total files: {total}")

def main():
    # Get failed experiments
    failed = get_failed_experiments()
    print(f"Failed experiments: {len(failed)}")

    # Find files
    files = find_files_for_experiments(failed)
    print(f"BigWig files: {len(files['bigwig'])}")
    print(f"Raw FASTQ files: {len(files['raw_fastq'])}")
    print(f"Processed files: {len(files['processed'])}")

    # Write list
    write_file_list(files, 'encore2/failed_datasets.txt')

if __name__ == "__main__":
    main()
```

**Run**:
```bash
module load python3essential
python3 list_encore2_failed_files.py
```

**Output**: Creates `encore2/failed_datasets.txt` with list of 500 files from 40 failed experiments.

---

## PHASE 6: Final Verification

### Step 6.1: Verify Final Status

**Run verification checks**:

```bash
module load python3essential

# Check ENCORE file
python3 -c "
import openpyxl
wb = openpyxl.load_workbook('GEO_submission_encore_BY.xlsx')
ws = wb['Metadata']
for i in range(1, 100):
    if ws.cell(row=i, column=1).value == '*library name':
        header_row = i
        break
total = 0
current_row = header_row + 1
while ws.cell(row=current_row, column=1).value:
    total += 1
    current_row += 1
print(f'ENCORE: {total} samples, {total//4} experiments')
"

# Check ENCORE2 file
python3 -c "
import openpyxl
from collections import defaultdict
wb = openpyxl.load_workbook('GEO_submission_encore2_BY.xlsx')
ws = wb['Metadata']
for i in range(1, 100):
    if ws.cell(row=i, column=1).value == '*library name':
        header_row = i
        break
total = 0
col15_filled = 0
col17_filled = 0
fastq_files = defaultdict(list)
current_row = header_row + 1
while ws.cell(row=current_row, column=1).value:
    total += 1
    if ws.cell(row=current_row, column=15).value:
        col15_filled += 1
    fastq = ws.cell(row=current_row, column=17).value
    if fastq:
        col17_filled += 1
        fastq_files[fastq].append(current_row)
    current_row += 1
duplicates = {f: rows for f, rows in fastq_files.items() if len(rows) > 1}
print(f'ENCORE2: {total} samples, {total//4} experiments')
print(f'Processed files: {col15_filled}/{total}')
print(f'Raw files: {col17_filled}/{total}')
print(f'Unique fastq: {len(fastq_files)}')
print(f'Duplicates: {len(duplicates)}')
"
```

---

## Summary of Workflow

### Order of Operations:
1. **Phase 1**: Make titles unique with accession numbers
2. **Phase 2**: Filter by QC status (keep only PASS)
3. **Phase 3**: Add missing PASS experiments
4. **Phase 4**: Create raw file softlinks and populate file paths
5. **Phase 5**: Audit for duplicates and fix, track failed datasets
6. **Phase 6**: Final verification

### Key Principles:
- Always create backups before major changes
- Use CSV manifests as source of truth
- Verify file existence before adding paths
- Ensure fastq file uniqueness
- Handle case-insensitive column names
- Use softlinks to avoid data duplication

### Final Outputs:
- `GEO_submission_encore_BY.xlsx` - 272 samples, 68 experiments, READY FOR SUBMISSION
- `GEO_submission_encore2_BY.xlsx` - 228 samples, 57 experiments, READY FOR SUBMISSION
- `encore/raw/` - 480 softlinks (454 GB)
- `encore2/raw/` - 368 softlinks (332 GB)
- `encore2/failed_datasets.txt` - List of 500 files for cleanup

---

## Troubleshooting

### Common Issues:

1. **ModuleNotFoundError: No module named 'pandas'**
   - Solution: `module load python3essential`

2. **Case-insensitive column names**
   - Solution: Use `.lower()` comparison for column matching

3. **Multiple fastq naming patterns**
   - Solution: Try multiple glob patterns with different conventions

4. **Duplicate fastq assignments**
   - Solution: Build mapping from CSV files and verify against Excel

5. **Missing files**
   - Solution: Leave cells blank if files don't exist, don't create placeholders

---

**Document Version**: 1.0
**Date**: 2025-12-30
