#!/usr/bin/env python3
"""
Generate GEO submission Excel sheets from eCLIP data following GEO template format exactly
"""

import pandas as pd
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
import glob
import os
from pathlib import Path

# Instrument model mapping to GEO controlled vocabulary
INSTRUMENT_MAPPING = {
    'HiSeq4000': 'Illumina HiSeq 4000',
    'HiSeq 4000': 'Illumina HiSeq 4000',
    'NovaSeq X Plus': 'Illumina NovaSeq X Plus',
    'NovaSeqXPlus': 'Illumina NovaSeq X Plus',
    'NovaSeq 6000': 'Illumina NovaSeq 6000',
    'NovaSeq6000': 'Illumina NovaSeq 6000',
    'HiSeq2500': 'Illumina HiSeq 2500',
    'HiSeq 2500': 'Illumina HiSeq 2500',
    'NextSeq500': 'Illumina NextSeq 500',
    'NextSeq 500': 'Illumina NextSeq 500',
}

def extract_author_info(encode_paper_file):
    """Extract author list and affiliation from ENCODE_paper.txt"""
    with open(encode_paper_file, 'r') as f:
        lines = f.readlines()

    # Author information from the paper (lines 3 and 5-11)
    authors_line = lines[2].strip() if len(lines) > 2 else ''

    # Extract individual authors
    authors_list = [
        'Hsuan-lin Her',
        'Brian A Yee',
        'Shuhao Xu',
        'Evan A Boyle',
        'Katherine L Rothamel',
        'Zia Z. Zhao',
        'Steven M Blue',
        'Jasmine R Mueller',
        'Samuel S Park',
        'Grady G Nguyen',
        'Jack T Naritomi',
        'Adam Klie',
        'Xintao Wei',
        'Sara Olson',
        'Lijun Zhan',
        'Stefan Aigner',
        'Brenton R. Graveley',
        'Gene W Yeo'
    ]

    return authors_list

def load_csv_manifests(csv_files):
    """Read csv_files and return their concatenated manifest DataFrame.

    csv_files is a list of CSV paths in desired row order. Return an empty
    DataFrame when no paths are supplied, otherwise reset the combined row
    index. CSV and filesystem errors propagate.
    """
    dfs = []
    for csv_file in csv_files:
        df = pd.read_csv(csv_file)
        dfs.append(df)

    if dfs:
        return pd.concat(dfs, ignore_index=True)
    else:
        return pd.DataFrame()

def get_enriched_windows_files(directory):
    """Return enriched-window paths immediately inside directory.

    directory is searched for *enriched_windows.tsv.gz.
    Return matching paths in sorted order, empty when none match.
    """
    pattern = os.path.join(directory, "*enriched_windows.tsv.gz")
    files = glob.glob(pattern)
    return sorted(files)

def parse_sample_name(filename):
    """Return (RBP, cell_type, accession) parsed from filename.

    filename follows RBP_CELLTYPE_ACCESSION.reproducible_enriched_windows.tsv.gz
    and may include a directory prefix. Fewer than three components yield
    (None, None, None).
    """
    basename = os.path.basename(filename)
    # Format: RBP_CELLTYPE_ACCESSION.reproducible_enriched_windows.tsv.gz
    parts = basename.replace('.reproducible_enriched_windows.tsv.gz', '').split('_')
    if len(parts) >= 3:
        rbp = parts[0]
        cell_type = parts[1]
        accession = parts[2]
        return rbp, cell_type, accession
    return None, None, None

def map_instrument_model(instrument_str):
    """Map instrument name to GEO controlled vocabulary"""
    if not instrument_str or pd.isna(instrument_str):
        return 'Illumina HiSeq 4000'  # Default

    instrument_str = str(instrument_str).strip()

    # Check exact matches first
    if instrument_str in INSTRUMENT_MAPPING:
        return INSTRUMENT_MAPPING[instrument_str]

    # Check partial matches
    for key, value in INSTRUMENT_MAPPING.items():
        if key.lower() in instrument_str.lower():
            return value

    # Default fallback
    return 'Illumina HiSeq 4000'

def create_geo_submission_sheet(template_file, output_file, manifest_df, enriched_files, authors_list, dataset_name):
    """Create GEO submission Excel sheet following exact template format"""

    # Load the template to preserve its structure
    wb = load_workbook(template_file)
    ws = wb['Metadata']

    # Fill in STUDY section (column B, starting from row 12)
    ws['B12'] = f"Comprehensive RNA-binding protein analyses using enhanced CLIP ({dataset_name})"

    ws['B13'] = (
        "RNA-binding proteins (RBPs) orchestrate post-transcriptional processes, including splicing, "
        "cleavage and polyadenylation, and translation. This dataset integrates enhanced CLIP (eCLIP) "
        "data for comprehensive characterization of RNA elements within human cells."
    )

    ws['B14'] = (
        "Enhanced CLIP (eCLIP) experiments were performed for RNA-binding proteins in human K562 and "
        "HepG2 cells. Each experiment includes two biological replicates with corresponding "
        "size-matched input controls. eCLIP identifies protein-RNA interaction sites at high resolution "
        "by UV crosslinking, immunoprecipitation, and high-throughput sequencing."
    )

    # Add contributors (rows 15-21)
    for idx, author in enumerate(authors_list[:7]):  # First 7 authors fit in template
        ws[f'B{15 + idx}'] = author

    # SAMPLES section starts at row 39 (after header at row 38)
    # Column headers are already in the template at row 38

    current_row = 39  # First data row in SAMPLES section

    if not manifest_df.empty:
        # Group by experiment to avoid duplicates
        processed_experiments = set()

        for _, row in manifest_df.iterrows():
            experiment = row['Experiment']

            # Skip if we've already processed this experiment
            if experiment in processed_experiments:
                continue
            processed_experiments.add(experiment)

            rbp = row['RBP']
            cells = row['Cells']
            accession = row['Accession']

            # Get both replicates for this experiment
            exp_rows = manifest_df[manifest_df['Experiment'] == experiment]
            rep1_row = exp_rows[exp_rows['Input_replicate'] == 1].iloc[0] if len(exp_rows[exp_rows['Input_replicate'] == 1]) > 0 else row
            rep2_row = exp_rows[exp_rows['Input_replicate'] == 2].iloc[0] if len(exp_rows[exp_rows['Input_replicate'] == 2]) > 0 else None

            # Get instrument model
            instrument = map_instrument_model(rep1_row.get('INPUT_1_machine', 'HiSeq4000'))

            # Find corresponding processed data file
            processed_file = f"{rbp}_{cells}_{accession}.reproducible_enriched_windows.tsv.gz"

            # Add IP replicate 1
            ws.cell(row=current_row, column=1).value = f"{experiment}_IP_rep1"  # library name
            ws.cell(row=current_row, column=2).value = f"{rbp} eCLIP in {cells} cells, IP replicate 1"  # title
            ws.cell(row=current_row, column=3).value = "iCLIP"  # library strategy
            ws.cell(row=current_row, column=4).value = "Homo sapiens"  # organism
            ws.cell(row=current_row, column=5).value = ""  # tissue
            ws.cell(row=current_row, column=6).value = cells  # cell line
            ws.cell(row=current_row, column=7).value = ""  # cell type
            ws.cell(row=current_row, column=8).value = ""  # genotype
            ws.cell(row=current_row, column=9).value = ""  # treatment
            ws.cell(row=current_row, column=10).value = ""  # batch
            ws.cell(row=current_row, column=11).value = "total RNA"  # molecule
            ws.cell(row=current_row, column=12).value = "single"  # single or paired-end
            ws.cell(row=current_row, column=13).value = instrument  # instrument model
            ws.cell(row=current_row, column=14).value = f"eCLIP immunoprecipitation sample for {rbp}, biological replicate 1"  # description
            ws.cell(row=current_row, column=15).value = processed_file  # processed data file
            ws.cell(row=current_row, column=17).value = os.path.basename(rep1_row.get('CLIP_fastq', ''))  # raw file
            current_row += 1

            # Add INPUT replicate 1
            ws.cell(row=current_row, column=1).value = f"{experiment}_INPUT_rep1"  # library name
            ws.cell(row=current_row, column=2).value = f"{rbp} eCLIP in {cells} cells, INPUT replicate 1"  # title
            ws.cell(row=current_row, column=3).value = "iCLIP"  # library strategy
            ws.cell(row=current_row, column=4).value = "Homo sapiens"  # organism
            ws.cell(row=current_row, column=5).value = ""  # tissue
            ws.cell(row=current_row, column=6).value = cells  # cell line
            ws.cell(row=current_row, column=7).value = ""  # cell type
            ws.cell(row=current_row, column=8).value = ""  # genotype
            ws.cell(row=current_row, column=9).value = ""  # treatment
            ws.cell(row=current_row, column=10).value = ""  # batch
            ws.cell(row=current_row, column=11).value = "total RNA"  # molecule
            ws.cell(row=current_row, column=12).value = "single"  # single or paired-end
            ws.cell(row=current_row, column=13).value = instrument  # instrument model
            ws.cell(row=current_row, column=14).value = f"eCLIP size-matched input control for {rbp}, biological replicate 1"  # description
            ws.cell(row=current_row, column=15).value = processed_file  # processed data file
            ws.cell(row=current_row, column=17).value = os.path.basename(rep1_row.get('Input_fastq', ''))  # raw file
            current_row += 1

            # Add replicate 2 if it exists
            if rep2_row is not None:
                instrument2 = map_instrument_model(rep2_row.get('INPUT_2_machine', instrument))

                # Add IP replicate 2
                ws.cell(row=current_row, column=1).value = f"{experiment}_IP_rep2"  # library name
                ws.cell(row=current_row, column=2).value = f"{rbp} eCLIP in {cells} cells, IP replicate 2"  # title
                ws.cell(row=current_row, column=3).value = "iCLIP"  # library strategy
                ws.cell(row=current_row, column=4).value = "Homo sapiens"  # organism
                ws.cell(row=current_row, column=5).value = ""  # tissue
                ws.cell(row=current_row, column=6).value = cells  # cell line
                ws.cell(row=current_row, column=7).value = ""  # cell type
                ws.cell(row=current_row, column=8).value = ""  # genotype
                ws.cell(row=current_row, column=9).value = ""  # treatment
                ws.cell(row=current_row, column=10).value = ""  # batch
                ws.cell(row=current_row, column=11).value = "total RNA"  # molecule
                ws.cell(row=current_row, column=12).value = "single"  # single or paired-end
                ws.cell(row=current_row, column=13).value = instrument2  # instrument model
                ws.cell(row=current_row, column=14).value = f"eCLIP immunoprecipitation sample for {rbp}, biological replicate 2"  # description
                ws.cell(row=current_row, column=15).value = processed_file  # processed data file
                ws.cell(row=current_row, column=17).value = os.path.basename(rep2_row.get('CLIP_fastq', ''))  # raw file
                current_row += 1

                # Add INPUT replicate 2
                ws.cell(row=current_row, column=1).value = f"{experiment}_INPUT_rep2"  # library name
                ws.cell(row=current_row, column=2).value = f"{rbp} eCLIP in {cells} cells, INPUT replicate 2"  # title
                ws.cell(row=current_row, column=3).value = "iCLIP"  # library strategy
                ws.cell(row=current_row, column=4).value = "Homo sapiens"  # organism
                ws.cell(row=current_row, column=5).value = ""  # tissue
                ws.cell(row=current_row, column=6).value = cells  # cell line
                ws.cell(row=current_row, column=7).value = ""  # cell type
                ws.cell(row=current_row, column=8).value = ""  # genotype
                ws.cell(row=current_row, column=9).value = ""  # treatment
                ws.cell(row=current_row, column=10).value = ""  # batch
                ws.cell(row=current_row, column=11).value = "total RNA"  # molecule
                ws.cell(row=current_row, column=12).value = "single"  # single or paired-end
                ws.cell(row=current_row, column=13).value = instrument2  # instrument model
                ws.cell(row=current_row, column=14).value = f"eCLIP size-matched input control for {rbp}, biological replicate 2"  # description
                ws.cell(row=current_row, column=15).value = processed_file  # processed data file
                ws.cell(row=current_row, column=17).value = os.path.basename(rep2_row.get('Input_fastq', ''))  # raw file
                current_row += 1

    # Add PROTOCOLS section after samples
    # The template structure has PROTOCOLS after samples
    protocol_start_row = current_row + 2

    ws.cell(row=protocol_start_row, column=1).value = "PROTOCOLS"
    ws.cell(row=protocol_start_row, column=1).font = Font(bold=True)

    ws.cell(row=protocol_start_row + 1, column=1).value = "# Information provided in this section will appear in each GEO Sample record (GSMxxxxxxx)."
    ws.cell(row=protocol_start_row + 2, column=1).value = "# PROTOCOLS information must be listed in column B.  Add more rows, if needed.  Do not place text in column C or beyond."

    ws.cell(row=protocol_start_row + 3, column=1).value = "*extract protocol"
    ws.cell(row=protocol_start_row + 3, column=2).value = (
        "Cells were UV crosslinked at 400 mJ/cm2, lysed, and treated with RNase I. "
        "Target RBP was immunoprecipitated with specific antibody. RNA was dephosphorylated, "
        "ligated to 3' RNA adaptor, and run on SDS-PAGE. Protein-RNA complexes were transferred "
        "to nitrocellulose membrane, excised, and treated with proteinase K."
    )

    ws.cell(row=protocol_start_row + 4, column=1).value = "*library construction protocol"
    ws.cell(row=protocol_start_row + 4, column=2).value = (
        "RNA was reverse transcribed with AffinityScript (Agilent) and size-selected on TBE-Urea gel. "
        "5' Illumina adaptor was ligated, and cDNA was PCR amplified. Libraries were sequenced "
        "on Illumina platforms. Detailed protocol in Van Nostrand et al., 2016, Nature Methods."
    )

    ws.cell(row=protocol_start_row + 5, column=1).value = "*data processing step"
    ws.cell(row=protocol_start_row + 5, column=2).value = "eCLIP data processing pipeline (Skipper v1.99.0)"

    ws.cell(row=protocol_start_row + 6, column=1).value = "data processing step"
    ws.cell(row=protocol_start_row + 6, column=2).value = (
        "Reads were trimmed, mapped to hg38 using STAR, deduplicated, and binding sites identified "
        "using beta-binomial model accounting for GC bias."
    )

    ws.cell(row=protocol_start_row + 7, column=1).value = "data processing step"
    ws.cell(row=protocol_start_row + 7, column=2).value = (
        "Reproducible enriched windows were identified at FDR < 0.2 across biological replicates."
    )

    ws.cell(row=protocol_start_row + 8, column=1).value = "genome build"
    ws.cell(row=protocol_start_row + 8, column=2).value = "hg38"

    # Add PROCESSED DATA FILES FORMAT section
    processed_format_row = protocol_start_row + 10

    ws.cell(row=processed_format_row, column=1).value = "*processed data files format and content"
    ws.cell(row=processed_format_row, column=2).value = (
        "Tab-delimited BED-like files containing reproducible enriched windows identified by eCLIP. "
        "Columns include: chromosome, start, end, feature type, enrichment odds ratio, p-value, FDR."
    )

    # Save the workbook
    wb.save(output_file)
    print(f"Created GEO submission sheet: {output_file}")
    print(f"  - {len(set(manifest_df['Experiment']))} unique experiments")
    print(f"  - {current_row - 39} sample rows")
    print(f"  - {len(enriched_files)} processed data files")

def main():
    # File paths
    template_file = "seq_template.xlsx"
    encode_paper_file = "ENCODE_paper.txt"

    # Extract author information
    print("Extracting author information...")
    authors_list = extract_author_info(encode_paper_file)

    # Process ENCORE dataset
    print("\nProcessing ENCORE dataset...")
    encore_csv_files = glob.glob("encore/*.csv")
    encore_manifest = load_csv_manifests(encore_csv_files)
    encore_enriched = get_enriched_windows_files("encore")

    create_geo_submission_sheet(
        template_file=template_file,
        output_file="GEO_submission_encore.xlsx",
        manifest_df=encore_manifest,
        enriched_files=encore_enriched,
        authors_list=authors_list,
        dataset_name="ENCORE"
    )

    # Process ENCORE2 dataset
    print("\nProcessing ENCORE2 dataset...")
    encore2_csv_files = glob.glob("encore2/*.csv")
    encore2_manifest = load_csv_manifests(encore2_csv_files)
    encore2_enriched = get_enriched_windows_files("encore2")

    create_geo_submission_sheet(
        template_file=template_file,
        output_file="GEO_submission_encore2.xlsx",
        manifest_df=encore2_manifest,
        enriched_files=encore2_enriched,
        authors_list=authors_list,
        dataset_name="ENCORE2"
    )

    print("\nDone! Created two GEO submission sheets:")
    print("  1. GEO_submission_encore.xlsx")
    print("  2. GEO_submission_encore2.xlsx")

if __name__ == "__main__":
    main()
