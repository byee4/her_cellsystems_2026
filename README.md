# Comprehensive RNA-binding protein analyses and deep learning uncover genetic constraints and disease associations in protein-RNA interfaces

Her H-L, Yee BA, Xu S, Boyle EA, Rothamel KL, Zhao ZZ, Blue SM, Mueller JR, Park SS, Nguyen GG, Naritomi JT, Klie A,
Wei X, Olson S, Zhan L, Aigner S, Graveley BR, Yeo GW. *Cell Systems* 17(6):101588 (2026).
DOI: [10.1016/j.cels.2026.101588](https://doi.org/10.1016/j.cels.2026.101588) (PMID 42025161).

This repository holds B. Yee's code for the paper: the Skipper v1.99.0 eCLIP processing configs and manifests behind
the deposited GEO files and the eCLIP outputs read by Her's annotation, QC, motif and overlap notebooks, the QC-metric jobs run for the submission, the
antibody RRID lookup for the Key Resources Table, and the scripts that built the GEO metadata sheets. The analyses,
figures and deep-learning models are H.-L. Her's (see "Co-author analyses").

## Data accessions

| Accession | Content | Samples |
|---|---|---|
| GEO GSE315407 | SuperSeries, "Comprehensive RNA-binding protein analyses using enhanced CLIP (ENCORE)" | 500 |
| GEO GSE315347 | ENCORE dataset 1 (accessions 4xxx), 68 eCLIP experiments, K562 and HepG2 | 272 (SRR36647790-SRR36648061) |
| GEO GSE315406 | ENCORE dataset 2 (accessions 5xxx), 57 eCLIP experiments, K562 and HepG2 | 228 (SRR36651532-SRR36651759) |
| ENCODE portal | ENCODE3 eCLIP (reprocessed here with Skipper; not redeposited) | - |

Each experiment has IP and size-matched input, two replicates each. Processed files: per-library scaled bigWigs
(`*.scaled.{plus,minus}.bw`) and per-experiment `*.reproducible_enriched_windows.tsv.gz` (series level).

## Contents

| File | Description | Feeds |
|---|---|---|
| `01_skipper_processing/encore/Skipper_{HepG2,K562}-1.99.0.yaml` | Skipper 1.99.0 configs, ENCORE (from byee4/encore, branch `skipper-1.99.0`) | GSE315347 bigWigs and enriched-window TSVs; eCLIP outputs read by Her's annotation/QC/motif/overlap notebooks (Fig. 1 and QC, probable) |
| `01_skipper_processing/encore/Skipper_manifest_{HepG2,K562}_20230727.csv.wexpt.csv` | Sample manifests for those configs (byee4/encore, branch `skipper-legacy`, `old_runs/`) | as above |
| `01_skipper_processing/encore2/Skipper_{HepG2,K562}-1.99.0.yaml` | Skipper 1.99.0 configs, ENCORE2 (byee4/encode5, branch `skipper-1.99.0`) | GSE315406 bigWigs and TSVs |
| `01_skipper_processing/encore2/Skipper_manifest_*.csv` | The seven manifests the ENCORE2 1.99.0 output was built from (byee4/encode5, branches `skipper-legacy` and `skipper-1.99.0`) | as above |
| `01_skipper_processing/encode3/Skipper_{HepG2,K562}-1.99.0.yaml`, `encode3_manifest_{H,K}_fastq.csv` | Skipper 1.99.0 reprocessing of ENCODE3 eCLIP (paired-end; byee4/encode, branch `skipper-1.99.0`) | ENCODE3 eCLIP outputs read by Her's annotation/QC/motif/overlap notebooks (Fig. 1 and QC, probable) |
| `01_skipper_processing/encode3/rerun_failed/` | Skipper 1.99.0 run of the ENCODE3 experiments that failed ENCODE QC | `encode3/.../1.99.0/failed` outputs read by the QC analysis (probable) |
| `02_qc_metrics/generate_gc_bias.ipynb` | Writes jobs for per-experiment GC-bias metrics from Skipper count tables | GC-bias metrics read by Her's eCLIP QC notebook (probable) |
| `02_qc_metrics/generate_odds_data.ipynb` | Writes jobs for replicate reproducibility odds ratios (`check_window_concordance.R`) | reproducibility odds ratios read by Her's eCLIP QC notebook (probable) |
| `02_qc_metrics/nreads_cmds_encode.ipynb`, `nreads_cmds_encore.ipynb` | Reads in fine-mapped windows per library (ENCODE3, ENCORE, ENCORE2) | reads-in-peaks metric read by Her's eCLIP QC notebook (probable) |
| `02_qc_metrics/generate_uniq_fragment_file.ipynb` | Rebuilds `QC/unique_fragments.csv` for the ENCODE3 failed run | Skipper QC table for ENCODE3 failed run (probable) |
| `03_key_resources/key_resources_antibody_rrids.ipynb` | Adds RRIDs to the antibody list (original name `Untitled.ipynb`) | Key Resources Table antibodies (probable) |
| `04_geo_submission/*.py`, `WORKFLOW.md` | Build and correct the GEO metadata sheets (titles, Manual_QC filter, raw/processed file columns, FASTQ links); `WORKFLOW.md` records the order they were run | GEO metadata for GSE315347 (272 samples) and GSE315406 (228 samples): sample rows confirmed; the MD5 tab and the final 2025-12-31 edit were not scripted (see Notes) |

How each link was checked:

- GEO processed files are the Skipper 1.99.0 v1 outputs: md5 of GEO downloads equals the md5 B. Yee computed from
  the 1.99.0 v1 output links before upload (`AGO2_K562_4116_IP_2.scaled.minus.bw`,
  `AGO2_K562_4116.reproducible_enriched_windows.tsv.gz`, `RPS6_K562_4012.reproducible_enriched_windows.tsv.gz` in
  GSE315347; `USP39_K562_5116_IP_1.scaled.minus.bw` in GSE315406). GEO file dates (2024-02 to 2025-02) match the
  config and manifest dates. The 1.99.0 outputs and logs are gone from TSCC, so the config-to-output step is
  probable, not md5-checked.
- The GEO metadata sheets list 272 and 228 samples (68 and 57 experiments), equal to the GEO sample counts.

## Tools and versions

- Skipper 1.99.0 (`TOOL_DIR` in the configs; GEO protocol: "eCLIP data processing pipeline (Skipper v1.99.0)"),
  annotations from Skipper commit bb63a25 (GENCODE v40 `*_totalrna.gt1` partitions, i.e. transcripts > 1 TPM),
  STAR index `star_2_7_gencode40_sjdb`, GRCh38 no-alt. Versions come from the configs: the BAMs and logs of the 1.99.0
  runs were deleted, so they could not be read from `@PG` lines or `Log.out`.
- `OVERDISPERSION_MODE`: `input` for ENCORE/ENCORE2 (single-end, ENCODE4 protocol), `clip` for ENCODE3 (paired-end).
  Methods: "By comparing two replicates of IP or SMInput (only available for ENCORE), we estimate the
  overdispersion parameter ρ" (STAR Methods, eCLIP data processing).
- QC jobs: `qtools` Submitter (SLURM), Python 3; the R reproducibility script ran in the Skipper R container.

## Co-author analyses (not included)

| Analysis | Co-author | Code |
|---|---|---|
| RBP annotation, eCLIP counts (Fig. 1 count/GO/RBD panels) | H.-L. Her | `hsuan-lin_her/projects/ENCODE/0_RBP_annotation/0_rbp_id_coverter.ipynb` |
| eCLIP QC (reads GC-bias, odds-ratio and reads-in-peaks outputs of `02_qc_metrics/`) | H.-L. Her | `hsuan-lin_her/projects/ENCODE/1_eCLIP_QC/` |
| Clustering, motifs, binding-site overlap (Fig. 1) | H.-L. Her | `hsuan-lin_her/projects/ENCODE/2_eCLIP_*` |
| gnomAD constraint on RBPs (Fig. 2) | H.-L. Her | `hsuan-lin_her/projects/ENCODE/2_RBP_mutation/` |
| RBPNet training, evaluation, benchmarks (Figs. 3-4) | H.-L. Her | `hsuan-lin_her/projects/ENCODE/4_CLIP_ML_RBPNet/`, `hsuan-lin_her/projects/RBPNet/` |
| gnomAD scaling, selection in binding sites, poison exons (Fig. 5, Supp. Fig. 4) | H.-L. Her | `hsuan-lin_her/projects/ENCODE/5_gnomAD_reference_scaling/`, `6_gnomAD_popgen_analysis/` |
| ClinVar pathogenic variants (Fig. 6) | H.-L. Her | `hsuan-lin_her/projects/ENCODE/7_ClinVar_analysis/` |
| Skipper fork used for the analyses (incl. `check_window_concordance.R` and `quantify_gcbias.py` run by `02_qc_metrics/`) | H.-L. Her, E. A. Boyle | `hsuan-lin_her/projects/skipper/`; public: github.com/algaebrown/skipper (branch `vbb63a25-tscc-charlene`), github.com/YeoLab/skipper |
| Her's own Skipper runs of the ENCODE3 and ENCORE eCLIP samples, read by the RBP-mutation, RBPNet, gnomAD and ClinVar analyses (Figs. 2-6) and in part by the motif analysis | H.-L. Her | `hsuan-lin_her/projects/ENCODE/configs/` |
| Wet-lab eCLIP | lab co-authors | Not code |

Figure assignments follow Her's analysis README; the published full text was not available to check panel letters.

## Notes

- Notebooks have outputs cleared; code is otherwise as run. Paths refer to TSCC storage.
- Co-author storage paths were replaced with placeholders: `<SKIPPER_ENCODE_PIPELINE_DIR>` (adapter FASTAs and
  `repeatmasker.grch38.sort.unique.bed.gz` from the Skipper ENCODE pipeline folder), `<SKIPPER_SINGULARITY_DIR>`
  (Skipper R container) and `<SKIPPER_CONDA_PREFIX>` (a commented-out conda line).
- Unpublished samples: the ENCORE and ENCORE2 manifests were run with 98 experiments that failed or were not
  reviewed in Manual_QC and were not deposited. The first commit has the manifests as run; the second removes the
  rows of every experiment not in GSE315347/GSE315406. ENCODE3 manifests are unchanged (public ENCODE data).
- ENCORE manifests are the 2023-07-28 versions, with TSCC1 `/projects/...` paths; the runs were on TSCC2, where the
  prefix is `/tscc/projects/...`. Later versions (2025-10) split edge cases into separate files; the 2023 versions
  are kept because RPS10_K562_4104 (in GSE315347) is only in them.
- ENCORE2 configs show the last manifest each one pointed to. The ENCORE2 1.99.0 output was built over several
  runs with `MANIFEST` changed between them; the manifests copied next to that output were HepG2_20240201,
  K562_20240206 (three parts), K562_20240505, K562_2024-07-25 and K562_2024-09-09. PABPC1_K562_5117 and
  USP39_K562_5116 are only in K562_2024-11-12; three GEO experiments are only in K562_2025-02-14. The HepG2 config
  names `Skipper_manifest_HepG2_20240505.csv`, which no longer exists in the folder or in git history.
- KHSRP_K562_5001 and UPF1_K562_5002 are in both `Skipper_manifest_K562_20240206.csv` (CLIP adapter `InvRNA1.fasta`) and
  `Skipper_manifest_K562_2024-07-25.csv` (`InvRNA4.fasta`); the rows differ only in the adapter. They were re-run on
  2024-07-25 with the corrected adapter, and GEO holds that run: all 16 of their GSE315406 bigWigs (GSM9426909-16) are
  dated 07/25/2024, and the 336 bigWigs dated 2024-02 equal (40 K562 + 2 HepG2) x 8 without them. Their superseded
  rows are removed from the 20240206 manifest in a separate commit; the first commit has the manifest as run.
- Which manifests sat beside each 1.99.0 output is recorded in B. Yee's `tests/rbp_ark.tsv` in
  github.com/byee4/globus-transfer-tool (read by Her's `0_rbp_id_coverter.ipynb` and `4_generate_successful_configs.ipynb`).
  It lists the ENCORE2 output manifests as `*.reviewed.csv` (the manifests here with a Manual_QC column added) and the
  ENCODE3 v1 output as split manifests `encode3_manifest_{H,K}_fastq_{1,2}.csv`. The `.reviewed.csv` and split files
  survive in no folder or git history; the kept unsplit ENCODE3 manifests were not checked against the splits.
- The RBP-mutation, RBPNet, gnomAD and ClinVar analyses (Figs. 2-6) read Her's own Skipper runs of the same ENCODE3/ENCORE samples
  (her Skipper fork; configs under `hsuan-lin_her/projects/ENCODE/configs/`), not the 1.99.0 outputs here. The 1.99.0
  outputs are read by her annotation, QC, motif and overlap notebooks.
- `02_qc_metrics/generate_odds_data.ipynb` globs `adhoc/output/tested_windows/`, which at run time (2025-05-22) held
  998 symlinks to the 1.99.0 `output/tested_windows/*.tested_windows.tsv.gz` files (ENCODE3 v1 446, ENCODE3 failed 106,
  ENCORE 240, ENCORE2 206). The command that made the links was not saved. A notebook comment says RBM5_K562_5018 and
  RCC2_HepG2_590 ran but gave no output.
- GEO sheets: the final `GEO_submission_encore{,2}_BY.xlsx` were saved 2025-12-31 10:38, after the last kept script
  (2025-12-30 22:48). No kept or dropped script writes the MD5 Checksums tab, and the ENCORE2 MD5 tab changed between the
  last backup and the final sheet (20 more rows, checksum and file-name columns swapped). `processed.checksums` and
  `raw.checksums` were made by commands that were not saved.
- Superseded 1.99.0 configs (`Skipper_config_HepG2_20231231.yaml`, `Skipper_K562-1.99.0-APOBEC3Credo.yaml`, identical
  to the K562 config) are left out.
- GEO gaps: no `reproducible_enriched_windows` TSV for RPS10_K562_4104 (GSE315347) or PABPN1_HepG2_5062 (GSE315406).
- `04_geo_submission/update_geo_titles.py` names one non-deposited experiment in a docstring example.
- The 2026-11 Skipper re-runs in the project folder (`skipper2025revision`, `skipper_celltype_eclip`,
  `skipper_zfp_eclip`) were made after publication and are not part of this paper.

## Data locations on TSCC

- Raw FASTQs: `/tscc/projects/ps-yeolab4/seqdata/<run>/` (paths in each manifest); ENCODE3 FASTQs in
  `/tscc/projects/ps-yeolab4/seqdata/eclip_fastq/`. GEO upload links:
  `/tscc/projects/ps-yeolab3/bay001/charlene_paper_20250521/permanent_data/GEO/eCLIP/{encore,encore2}/`. In GEO.
- Processed (Skipper 1.99.0 v1, the GEO files): `/tscc/projects/ps-yeolab5/rbp-portal/{encore,encore2,encode3}/eclip/Skipper/1.99.0/`,
  deleted; GEO holds the deposited copies. Later re-runs (2.0.0 v1/v2, not used in the paper) are under
  `/tscc/projects/ps-yeolab5/rbp-portal/{encore,encore2,encode3}/eclip/Skipper/2.0.0/`.
- QC metrics: `/tscc/projects/ps-yeolab3/bay001/charlene_paper_20250521/permanent_data/adhoc/output/` (GC bias,
  reproducibility); reads-in-windows outputs (`temporary_data/nreads_*`) were on scratch and are gone. Not in GEO.

## License

See `LICENSE` (UC Regents, non-commercial).
