"""FASTQ mappings and symlinks from synthetic submission manifests."""

import importlib.util
from pathlib import Path

import pandas as pd
import pytest


@pytest.fixture
def load_helper(monkeypatch, tmp_path):
    monkeypatch.chdir(tmp_path)

    def load(filename):
        path = Path(__file__).resolve().parents[1] / "04_geo_submission" / filename
        spec = importlib.util.spec_from_file_location(Path(filename).stem, path)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        return module

    return load


def manifest(tmp_path, rows):
    folder = tmp_path / "encore2"
    folder.mkdir(exist_ok=True)
    pd.DataFrame(rows).to_csv(folder / "synthetic.reviewed.csv", index=False)


@pytest.mark.parametrize("qc_column", ["Manual_QC", "manual_qc", "MANUAL_QC"])
def test_pass_experiments_are_unique_and_include_sample_metadata(
    load_helper, tmp_path, qc_column
):
    module = load_helper("add_new_encore2_datasets.py")
    manifest(
        tmp_path,
        [
            {
                "Experiment": "EXAMPLE_PASS",
                "RBP": "RBP1",
                "Cells": "CELL1",
                qc_column: "PASS",
            },
            {
                "Experiment": "EXAMPLE_PASS",
                "RBP": "RBP1",
                "Cells": "CELL1",
                qc_column: "pass",
            },
            {
                "Experiment": "EXAMPLE_FAIL",
                "RBP": "RBP2",
                "Cells": "CELL2",
                qc_column: "FAIL",
            },
        ],
    )
    assert module.get_all_pass_experiments_from_csvs() == {
        "EXAMPLE_PASS": {
            "experiment": "EXAMPLE_PASS",
            "rbp": "RBP1",
            "cells": "CELL1",
            "csv_source": "encore2/synthetic.reviewed.csv",
        }
    }


def test_pass_reader_skips_files_without_qc_column(load_helper, tmp_path):
    module = load_helper("add_new_encore2_datasets.py")
    manifest(tmp_path, [{"Experiment": "EXAMPLE", "RBP": "RBP1", "Cells": "CELL1"}])
    assert module.get_all_pass_experiments_from_csvs() == {}


def test_fastq_library_mapping_uses_distinct_input_and_clip_replicates(
    load_helper, tmp_path
):
    module = load_helper("audit_and_fix_encore2_fastq.py")
    manifest(
        tmp_path,
        [
            {
                "Experiment": "EXAMPLE",
                "Input_replicate": 1,
                "CLIP_replicate": 2,
                "Input_fastq": "/synthetic/input.fastq.gz",
                "CLIP_fastq": "/synthetic/ip.fastq.gz",
            },
            {
                "Experiment": "OTHER",
                "Input_replicate": 3,
                "CLIP_replicate": 4,
                "Input_fastq": None,
                "CLIP_fastq": "/synthetic/other.fastq.gz",
            },
        ],
    )
    assert module.get_correct_fastq_mapping_from_csvs() == {
        "EXAMPLE_INPUT_rep1": "input.fastq.gz",
        "EXAMPLE_IP_rep2": "ip.fastq.gz",
        "OTHER_IP_rep4": "other.fastq.gz",
    }


@pytest.mark.parametrize("columns", [["Experiment"], ["Input_fastq", "CLIP_fastq"]])
def test_library_mapping_skips_manifests_without_required_columns(
    load_helper, tmp_path, columns
):
    module = load_helper("audit_and_fix_encore2_fastq.py")
    manifest(tmp_path, [{column: "value" for column in columns}])
    assert module.get_correct_fastq_mapping_from_csvs() == {}


def test_raw_file_mapping_groups_experiments_replicates_and_fractions(
    load_helper, tmp_path
):
    module = load_helper("create_encore2_raw_softlinks.py")
    manifest(
        tmp_path,
        [
            {
                "Experiment": "EXAMPLE",
                "Sample": "S1",
                "Input_replicate": 1,
                "CLIP_replicate": 2,
                "Input_fastq": "/synthetic/input.fastq.gz",
                "CLIP_fastq": "/synthetic/ip2.fastq.gz",
            },
            {
                "Experiment": "EXAMPLE",
                "Sample": "S2",
                "Input_replicate": 1,
                "CLIP_replicate": 3,
                "Input_fastq": "/synthetic/input.fastq.gz",
                "CLIP_fastq": "/synthetic/ip3.fastq.gz",
            },
        ],
    )
    assert module.get_raw_files_from_csvs() == {
        "EXAMPLE": {
            1: {"INPUT": "/synthetic/input.fastq.gz"},
            2: {"IP": "/synthetic/ip2.fastq.gz"},
            3: {"IP": "/synthetic/ip3.fastq.gz"},
        }
    }


@pytest.mark.parametrize("missing", ["Sample", "Input_fastq", "CLIP_fastq"])
def test_raw_mapping_skips_incomplete_manifest_layout(load_helper, tmp_path, missing):
    module = load_helper("create_encore2_raw_softlinks.py")
    row = dict(
        Experiment="EXAMPLE",
        Sample="S",
        Input_replicate=1,
        CLIP_replicate=1,
        Input_fastq="in.gz",
        CLIP_fastq="ip.gz",
    )
    row.pop(missing)
    manifest(tmp_path, [row])
    assert module.get_raw_files_from_csvs() == {}


def test_empty_manifest_inventory_has_no_mappings(load_helper):
    for filename, name in [
        ("add_new_encore2_datasets.py", "get_all_pass_experiments_from_csvs"),
        ("audit_and_fix_encore2_fastq.py", "get_correct_fastq_mapping_from_csvs"),
        ("create_encore2_raw_softlinks.py", "get_raw_files_from_csvs"),
    ]:
        assert getattr(load_helper(filename), name)() == {}


def test_raw_links_are_idempotent_and_preserve_fixture_sources(
    load_helper, tmp_path, capsys
):
    module = load_helper("create_raw_softlinks.py")
    source_dir = tmp_path / "synthetic_sources"
    source_dir.mkdir()
    source = source_dir / "sample.fastq.gz"
    source.write_bytes(b"synthetic FASTQ fixture")

    module.create_raw_folder_with_softlinks("encore2", [str(source)])
    link = tmp_path / "encore2" / "raw" / source.name
    assert link.is_symlink()
    assert link.resolve() == source
    capsys.readouterr()

    module.create_raw_folder_with_softlinks("encore2", [str(source)])
    assert "Skipped (already exist): 1 softlinks" in capsys.readouterr().out
    assert source.read_bytes() == b"synthetic FASTQ fixture"
