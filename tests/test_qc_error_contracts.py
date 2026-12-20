"""Exercise documented QC boundary contracts with disposable local inputs."""

import openpyxl
import pytest

FILTERS = ["filter_by_manual_qc.py", "filter_encore2_by_manual_qc.py"]


@pytest.mark.parametrize("filename", FILTERS)
@pytest.mark.parametrize("library", [None, "", "ALPHA", "ALPHA_K562"])
def test_incomplete_library_has_no_experiment(geo_module, filename, library):
    assert geo_module(filename).extract_experiment_from_library_name(library) is None


@pytest.mark.parametrize("filename", FILTERS)
def test_missing_library_header_returns_none_and_preserves_backup(
    geo_module, tmp_path, filename
):
    source = tmp_path / "submission.xlsx"
    output = tmp_path / "filtered.xlsx"
    book = openpyxl.Workbook()
    book.active.title = "Metadata"
    book.active.append(["instructions only"])
    book.save(source)
    before = source.read_bytes()

    assert (
        geo_module(filename).filter_geo_submission(str(source), str(output), set())
        is None
    )
    assert source.with_name("submission_before_filter.xlsx").read_bytes() == before
    assert not output.exists()


@pytest.mark.parametrize("filename", FILTERS)
def test_filter_stops_at_first_empty_library_cell(geo_module, tmp_path, filename):
    source = tmp_path / "submission.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "Metadata"
    sheet.append(["*library name", "title"])
    sheet.append(["ALPHA_K562_4001_IP_rep1", "retain"])
    sheet.append([None, "section separator"])
    sheet.append(["BETA_K562_4002_IP_rep1", "outside sample section"])
    book.save(source)

    result = geo_module(filename).filter_geo_submission(
        str(source), str(source), {"ALPHA_K562_4001"}
    )
    assert result == (1, 0)
    with source.open("rb") as handle:
        output = openpyxl.load_workbook(handle)
        assert list(output["Metadata"].values) == [
            ("*library name", "title"),
            ("ALPHA_K562_4001_IP_rep1", "retain"),
            (None, "section separator"),
            ("BETA_K562_4002_IP_rep1", "outside sample section"),
        ]
        output.close()


@pytest.mark.parametrize("filename", FILTERS)
def test_missing_metadata_sheet_propagates_error(geo_module, tmp_path, filename):
    source = tmp_path / "submission.xlsx"
    book = openpyxl.Workbook()
    book.save(source)
    with pytest.raises(KeyError, match="Metadata"):
        geo_module(filename).filter_geo_submission(str(source), str(source), set())


def test_encore_pass_is_case_sensitive(geo_module, tmp_path):
    source = tmp_path / "qc.csv"
    source.write_text("Experiment,Manual_QC\nA,PASS\nB,pass\nC,Pass\n")
    assert geo_module("filter_by_manual_qc.py").get_passed_experiments(
        [str(source)]
    ) == {"A"}


def test_encore2_skips_files_without_qc_column(geo_module, tmp_path):
    (tmp_path / "missing.csv").write_text("Experiment,Notes\nA,not reviewed\n")
    (tmp_path / "reviewed.csv").write_text("Experiment,manual_qc\nB,pass\n")
    assert geo_module("filter_encore2_by_manual_qc.py").get_passed_experiments_encore2(
        str(tmp_path / "*.csv")
    ) == {"B"}
