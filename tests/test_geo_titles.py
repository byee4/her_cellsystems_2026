"""GEO titles receive accessions without duplicates or unrelated metadata changes."""
import openpyxl
import pytest


@pytest.mark.parametrize('library,accession', [('ALPHA_K562_4001_IP_rep1', '4001'), ('BETA_HepG2_50021_IN_rep2', '50021')])
def test_accessions_are_extracted_from_library_names(geo_module, library, accession):
    module = geo_module('update_geo_titles.py')
    assert module.extract_accession_from_library_name(library) == accession


def test_title_updates_are_repeatable_and_leave_already_qualified_titles(geo_module, tmp_path):
    module = geo_module('update_geo_titles.py')
    path = tmp_path / 'submission.xlsx'
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = 'Metadata'
    sheet.append(['SAMPLES'])
    sheet.append(['*library name', 'title', 'keep'])
    sheet.append(['ALPHA_K562_4001_IP_rep1', 'ALPHA eCLIP in K562 cells', 'one'])
    sheet.append(['BETA_HepG2_5002_IN_rep2', 'Input replicate', 'two'])
    sheet.append(['GAMMA_K562_5003_IP_rep1', 'GAMMA [5003] eCLIP', 'three'])
    book.save(path)
    assert module.update_geo_submission_file(str(path)) == (2, 1)
    result = openpyxl.load_workbook(path)['Metadata']
    assert [result.cell(row, 2).value for row in [3, 4, 5]] == ['ALPHA (4001) eCLIP in K562 cells', '(5002) Input replicate', 'GAMMA [5003] eCLIP']
    assert [result.cell(row, 3).value for row in [3, 4, 5]] == ['one', 'two', 'three']
    assert module.update_geo_submission_file(str(path)) == (0, 3)


@pytest.mark.parametrize('titles,expected', [(['one', 'two'], 'All titles are unique'), (['same', 'same'], 'Duplicate titles found')])
def test_uniqueness_verification_reports_duplicates(geo_module, tmp_path, capsys, titles, expected):
    module = geo_module('update_geo_titles.py')
    path = tmp_path / 'submission.xlsx'
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = 'Metadata'
    sheet.append(['*library name', 'title'])
    for index, title in enumerate(titles):
        sheet.append([f'ALPHA_K562_4001_IP_rep{index + 1}', title])
    book.save(path)
    module.verify_unique_titles(str(path))
    assert expected in capsys.readouterr().out
