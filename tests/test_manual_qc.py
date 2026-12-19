"""Manual-QC manifests and GEO filtering use synthetic CSV and workbook fixtures."""
from pathlib import Path

import openpyxl
import pytest


@pytest.mark.parametrize('filename', ['filter_by_manual_qc.py', 'filter_encore2_by_manual_qc.py'])
@pytest.mark.parametrize('library,experiment', [('ALPHA_K562_4001_IP_rep1', 'ALPHA_K562_4001'), ('BETA_HepG2_5002_IN_rep2', 'BETA_HepG2_5002')])
def test_library_names_identify_experiment(geo_module, filename, library, experiment):
    module = geo_module(filename)
    assert module.extract_experiment_from_library_name(library) == experiment


def test_qc_union_deduplicates_passed_experiments(geo_module, tmp_path):
    module = geo_module('filter_by_manual_qc.py')
    first, second = tmp_path / 'first.csv', tmp_path / 'second.csv'
    first.write_text('Experiment,Manual_QC\nALPHA_K562_4001,PASS\nBETA_K562_4002,FAIL\nALPHA_K562_4001,PASS\n')
    second.write_text('Experiment,Manual_QC\nGAMMA_HepG2_4003,PASS\n')
    assert module.get_passed_experiments([str(first), str(second)]) == {'ALPHA_K562_4001', 'GAMMA_HepG2_4003'}
    assert module.get_passed_experiments([]) == set()


def test_encore2_qc_accepts_header_and_value_case_variants(geo_module, tmp_path):
    module = geo_module('filter_encore2_by_manual_qc.py')
    (tmp_path / 'first.csv').write_text('Experiment,MANUAL_QC\nALPHA_K562_5001,pass\nBETA_K562_5002,Fail\nALPHA_K562_5001,PASS\n')
    (tmp_path / 'second.csv').write_text('Experiment,Manual_QC\nGAMMA_HepG2_5003,Pass\n')
    assert module.get_passed_experiments_encore2(str(tmp_path / '*.csv')) == {'ALPHA_K562_5001', 'GAMMA_HepG2_5003'}
    assert module.get_passed_experiments_encore2(str(tmp_path / 'absent*.csv')) == set()


@pytest.mark.parametrize('filename', ['filter_by_manual_qc.py', 'filter_encore2_by_manual_qc.py'])
@pytest.mark.parametrize('passed', [set(), {'ALPHA_K562_4001'}, {'ALPHA_K562_4001', 'BETA_HepG2_4002'}])
def test_workbook_filter_preserves_metadata_and_original_backup(geo_module, tmp_path, filename, passed):
    module = geo_module(filename)
    source, output = tmp_path / 'submission.xlsx', tmp_path / 'filtered.xlsx'
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = 'Metadata'
    sheet.append(['submission instructions'])
    sheet.append(['SAMPLES'])
    sheet.append(['*library name', 'title', 'synthetic extra metadata'])
    rows = [('ALPHA_K562_4001_IP_rep1', 'alpha first', 11), ('BETA_HepG2_4002_IN_rep1', 'beta first', 22), ('ALPHA_K562_4001_IP_rep2', 'alpha second', 33)]
    for row in rows:
        sheet.append(row)
    book.create_sheet('Additional').append(['untouched metadata'])
    book.save(source)
    before = source.read_bytes()
    expected = [row for row in rows if '_'.join(row[0].split('_')[:3]) in passed]
    kept, removed = module.filter_geo_submission(str(source), str(output), passed)
    assert (kept, removed) == (len(expected), len(rows) - len(expected))
    backup = source.with_name('submission_before_filter.xlsx')
    assert backup.read_bytes() == before
    result = openpyxl.load_workbook(output)
    assert list(result['Metadata'].values)[:3] == [('submission instructions', None, None), ('SAMPLES', None, None), ('*library name', 'title', 'synthetic extra metadata')]
    actual = list(result['Metadata'].values)[3:3 + len(expected)]
    assert actual == expected
    assert result['Additional']['A1'].value == 'untouched metadata'
