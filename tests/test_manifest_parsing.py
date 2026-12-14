"""Manifest parsing uses public filename conventions and local tables."""
import pytest


@pytest.mark.parametrize('name,expected', [('ALPHA_K562_4001.reproducible_enriched_windows.tsv.gz', ('ALPHA', 'K562', '4001')), ('/synthetic/BETA_HepG2_5002.reproducible_enriched_windows.tsv.gz', ('BETA', 'HepG2', '5002'))])
def test_processed_filenames_identify_sample(geo_module, name, expected):
    module = geo_module('generate_geo_submission.py')
    assert module.parse_sample_name(name) == expected


def test_manifests_are_concatenated_without_losing_rows(geo_module, tmp_path):
    module = geo_module('generate_geo_submission.py')
    first, second = tmp_path / 'first.csv', tmp_path / 'second.csv'
    first.write_text('Experiment,CLIP_replicate\nALPHA_K562_4001,1\nALPHA_K562_4001,2\n')
    second.write_text('Experiment,CLIP_replicate\nBETA_HepG2_5002,1\n')
    result = module.load_csv_manifests([str(first), str(second)])
    assert result.Experiment.tolist() == ['ALPHA_K562_4001', 'ALPHA_K562_4001', 'BETA_HepG2_5002']
    assert result.CLIP_replicate.tolist() == [1, 2, 1]
    assert result.index.tolist() == [0, 1, 2]
    assert module.load_csv_manifests([]).empty


def test_enriched_window_discovery_uses_only_expected_files(geo_module, tmp_path):
    module = geo_module('generate_geo_submission.py')
    expected = tmp_path / 'ALPHA_K562_4001.reproducible_enriched_windows.tsv.gz'
    expected.write_bytes(b'synthetic')
    (tmp_path / 'unrelated.txt').write_text('ignore')
    other = tmp_path / 'BETA.enriched_windows.tsv.gz'
    other.write_bytes(b'synthetic')
    result = module.get_enriched_windows_files(str(tmp_path))
    assert result == [str(expected), str(other)]
