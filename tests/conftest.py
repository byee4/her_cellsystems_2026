"""Load GEO helper scripts without executing their project-specific main functions."""
import importlib.util
from pathlib import Path

import pytest


@pytest.fixture
def geo_module():
    def load(filename):
        path = Path(__file__).resolve().parents[1] / '04_geo_submission' / filename
        spec = importlib.util.spec_from_file_location('geo_helpers', path)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        return module
    return load
