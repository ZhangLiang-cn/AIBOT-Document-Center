"""Tests for OCR fallback and honest diagnostics, using only virtual demonstration content."""
import sys
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1] / 'aibotdocflow'
sys.path.insert(0, str(ROOT / 'scripts'))
from documentflow_engine.ocr import capabilities
from documentflow_engine.cli import doctor,ocr_test


def test_diagnostic_has_distinct_office_and_ocr_status():
    result = doctor()
    assert isinstance(result['can_convert_office'], bool)
    assert isinstance(result['can_ocr'], bool)
    assert 'tesseract' in result['ocr_engines']
    assert 'rapidocr' in result['ocr_engines']
    assert result['can_ocr'] == result['ocr_engines']['available']


def test_ocr_selftest_output_has_honest_status():
    info = capabilities()
    outcome = ocr_test()
    assert outcome['status'] in {'passed','failed','unverified','unavailable','review_required'}
    if not info['available']:
        assert outcome['status'] == 'unavailable' and outcome['ok'] is False


def test_tesseract_requires_chinese_pack():
    result = capabilities()['tesseract']
    if result['chinese_ready']:
        assert 'chi_sim' in result['languages'] or 'chi_tra' in result['languages']
