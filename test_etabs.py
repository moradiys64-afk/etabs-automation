import os
import pytest
from openpyxl import load_workbook
from etabs_automation import (
    ETABSAdapter, ModelChecker, AnalysisChecker,
    DesignChecker, ReportGenerator, MainWindow
)

@pytest.fixture
def mock_adapter():
    ad = ETABSAdapter(force_mock=True)
    ad.connect()
    return ad

def test_connect_mock(mock_adapter):
    assert mock_adapter.connected is True
    assert mock_adapter.mock is True

def test_model_checker(mock_adapter):
    res = ModelChecker(mock_adapter).check_inputs()
    assert res["ok"] is True
    assert res["materials_count"] == 2
    assert res["sections_count"] == 2
    assert res["frames_count"] == 5
    assert res["areas_count"] == 2

def test_analysis_drift(mock_adapter):
    res = AnalysisChecker(mock_adapter, drift_limit=0.02).check_drift()
    assert res["max_drift"] == pytest.approx(0.025)
    assert "Story2" in res["violated_stories"]
    assert res["ok"] is False

def test_design_dcr_classification(mock_adapter):
    res = DesignChecker(mock_adapter).check_design()
    assert res["beams"]["ok"] == 1
    assert res["beams"]["warn"] == 1
    assert res["beams"]["fail"] == 1
    assert res["beams"]["max_dc"] == pytest.approx(1.15)
    assert res["columns"]["ok"] == 2
    assert res["ok"] is False

def test_pipeline_and_excel_export(mock_adapter, tmp_path):
    res = DesignChecker(mock_adapter).check_design()
    excel_path = tmp_path / "report.xlsx"
    ReportGenerator.export_excel(str(excel_path), res)
    assert excel_path.exists()
    wb = load_workbook(excel_path)
    ws = wb.active
    assert ws.max_row == 6  # header + 5 members

def test_ui_headless(mock_adapter):
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PyQt6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    win = MainWindow(adapter=mock_adapter)
    res_m = win.on_check_model()
    res_a = win.on_check_analysis()
    res_d = win.on_check_design()
    assert res_m["ok"] is True
    assert res_a["max_drift"] > 0
    assert res_d["beams"]["fail"] == 1
    assert win.table.rowCount() == 5
