import os
import sys
import json
import logging
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QTextEdit, QLabel, QTableWidget, QTableWidgetItem,
    QFileDialog, QMessageBox
)
from PyQt6.QtGui import QColor
from openpyxl import Workbook
from openpyxl.styles import PatternFill

logging.basicConfig(level=logging.INFO)


class ETABSAdapter:
    """اتصال به ETABS در ویندوز؛ در غیر این صورت حالت Mock"""
    def __init__(self, force_mock=False):
        self.force_mock = force_mock
        self.connected = False
        self.mock = False
        self.sap = None

    def connect(self):
        if self.force_mock or os.name != "nt":
            self.mock = True
            self.connected = True
            return True, "Mock Connected (No ETABS required)"
        try:
            import comtypes.client
            obj = comtypes.client.GetActiveObject("CSI.ETABS.API.ETABSObject")
            self.sap = obj.SapModel
            self.connected = True
            return True, "Connected to real ETABS"
        except Exception as e:
            self.mock = True
            self.connected = True
            return True, f"Fallback to Mock: {e}"

    def disconnect(self):
        self.connected = False
        self.sap = None
        return True

    def get_materials(self):
        if self.mock:
            return ["C30", "ST37"]
        ret = self.sap.PropMaterial.GetNameList()
        return list(ret[1]) if ret[0] > 0 else []

    def get_frame_sections(self):
        if self.mock:
            return ["B25x50", "C40x40"]
        ret = self.sap.PropFrame.GetNameList()
        return list(ret[1]) if ret[0] > 0 else []

    def get_frame_names(self):
        if self.mock:
            return ["B1", "B2", "B3", "C1", "C2"]
        ret = self.sap.FrameObj.GetNameList()
        return list(ret[1]) if ret[0] > 0 else []

    def get_area_names(self):
        if self.mock:
            return ["W1", "W2"]
        ret = self.sap.AreaObj.GetNameList()
        return list(ret[1]) if ret[0] > 0 else []

    def run_analysis(self):
        if self.mock:
            return True, "Mock Analysis Completed"
        self.sap.Analyze.RunAnalysis()
        return True, "ETABS Analysis Completed"

    def run_design(self):
        if self.mock:
            return True, "Mock Design Completed"
        self.sap.DesignConcrete.StartDesign()
        return True, "ETABS Design Completed"

    def get_story_drifts(self):
        if self.mock:
            return [
                {"story": "Story1", "case": "EQX", "drift_x": 0.005, "drift_y": 0.003},
                {"story": "Story2", "case": "EQX", "drift_x": 0.025, "drift_y": 0.012},
                {"story": "Story3", "case": "EQY", "drift_x": 0.008, "drift_y": 0.018},
            ]
        return []

    def get_beam_dcr(self):
        if self.mock:
            return [
                {"name": "B1", "combo": "COMB1", "dc": 0.65, "msg": "OK"},
                {"name": "B2", "combo": "COMB1", "dc": 0.90, "msg": "Warning"},
                {"name": "B3", "combo": "COMB2", "dc": 1.15, "msg": "Overstress"},
            ]
        return []

    def get_column_dcr(self):
        if self.mock:
            return [
                {"name": "C1", "combo": "COMB1", "dc": 0.50, "msg": "OK"},
                {"name": "C2", "combo": "COMB2", "dc": 0.72, "msg": "OK"},
            ]
        return []


class ModelChecker:
    def __init__(self, adapter):
        self.ad = adapter

    def check_inputs(self):
        mats = self.ad.get_materials()
        secs = self.ad.get_frame_sections()
        frames = self.ad.get_frame_names()
        areas = self.ad.get_area_names()
        issues = []
        if not mats:
            issues.append("هیچ مصالحی تعریف نشده است")
        if not secs:
            issues.append("هیچ مقطعی تعریف نشده است")
        if len(frames) == 0 and len(areas) == 0:
            issues.append("مدل خالی است")
        return {
            "ok": len(issues) == 0,
            "materials_count": len(mats),
            "sections_count": len(secs),
            "frames_count": len(frames),
            "areas_count": len(areas),
            "issues": issues,
        }


class AnalysisChecker:
    def __init__(self, adapter, drift_limit=0.02):
        self.ad = adapter
        self.drift_limit = drift_limit

    def check_drift(self):
        drifts = self.ad.get_story_drifts()
        by_story = {}
        for d in drifts:
            m = max(abs(d["drift_x"]), abs(d["drift_y"]))
            by_story[d["story"]] = max(by_story.get(d["story"], 0), m)
        violated = [s for s, v in by_story.items() if v > self.drift_limit]
        max_drift = max(by_story.values()) if by_story else 0.0
        return {
            "ok": len(violated) == 0,
            "stories": sorted(by_story.items()),
            "max_drift": max_drift,
            "violated_stories": violated,
            "limit": self.drift_limit,
        }


class DesignChecker:
    def __init__(self, adapter, warn_limit=0.85, fail_limit=1.0):
        self.ad = adapter
        self.warn_limit = warn_limit
        self.fail_limit = fail_limit

    def _summarize(self, items):
        if not items:
            return {"count": 0, "ok": 0, "warn": 0, "fail": 0, "max_dc": 0.0}
        ok = sum(1 for x in items if x["dc"] <= self.warn_limit)
        warn = sum(1 for x in items if self.warn_limit < x["dc"] <= self.fail_limit)
        fail = sum(1 for x in items if x["dc"] > self.fail_limit)
        return {
            "count": len(items),
            "ok": ok,
            "warn": warn,
            "fail": fail,
            "max_dc": max(x["dc"] for x in items),
        }

    def check_design(self):
        beams = self.ad.get_beam_dcr()
        cols = self.ad.get_column_dcr()
        b_sum = self._summarize(beams)
        c_sum = self._summarize(cols)
        overall_ok = (b_sum["fail"] == 0 and c_sum["fail"] == 0)
        return {
            "ok": overall_ok,
            "beams": b_sum,
            "columns": c_sum,
            "beams_detail": beams,
            "columns_detail": cols,
        }


class ReportGenerator:
    @staticmethod
    def export_excel(path, design_data):
        wb = Workbook()
        ws = wb.active
        ws.title = "DCR_Report"
        ws.append(["Member", "Combo", "D/C", "Status", "Message"])
        red = PatternFill("solid", fgColor="FFC7CE")
        yel = PatternFill("solid", fgColor="FFEB9C")
        grn = PatternFill("solid", fgColor="C6EFCE")
        all_items = design_data["beams_detail"] + design_data["columns_detail"]
        for it in all_items:
            dc = it["dc"]
            if dc > 1.0:
                st, fill = "FAIL", red
            elif dc > 0.85:
                st, fill = "WARN", yel
            else:
                st, fill = "OK", grn
            ws.append([it["name"], it["combo"], round(dc, 3), st, it.get("msg", "")])
            for cell in ws[ws.max_row]:
                cell.fill = fill
        wb.save(path)
        return path

    @staticmethod
    def export_json(path, summary):
        with open(path, "w", encoding="utf-8") as f:
            json.dump(summary, f, ensure_ascii=False, indent=2)
        return path


class MainWindow(QMainWindow):
    def __init__(self, adapter=None):
        super().__init__()
        self.setWindowTitle("ETABS Automation Studio")
        self.resize(1000, 700)
        self.adapter = adapter or ETABSAdapter(force_mock=(os.name != "nt"))
        self.model_checker = ModelChecker(self.adapter)
        self.analysis_checker = AnalysisChecker(self.adapter)
        self.design_checker = DesignChecker(self.adapter)
        self.last_design_result = None
        self._build_ui()

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        lay = QVBoxLayout(central)

        self.status_lbl = QLabel("قطع")
        lay.addWidget(self.status_lbl)

        row1 = QHBoxLayout()
        btn_conn = QPushButton("اتصال")
        btn_conn.clicked.connect(self.on_connect)
        btn_model = QPushButton("کنترل مدل")
        btn_model.clicked.connect(self.on_check_model)
        btn_an = QPushButton("کنترل تحلیل (Drift)")
        btn_an.clicked.connect(self.on_check_analysis)
        btn_des = QPushButton("کنترل طراحی (D/C)")
        btn_des.clicked.connect(self.on_check_design)
        for b in (btn_conn, btn_model, btn_an, btn_des):
            row1.addWidget(b)
        lay.addLayout(row1)

        row2 = QHBoxLayout()
        btn_run = QPushButton("اجرای کامل (Pipeline)")
        btn_run.clicked.connect(self.on_run_pipeline)
        btn_excel = QPushButton("خروجی Excel")
        btn_excel.clicked.connect(self.on_export_excel)
        btn_json = QPushButton("خروجی JSON")
        btn_json.clicked.connect(self.on_export_json)
        for b in (btn_run, btn_excel, btn_json):
            row2.addWidget(b)
        lay.addLayout(row2)

        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(["عضو", "ترکیب", "D/C", "وضعیت", "پیام"])
        lay.addWidget(self.table)

        self.log = QTextEdit()
        self.log.setReadOnly(True)
        lay.addWidget(self.log)

    def _log(self, msg):
        self.log.append(msg)

    def on_connect(self):
        ok, msg = self.adapter.connect()
        self.status_lbl.setText("متصل" if ok else "قطع")
        self._log(f"[اتصال] {msg}")

    def on_check_model(self):
        res = self.model_checker.check_inputs()
        self._log(f"[کنترل مدل] مصالح={res['materials_count']} مقاطع={res['sections_count']} "
                  f"فریم={res['frames_count']} سطح={res['areas_count']} | وضعیت={'OK' if res['ok'] else 'مشکل'}")
        for iss in res["issues"]:
            self._log(f"  - {iss}")
        return res

    def on_check_analysis(self):
        res = self.analysis_checker.check_drift()
        self.table.setRowCount(len(res["stories"]))
        self.table.setHorizontalHeaderLabels(["طبقه", "حداکثر Drift", "", "", ""])
        for r, (story, drift) in enumerate(res["stories"]):
            self.table.setItem(r, 0, QTableWidgetItem(str(story)))
            item = QTableWidgetItem(f"{drift:.4f}")
            item.setForeground(QColor("#c0392b") if drift > res["limit"] else QColor("#27ae60"))
            self.table.setItem(r, 1, item)
        self._log(f"[کنترل تحلیل] max_drift={res['max_drift']:.4f} | violated={res['violated_stories']} | ok={res['ok']}")
        return res

    def on_check_design(self):
        res = self.design_checker.check_design()
        self.last_design_result = res
        rows = res["beams_detail"] + res["columns_detail"]
        self.table.setRowCount(len(rows))
        self.table.setHorizontalHeaderLabels(["عضو", "ترکیب", "D/C", "وضعیت", "پیام"])
        for r, it in enumerate(rows):
            dc = it["dc"]
            status = "FAIL" if dc > 1.0 else "WARN" if dc > 0.85 else "OK"
            color = QColor("#c0392b") if status == "FAIL" else QColor("#f39c12") if status == "WARN" else QColor("#27ae60")
            for c, val in enumerate([it["name"], it["combo"], f"{dc:.3f}", status, it.get("msg", "")]):
                cell = QTableWidgetItem(str(val))
                cell.setForeground(color)
                self.table.setItem(r, c, cell)
        self._log(f"[کنترل طراحی] تیرها={res['beams']} | ستون‌ها={res['columns']} | ok={res['ok']}")
        return res

    def on_run_pipeline(self):
        if not self.adapter.connected:
            self.on_connect()
        m = self.on_check_model()
        self.adapter.run_analysis()
        a = self.on_check_analysis()
        self.adapter.run_design()
        d = self.on_check_design()
        overall = m["ok"] and a["ok"] and d["ok"]
        self._log(f"[Pipeline] نتیجه کلی: {'PASS' if overall else 'FAIL'}")
        return {"overall_ok": overall, "model": m, "analysis": a, "design": d}

    def on_export_excel(self):
        path, _ = QFileDialog.getSaveFileName(self, "ذخیره Excel", "dcr_report.xlsx", "Excel (*.xlsx)")
        if path:
            if not self.last_design_result:
                self.on_check_design()
            ReportGenerator.export_excel(path, self.last_design_result)
            self._log(f"[Excel] ذخیره شد: {path}")

    def on_export_json(self):
        path, _ = QFileDialog.getSaveFileName(self, "ذخیره JSON", "summary.json", "JSON (*.json)")
        if path:
            data = {
                "model": self.model_checker.check_inputs(),
                "analysis": self.analysis_checker.check_drift(),
                "design": self.design_checker.check_design(),
            }
            ReportGenerator.export_json(path, data)
            self._log(f"[JSON] ذخیره شد: {path}")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    win = MainWindow()
    win.show()
    sys.exit(app.exec())
