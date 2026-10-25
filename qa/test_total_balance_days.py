#!/usr/bin/env python3
"""Итог дней «Всего» разделён на текущий и предыдущий год везде."""
import os
import sys
import tempfile
import types
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
os.environ.setdefault("QSG_RASTER_BACKEND", "1")
os.environ.setdefault("OVERTIMETAB_SANDBOX_FONTS", "1")
sys.modules.setdefault("win32print", types.ModuleType("win32print"))

from database import DB  # noqa: E402
from logic import compute_month_summary, total_overtime_days  # noqa: E402
from print_engine import _compute_days_overlay  # noqa: E402
from export import TemplateExporter  # noqa: E402
from openpyxl import load_workbook  # noqa: E402


class FakePrintModel:
    def compensation_trios(self):
        return {"start": {}, "end": {}}

    def _data_rows(self):
        return [16]


def main():
    temp = Path(tempfile.mkdtemp(prefix="total_balance_days_"))
    db_path = temp / "test.sqlite"
    db = DB(str(db_path))
    db.add_employee(
        "Тестов", "Иван", "Иванович", "капитан", "инженер", "2026-01",
        600, 3, 360, 1200, 600, 2,
    )
    db.conn.commit()

    summ = compute_month_summary(db, 1, 2026, 1)
    current_total = total_overtime_days(
        summ["end_hours"], 0, summ["end_overtime"], 0, summ["end_days"], 0)
    previous_total = total_overtime_days(
        0, summ["prev_h_end"], 0, summ["prev_o_end"], 0, summ["prev_d_end"])
    assert current_total > 0 and previous_total > 0, (summ, current_total, previous_total)

    # Печатная версия: текущий итог и прошлый год отдельной строкой в скобках.
    overlay = _compute_days_overlay(str(db_path), 2026, 1, FakePrintModel())
    assert overlay[(16, "start")].startswith("Всего "), overlay
    assert "\n(" in overlay[(16, "start")], overlay
    assert overlay[(16, "end")].startswith("Всего "), overlay
    assert "\n(" in overlay[(16, "end")], overlay
    print("A: печатный итог содержит текущий год и предыдущий в скобках ✓")

    # Excel: в ячейках остатков дней сохраняются отдельные значения копилки,
    # затем добавлен общий итог с предыдущим годом в скобках.
    out_path = temp / "filled.xlsx"
    TemplateExporter.export(
        db, 2026, 1, str(ROOT / "Template.xlsx"), str(out_path), sheet_name="Лист1")
    sheet = load_workbook(out_path, data_only=False).active
    start_text = str(sheet["E16"].value or "")
    end_text = str(sheet["AS16"].value or "")
    for value, label in ((start_text, "на начало"), (end_text, "на конец")):
        assert "Всего " in value and "\n(" in value, (label, value)
    print("B: Excel содержит общий итог и предыдущий год в скобках рядом с остатками ✓")

    db.close()
    print("PASS: итог дней «Всего» разделён в панели, печати и Excel")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
