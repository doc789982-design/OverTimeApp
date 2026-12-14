#!/usr/bin/env python3
"""Проверка отдельных годовых отчётных периодов сменного и ежедневного графика."""
import os
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from database import DB
from logic import compute_month_summary, clear_summary_cache


def main():
    path = os.path.join(tempfile.mkdtemp(prefix="report_period_"), "test.sqlite")
    db = DB(path)
    shift_group = db.add_group("Сменный график", is_shift=True)
    db.add_employee("Сменин", "Иван", "Иванович", "капитан", "инженер",
                    "2025-12", 0, 10, 0, 0, 0, 0, group_id=shift_group)
    db.add_employee("Ежедневов", "Пётр", "Петрович", "капитан", "инженер",
                    "2025-01", 0, 10, 0, 0, 0, 0)

    assert db.get_report_period_month(True) == 1
    assert db.get_report_period_month(False) == 1

    db.set_report_period_month(True, 12)
    clear_summary_cache()
    dec25 = compute_month_summary(db, 1, 2025, 12)
    nov26 = compute_month_summary(db, 1, 2026, 11)
    dec26 = compute_month_summary(db, 1, 2026, 12)
    jan27 = compute_month_summary(db, 1, 2027, 1)
    assert dec25["end_days"] == 10 and dec25["prev_d_end"] == 0, dec25
    assert nov26["end_days"] == 10, nov26
    assert dec26["end_days"] == 0 and dec26["prev_d_end"] == 10, dec26
    assert jan27["end_days"] == 0 and jan27["prev_d_end"] == 10, jan27

    # Для ежедневки остаётся календарный год; настройка сменщиков её не меняет.
    daily_dec = compute_month_summary(db, 2, 2025, 12)
    assert daily_dec["end_days"] == 10 and daily_dec["prev_d_end"] == 0, daily_dec

    # Новые базы не получают миграционное сообщение; старая база получает его один раз.
    assert db.get_meta("shift_period_notice_state") == "done"
    db.set_meta("shift_period_notice_state", "pending")
    db.conn.execute("DELETE FROM meta WHERE key='shift_period_notice_state'")
    db.conn.commit()
    db.close()
    reopened = DB(path)
    assert reopened.get_meta("shift_period_notice_state") == "pending"
    assert reopened.get_report_period_month(True) == 12
    print("Сменный график: период с 1 декабря, остаток переносится как предыдущий ✓")
    print("Ежедневный график: период с 1 января не изменён ✓")
    print("Состояние уведомления для старой базы создаётся ✓")
    reopened.close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
