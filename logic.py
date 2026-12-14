from datetime import date, datetime, time, timedelta
from typing import Optional
from utils import d_iso, d_parse, dt_parse, dt_iso, subtract_intervals, merge_intervals, intersect, month_bounds_dt

def safe_get_hire_date(start_str):
    """Безопасно достает год и месяц приема. Если в базе пусто - берет 2000-01"""
    if not start_str or "-" not in str(start_str):
        return 2000, 1
    try:
        y, m = start_str.split("-")
        return int(y), int(m)
    except:
        return 2000, 1

def extract_night_intervals(s: datetime, e: datetime) -> list[tuple[datetime, datetime]]:
    out = []
    day = s.date() - timedelta(days=1)
    last_day = e.date()
    while day <= last_day:
        w0 = datetime.combine(day, time(22, 0))
        w1 = datetime.combine(day + timedelta(days=1), time(6, 0))
        inter = intersect(s, e, w0, w1)
        if inter: out.append(inter)
        day += timedelta(days=1)
    return out

def build_shift_checker(db, employee_id: int):
    groups = db.list_groups()
    shift_map = {g["id"]: bool(int(g["is_shift"])) for g in groups}
    transfers = db.conn.execute("SELECT transfer_date, group_id FROM employee_transfer WHERE employee_id=? ORDER BY transfer_date DESC", (employee_id,)).fetchall()
    history = [(d_parse(t["transfer_date"]), t["group_id"]) for t in transfers]
    emp = db.get_employee(employee_id)
    current_gid = emp["group_id"]
    def check(target_date: Optional[date] = None) -> bool:
        if target_date is None: return shift_map.get(current_gid, False)
        for t_date, gid in history:
            if target_date >= t_date: return shift_map.get(gid, False)
        return shift_map.get(current_gid, False)
    return check

def is_employee_shift(db, employee_id: int, target_date: Optional[date] = None) -> bool:
    return build_shift_checker(db, employee_id)(target_date)

def default_is_working(d: date, shifted: bool = False) -> bool:
    """Шаблон недели, если дня нет в calendar_day.
    Обычный: Пн–Пт. Смещённый: Вт–Сб (пн и вс выходные)."""
    wd = d.weekday()
    if shifted:
        return wd not in (0, 6)
    return wd < 5

def resolve_is_working(
    d: date,
    shifted: bool,
    work_map: dict,
    holidays_set: Optional[set] = None,
    override_set: Optional[set] = None,
) -> bool:
    """Рабочий ли день для этого сотрудника.

    Шаблон группы (обычная пятидневка или смещённые выходные) — только старт.
    Праздники и дни, которые поставили вручную (is_override), общие и главнее шаблона.
    Старые строки calendar_day без пометки «вручную», если они просто повторяют
    пн–пт / сб–вс, шаблон смещённой группы не затирают.
    """
    holidays_set = holidays_set or set()
    override_set = override_set or set()
    stored = work_map.get(d)
    if d in holidays_set:
        return False if stored is None else bool(stored)
    if d in override_set and stored is not None:
        return bool(stored)
    if stored is None:
        return default_is_working(d, shifted)
    if not shifted:
        return bool(stored)
    if bool(stored) != default_is_working(d, False):
        return bool(stored)
    return default_is_working(d, True)

def _row_flag(row, key: str) -> bool:
    try:
        if key not in row.keys():
            return False
        val = row[key]
        if val is None:
            return False
        return bool(int(val))
    except Exception:
        return False

def build_shifted_weekend_checker(db, employee_id: int):
    groups = db.list_groups()
    flag_map = {g["id"]: _row_flag(g, "shifted_weekends") for g in groups}
    transfers = db.conn.execute(
        "SELECT transfer_date, group_id FROM employee_transfer WHERE employee_id=? ORDER BY transfer_date DESC",
        (employee_id,),
    ).fetchall()
    history = [(d_parse(t["transfer_date"]), t["group_id"]) for t in transfers]
    emp = db.get_employee(employee_id)
    current_gid = emp["group_id"]

    def check(target_date: Optional[date] = None) -> bool:
        current = flag_map.get(current_gid, False)
        if target_date is None or not history:
            return current
        latest_date, latest_gid = history[0]
        # Простое перетаскивание не пишет приказ, но меняет текущую группу.
        if current_gid != latest_gid and target_date >= latest_date:
            return current
        for t_date, gid in history:
            if target_date >= t_date:
                return flag_map.get(gid, False)
        return current

    return check

def is_employee_shifted_weekends(db, employee_id: int, target_date: Optional[date] = None) -> bool:
    return build_shifted_weekend_checker(db, employee_id)(target_date)

def compute_month_norm_minutes(db, employee_id: int, year: int, month: int, shift_checker=None) -> int:
    if shift_checker is None: shift_checker = build_shift_checker(db, employee_id)
    shifted_checker = build_shifted_weekend_checker(db, employee_id)
    start_dt, end_dt = month_bounds_dt(year, month)
    cur, last = start_dt.date(), (end_dt - timedelta(days=1)).date()
    # Неполный месяц приема: норма считается с даты приема по производственному
    # календарю: человек обязан отработать только рабочие дни, идущие после приёма.
    # Симметрично, месяц увольнения/перевода считается по последний день службы
    # (дата увольнения включительно). У старых записей (дата = 1-е число)
    # поведение не меняется.
    hire_iso, end_iso = "", ""
    try:
        emp = db.get_employee(employee_id)
        hire_iso = str(emp["hire_date"] or "").strip()
        if not hire_iso:
            sm = str(emp["start_month"] or "").strip()[:7]
            hire_iso = sm + "-01" if len(sm) == 7 else ""
        end_iso = str(emp["end_date"] or "").strip()
    except Exception:
        hire_iso, end_iso = "", ""
    if len(hire_iso) == 10:
        try:
            hd = d_parse(hire_iso)
            if cur < hd:
                cur = hd
        except Exception:
            pass
    if len(end_iso) == 10:
        try:
            ed = d_parse(end_iso)
            if last > ed:
                last = ed
        except Exception:
            pass
    work_map = db.get_calendar_month(d_iso(cur), d_iso(last))
    override_set = db.get_calendar_overrides(d_iso(cur), d_iso(last))

    # Собираем праздники текущего месяца И первого дня следующего месяца
    # Это нужно чтобы поймать случай: праздник 1-го числа следующего месяца,
    # а предпраздничный день — последний день текущего месяца
    next_day_after_month = end_dt.date()  # end_dt это уже первый день следующего месяца
    holidays_extended = db.get_holidays_month(d_iso(cur), d_iso(next_day_after_month))

    # Теперь вычисляем предпраздничные дни вручную с учётом межмесячной границы
    pre_holidays_set = set()
    for h_date in holidays_extended:
        candidate = h_date - timedelta(days=1)

        # Кандидат должен попадать именно в ТЕКУЩИЙ месяц
        if not (cur <= candidate <= last):
            continue

        # Проверяем что кандидат — рабочий не-праздничный день
        row = db.conn.execute(
            "SELECT is_working, is_holiday FROM calendar_day WHERE date=?",
            (d_iso(candidate),)
        ).fetchone()

        if row:
            row_override = set()
            try:
                if "is_override" in row.keys() and int(row["is_override"] or 0):
                    row_override.add(candidate)
            except Exception:
                pass
            is_working = resolve_is_working(
                candidate,
                shifted_checker(candidate),
                {candidate: bool(int(row["is_working"]))},
                holidays_extended,
                row_override,
            )
            is_holiday = bool(int(row["is_holiday"] if row["is_holiday"] is not None else 0))
        else:
            is_working = default_is_working(candidate, shifted_checker(candidate))
            is_holiday = False

        if is_working and not is_holiday:
            pre_holidays_set.add(candidate)

    # Собираем праздники только текущего месяца (для исключения из нормы)
    holidays_set = db.get_holidays_month(d_iso(cur), d_iso(last))

    # Собираем даты компенсаций (отгулов)
    comp_dates = set()
    rows = db.conn.execute(
        "SELECT event_date FROM compensation WHERE employee_id=? AND method='day_off' "
        "AND event_date IS NOT NULL AND event_date >= ? AND event_date <= ?",
        (employee_id, d_iso(cur), d_iso(last))
    ).fetchall()
    for r in rows:
        comp_dates.add(d_parse(r["event_date"]))

    rows_d = db.conn.execute(
        "SELECT day_off_date FROM comp_day_off_date WHERE employee_id=? "
        "AND day_off_date >= ? AND day_off_date <= ?",
        (employee_id, d_iso(cur), d_iso(last))
    ).fetchall()
    for r in rows_d:
        comp_dates.add(d_parse(r["day_off_date"]))

    total_minutes = 0

    while cur <= last:
        is_working = resolve_is_working(cur, shifted_checker(cur), work_map, holidays_set, override_set)
        is_holiday = cur in holidays_set

        # Считаем только рабочие не-праздничные дни для сменщика
        if is_working and not is_holiday and shift_checker(cur):
            status_row = db.conn.execute(
                "SELECT status FROM employee_day_status WHERE employee_id=? AND date=?",
                (employee_id, d_iso(cur))
            ).fetchone()
            has_status = status_row is not None
            has_comp = cur in comp_dates

            if cur in pre_holidays_set:
                if not has_status and not has_comp:
                    # Предпраздничный рабочий день — 7 часов
                    total_minutes += 7 * 60
                # Если на больничном/отпуске/командировке/отгуле — не добавляем ничего
            else:
                if not has_status and not has_comp:
                    # Обычный рабочий день — 8 часов
                    total_minutes += 8 * 60

        cur += timedelta(days=1)

    return total_minutes

def _get_accruals_for_period(db, employee_id, start_dt, end_dt, shift_checker, holidays_set, details=None):
    duties = db.list_duties_for_period(employee_id, start_dt, end_dt)
    breaks_map = db.breaks_for_duty_ids([int(d["id"]) for d in duties])
    shifted_checker = build_shifted_weekend_checker(db, employee_id)
    res = {"night": 0, "overtime_acc": 0, "days": 0, "shift_night": 0, "shift_holiday": 0}
    # Одна календарная дата может дать только один день. Это множество
    # одинаково важно и для пятидневки, и для сменной внеграфика: перерывы
    # режут дежурство на отрезки, но не должны умножать день за дату.
    counted_days = set()
    duty_details = {}
    overtime_details = []

    def duty_detail(d, seg_start, seg_end, employee_is_shift):
        if details is None:
            return None
        duty_id = int(d["id"])
        item = duty_details.get(duty_id)
        if item is None:
            item = {
                "kind": "duty",
                "duty_id": duty_id,
                "start_dt": seg_start,
                "end_dt": seg_end,
                "comment": str(d["comment"] or ""),
                "duty_shift": bool(int(d["is_shift"] or 0)),
                "employee_shift": bool(employee_is_shift),
                "night": 0,
                "days": 0,
                "day_dates": [],
                "shift_minutes": 0,
                "shift_night": 0,
                "shift_holiday": 0,
            }
            duty_details[duty_id] = item
        else:
            item["start_dt"] = min(item["start_dt"], seg_start)
            item["end_dt"] = max(item["end_dt"], seg_end)
        return item

    curr_m = datetime(start_dt.year, start_dt.month, 1)
    while curr_m < end_dt:
        m_s, m_e = month_bounds_dt(curr_m.year, curr_m.month)
        c_s, c_e = max(m_s, start_dt), min(m_e, end_dt)
        norm = compute_month_norm_minutes(db, employee_id, curr_m.year, curr_m.month, shift_checker)
        m_shift = 0 
        m_duties = [d for d in duties if dt_parse(d["start_dt"]) < c_e and dt_parse(d["end_dt"]) > c_s]
        
        for d in m_duties:
            ds, de = max(dt_parse(d["start_dt"]), c_s), min(dt_parse(d["end_dt"]), c_e)
            is_emp_shifter = shift_checker(ds.date())
            is_duty_marked_as_shift = bool(int(d["is_shift"] or 0))
            det = duty_detail(d, ds, de, is_emp_shifter)

            for ps, pe in subtract_intervals((ds, de), breaks_map.get(int(d["id"]), [])):
                
                if is_emp_shifter:
                    if is_duty_marked_as_shift:
                        # Смена ПО ГРАФИКУ: идет в сравнение с нормой
                        shift_minutes = round((pe - ps).total_seconds() / 60)
                        m_shift += shift_minutes
                        if det is not None:
                            det["shift_minutes"] += shift_minutes
                        
                        # Ночные внутри смены (используем round!)
                        for ns, ne in extract_night_intervals(ps, pe):
                            night_minutes = round((ne - ns).total_seconds() / 60)
                            res["shift_night"] += night_minutes
                            if det is not None:
                                det["shift_night"] += night_minutes
                            
                        # Праздничные внутри смены
                        cd = ps.date()
                        # Используем строгий < для pe, чтобы не захватывать лишний день в полночь
                        while cd <= pe.date():
                            d0 = datetime.combine(cd, time.min)
                            d1 = d0 + timedelta(days=1)
                            if cd in holidays_set:
                                inter = intersect(ps, pe, d0, d1)
                                if inter: 
                                    holiday_minutes = round((inter[1] - inter[0]).total_seconds() / 60)
                                    res["shift_holiday"] += holiday_minutes
                                    if det is not None:
                                        det["shift_holiday"] += holiday_minutes
                            cd += timedelta(days=1)
                    else:
                        # ВНЕ ГРАФИКА: Сверхурочка не копится, даем Дни
                        for ns, ne in extract_night_intervals(ps, pe):
                            night_minutes = round((ne - ns).total_seconds() / 60)
                            res["night"] += night_minutes
                            if det is not None:
                                det["night"] += night_minutes
                            
                        cd = ps.date()
                        while cd <= pe.date():
                            if intersect(ps, pe, datetime.combine(cd, time(6,0)), datetime.combine(cd, time(22,0))):
                                if cd not in counted_days:
                                    counted_days.add(cd)
                                    if det is not None:
                                        det["days"] += 1
                                        det["day_dates"].append(cd)
                            cd += timedelta(days=1)

                else:
                    # ПЯТИДНЕВКА
                    for ns, ne in extract_night_intervals(ps, pe):
                        night_minutes = round((ne - ns).total_seconds() / 60)
                        res["night"] += night_minutes
                        if det is not None:
                            det["night"] += night_minutes

                    cd = ps.date()
                    while cd <= pe.date():
                        is_w = db.get_calendar_month(d_iso(cd), d_iso(cd)).get(cd, default_is_working(cd, shifted_checker(cd)))
                        if not is_w or cd in holidays_set:
                            if intersect(ps, pe, datetime.combine(cd, time(6,0)), datetime.combine(cd, time(22,0))):
                                if cd not in counted_days:
                                    counted_days.add(cd)
                                    if det is not None:
                                        det["days"] += 1
                                        det["day_dates"].append(cd)
                        cd += timedelta(days=1)
                        
        if norm > 0 or m_shift > 0:
            overtime_delta = m_shift - norm
            res["overtime_acc"] += overtime_delta
            if details is not None:
                overtime_details.append({
                    "kind": "overtime_month",
                    "year": int(curr_m.year),
                    "month": int(curr_m.month),
                    "shift_minutes": int(m_shift),
                    "norm_minutes": int(norm),
                    "overtime": int(overtime_delta),
                })
            
        curr_m = m_e

    res["days"] += len(counted_days)
    if details is not None:
        details.extend(sorted(
            duty_details.values(), key=lambda x: (x["start_dt"], x["duty_id"])))
        details.extend(overtime_details)
    return res


def get_accrual_details_for_period(db, employee_id, start_dt, end_dt):
    """Итоги начислений и вклад отдельных дежурств за период.

    Суммы считаются тем же кодом, что и панель «Итоги», а детали
    показывают, какие именно дежурства их дали.
    """
    details = []
    if end_dt <= start_dt:
        return {"night": 0, "overtime_acc": 0, "days": 0,
                "shift_night": 0, "shift_holiday": 0}, details
    holidays = db.get_holidays_month(
        d_iso(date(start_dt.year, 1, 1)),
        d_iso(date(end_dt.year, 12, 31)),
    )
    totals = _get_accruals_for_period(
        db, employee_id, start_dt, end_dt,
        build_shift_checker(db, employee_id), holidays, details,
    )
    return totals, details

# Кэш итогов месяцев. Живёт только внутри одного обновления экрана —
# см. summary_cache_scope. Панорама года считает 12 месяцев, и каждый
# тянет за собой декабри прошлых лет: без кэша это десятки повторных
# расчётов и заметное подёргивание интерфейса при каждой правке.
_SUMMARY_CACHE = {"depth": 0, "data": {}}


def clear_summary_cache():
    _SUMMARY_CACHE["data"].clear()


class summary_cache_scope:
    """Включает кэш итогов месяцев до выхода из контекста.

    Протухнуть не может в принципе: кэш живёт ровно до конца одного
    обновления, а любые правки данных происходят между обновлениями.
    """

    def __enter__(self):
        _SUMMARY_CACHE["depth"] += 1
        return self

    def __exit__(self, *exc):
        _SUMMARY_CACHE["depth"] -= 1
        if _SUMMARY_CACHE["depth"] <= 0:
            _SUMMARY_CACHE["depth"] = 0
            _SUMMARY_CACHE["data"].clear()


def total_overtime_days(end_hours, prev_h_end, end_overtime, prev_o_end, end_days, prev_d_end):
    """«Всего дней» — переработка сотрудника в днях (остаток на конец периода).

    Часовые копилки независимы: минус в одной не съедает часы другой
    (каждая зажимается в ноль ОТДЕЛЬНО — ДВО и сверх нормы за этот год и за
    предыдущий). Положительные часы складываются и делятся на 8-часовой
    рабочий день с округлением вниз, затем прибавляются ДДО (дни).
    """
    minutes = 0
    for m in (end_hours, prev_h_end, end_overtime, prev_o_end):
        m = int(m)
        if m > 0:
            minutes += m
    return minutes // (8 * 60) + int(end_days) + int(prev_d_end)


def previous_year_rest_days(prev_h_end, prev_o_end, prev_d_end):
    """Неиспользованный отдых прошлого года в целых днях.

    Часовые копилки, как и в «Всего дней», зажимаются в ноль отдельно,
    суммируются и делятся на 8-часовой рабочий день. Дни прибавляются
    как есть, но отрицательный прошлогодний остаток отдыхом не считается.
    """
    minutes = max(0, int(prev_h_end or 0)) + max(0, int(prev_o_end or 0))
    return minutes // (8 * 60) + max(0, int(prev_d_end or 0))


def _prod_calendar_maps(prod_calendar, year):
    """Карты рабочих дней и праздников из производственного календаря."""
    work_map = {}
    holidays = set()
    months = (prod_calendar or {}).get("months") or []
    for month_idx, month in enumerate(months[:12], start=1):
        for cell in (month or {}).get("cells") or []:
            try:
                d = date(int(year), month_idx, int(cell.get("d")))
            except Exception:
                continue
            work_map[d] = not bool(cell.get("off"))
            if cell.get("hol"):
                holidays.add(d)
    return work_map, holidays


def count_workdays_between(db, employee_id, start_date, end_date, prod_calendar=None):
    """Сколько рабочих дней сотрудника между датами включительно.

    Сначала действуют дни и праздники из базы (включая ручные правки),
    для отсутствующих дат подставляется официальный производственный
    календарь, а если и его нет — обычный недельный шаблон сотрудника.
    """
    if end_date < start_date:
        return 0

    start_iso, end_iso = d_iso(start_date), d_iso(end_date)
    work_map = db.get_calendar_month(start_iso, end_iso)
    override_set = db.get_calendar_overrides(start_iso, end_iso)
    holidays_set = db.get_holidays_month(start_iso, end_iso)

    prod_map, prod_holidays = _prod_calendar_maps(prod_calendar, start_date.year)
    for d, working in prod_map.items():
        if start_date <= d <= end_date:
            work_map.setdefault(d, working)
            if d in prod_holidays:
                holidays_set.add(d)

    shifted_checker = build_shifted_weekend_checker(db, employee_id)
    total = 0
    cur = start_date
    while cur <= end_date:
        if resolve_is_working(
            cur, bool(shifted_checker(cur)), work_map, holidays_set, override_set
        ):
            total += 1
        cur += timedelta(days=1)
    return total


def split_both_years(cur: dict, prev: dict, comp_type: str, amount: int) -> tuple[int, int]:
    """Делит компенсацию «за оба года» между текущим годом и заначкой.

    cur/prev — остатки, как их показывает окно (getAvailableBalances:
    дни целыми днями, часы целыми часами). Сначала расходуется текущий
    год, затем прошлый — ровно как человек делал это двумя периодами
    вручную. Ёмкость года для дней = дни + часы//8 (лишние дни
    закрываются ночными часами), для часов — часы этого вида.
    Возвращает (сколько из текущего года, сколько из прошлого);
    для часов — в минутах.
    """
    amount = int(amount)
    if comp_type in ("hours", "overtime"):
        cap = int((cur or {}).get(comp_type) or 0) * 60
        first = min(max(0, amount), cap)
        return first, amount - first
    cur = cur or {}
    cap = int(cur.get("days") or 0) + int(cur.get("hours") or 0) // 8
    first = min(max(0, amount), cap)
    return first, amount - first


def _period_start_month(db, employee_id: int, target: date, shift_checker=None) -> int:
    """Начало отчётного периода: день всегда 1-й, месяц настраивается отдельно."""
    if shift_checker is None:
        shift_checker = build_shift_checker(db, employee_id)
    is_shift = bool(shift_checker(target))
    getter = getattr(db, "get_report_period_month", None)
    if getter:
        return int(getter(is_shift))
    return 1


def _accounting_period_start(db, employee_id: int, year: int, month: int,
                             shift_checker=None) -> datetime:
    anchor_month = _period_start_month(db, employee_id, date(year, month, 1), shift_checker)
    start_year = year if month >= anchor_month else year - 1
    return datetime(start_year, anchor_month, 1)


def _period_dayoff_anchor_sql(anchor_expr: str, day_expr: str, start_month: int) -> str:
    """SQL: если отгул вышел за отчётный год приказа, отнести его к его концу."""
    next_start_year = (
        f"(CAST(strftime('%Y', {anchor_expr}) AS INTEGER) + "
        f"CASE WHEN CAST(strftime('%m', {anchor_expr}) AS INTEGER) >= {int(start_month)} "
        "THEN 1 ELSE 0 END)"
    )
    period_end = f"date({next_start_year} || '-{int(start_month):02d}-01', '-1 day')"
    return f"(CASE WHEN date({day_expr}) > {period_end} THEN {period_end} ELSE date({day_expr}) END)"


def _current_year_day_netting(db, employee_id: int, year: int, month: int,
                              base_d: int, period_start: datetime) -> tuple[int, int]:
    """Сколько дней компенсации текущего отчётного периода взято из ночных часов."""
    emp = db.get_employee(employee_id)
    hy, hm = safe_get_hire_date(emp["start_month"])
    if year < hy or (year == hy and month < hm):
        return 0, 0
    period_end = datetime(period_start.year + 1, period_start.month, 1)
    y_s_iso, y_e_iso = d_iso(period_start.date()), d_iso(period_end.date())
    shift_checker = build_shift_checker(db, employee_id)
    start_month = _period_start_month(db, employee_id, period_start.date(), shift_checker)
    eff = _period_dayoff_anchor_sql("c.event_date", "cd.day_off_date", start_month)
    spend = {}
    for r in db.conn.execute(f"""
            SELECT substr({eff},1,7) ym, COUNT(*) c
            FROM comp_day_off_date cd
            JOIN compensation c ON c.id = cd.compensation_id
            WHERE cd.employee_id=?
              AND c.event_date IS NOT NULL AND c.event_date != ''
              AND c.event_date != '1900-01-01'
              AND {eff} >= ? AND {eff} < ?
            GROUP BY 1
        """, (employee_id, y_s_iso, y_e_iso)):
        spend[r["ym"]] = spend.get(r["ym"], 0) + int(r["c"] or 0)
    for r in db.conn.execute("""
            SELECT substr(event_date,1,7) ym, SUM(amount_days) sd
            FROM compensation
            WHERE employee_id=? AND unit='days' AND method='money'
              AND event_date IS NOT NULL AND event_date != ''
              AND event_date != '1900-01-01'
              AND event_date >= ? AND event_date < ?
            GROUP BY 1
        """, (employee_id, y_s_iso, y_e_iso)):
        spend[r["ym"]] = spend.get(r["ym"], 0) + int(r["sd"] or 0)
    if sum(spend.values()) <= base_d:
        return 0, 0

    holidays = db.get_holidays_month(y_s_iso, d_iso((period_end - timedelta(days=1)).date()))
    before = after = cum = 0
    current_month_start = datetime(year, month, 1)
    for ym in sorted(spend):
        ym_year, ym_month = int(ym[:4]), int(ym[5:7])
        spend_month = datetime(ym_year, ym_month, 1)
        if spend_month > current_month_start:
            break
        cum += spend[ym]
        accr = _get_accruals_for_period(
            db, employee_id, period_start, month_bounds_dt(ym_year, ym_month)[1],
            shift_checker, holidays)
        over = max(0, cum - base_d - int(accr["days"] or 0))
        if spend_month < current_month_start:
            before = max(before, over)
        after = max(after, over)
    return before, after

def compute_month_summary(db, employee_id: int, year: int, month: int) -> dict:
    _cms_key = None
    if _SUMMARY_CACHE["depth"] > 0:
        _cms_key = (id(db), employee_id, int(year), int(month))
        _cms_hit = _SUMMARY_CACHE["data"].get(_cms_key)
        if _cms_hit is not None:
            return _cms_hit
    shift_checker = build_shift_checker(db, employee_id)
    emp = db.get_employee(employee_id)
    hire_y, hire_m = safe_get_hire_date(emp["start_month"])
    
    if year < hire_y or (year == hire_y and month < hire_m):
        # Месяц до приёма сотрудника: полный набор нулей с ТОЧНО тем же
        # составом ключей, что и у обычного итога месяца. Раньше здесь
        # возвращался урезанный словарь (без prev_* и comp_*_prev), и
        # открытие «несуществующего» месяца валило панель итогов с
        # KeyError 'prev_h_end'.
        return {k: 0 for k in [
            "norm_minutes", "shift_minutes", "shift_night", "shift_holiday",
            "start_hours", "start_overtime", "start_days",
            "acc_hours", "acc_overtime", "acc_days",
            "comp_h_real", "comp_h_prev", "comp_o_real", "comp_o_prev",
            "comp_d_real", "comp_d_prev",
            "comp_hours", "comp_overtime", "comp_days",
            "end_hours", "end_overtime", "end_days",
            "prev_h_start", "prev_o_start", "prev_d_start",
            "prev_h_end", "prev_o_end", "prev_d_end",
        ]} | {"is_shift": False}

    m_start, m_end = month_bounds_dt(year, month)
    m_s_iso, m_e_iso = d_iso(m_start.date()), d_iso(m_end.date())
    y_start = _accounting_period_start(db, employee_id, year, month, shift_checker)
    period_end = datetime(y_start.year + 1, y_start.month, 1)
    y_start_iso = d_iso(y_start.date())
    period_end_iso = d_iso(period_end.date())
    start_month = y_start.month
    try:
        hire_date = d_parse(str(emp["hire_date"] or "")[:10])
    except Exception:
        hire_date = date(hire_y, hire_m, 1)
    first_accounting_period = y_start.date() <= hire_date < period_end.date()

    # Вводной остаток применяется только в первом отчётном периоде сотрудника.
    if first_accounting_period:
        base_h = int(emp["opening_minutes"] or 0)
        base_o = int(emp["opening_overtime_minutes"] or 0)
        base_d = int(emp["opening_days"] or 0)
        ph = int(emp["prev_opening_minutes"] or 0)
        po = int(emp["prev_opening_overtime_minutes"] or 0)
        pd = int(emp["prev_opening_days"] or 0)
    else:
        base_h = base_o = base_d = 0
        previous_date = y_start.date() - timedelta(days=1)
        prev_summ = compute_month_summary(db, employee_id, previous_date.year, previous_date.month)
        ph, po, pd = prev_summ["end_hours"], prev_summ["end_overtime"], prev_summ["end_days"]

    # Вспомогательная функция для списаний из Эталона (1900 год)
    def get_prev_year_spent(s_iso, e_iso):
        # Часы и сверхнорма — ищем по order_date среди записей с меткой 1900
        r_h = db.conn.execute("""
            SELECT unit, SUM(amount_minutes) as sm 
            FROM compensation 
            WHERE employee_id=? 
              AND event_date='1900-01-01' 
              AND unit IN ('hours', 'overtime')
              AND order_date >= ? AND order_date < ? 
            GROUP BY unit
        """, (employee_id, s_iso, e_iso)).fetchall()

        # Дни через отгулы (comp_day_off_date) — для day_off метода
                # Дни через отгулы (comp_day_off_date) — для day_off метода.
        # Списание крепится к году НАЧАЛА ПЕРИОДА: у новых записей дата старта
        # лежит в order_date родительской записи, у старых (order_date пуст)
        # считается по самому дню. Дни периода, перешагнувшие 1 января,
        # списываются декабрём того года, где период начался, — заначка
        # следующего года не уходит в минус от чужих трат.
        anchor_dayoff = _period_dayoff_anchor_sql(
            "COALESCE(c.order_date, cd.day_off_date)", "cd.day_off_date", start_month)
        r_d_dayoff = db.conn.execute(f"""
            SELECT COUNT(*) as cd 
            FROM comp_day_off_date cd
            JOIN compensation c ON c.id = cd.compensation_id
            WHERE cd.employee_id=? 
              AND c.event_date='1900-01-01' 
              AND c.method='day_off' 
              AND c.unit='days' 
              AND {anchor_dayoff} >= ? 
              AND {anchor_dayoff} < ? 
        """, (employee_id, s_iso, e_iso)).fetchone()["cd"] or 0

        # Дни через приказ (amount_days) — для money метода
        # Здесь смотрим по order_date, так как у денежных нет comp_day_off_date
        r_d_money = db.conn.execute("""
            SELECT COALESCE(SUM(amount_days), 0) as sd
            FROM compensation
            WHERE employee_id=?
              AND event_date='1900-01-01'
              AND method='money'
              AND unit='days'
              AND order_date >= ? AND order_date < ?
        """, (employee_id, s_iso, e_iso)).fetchone()["sd"] or 0

        res = {
            "hours": 0, 
            "overtime": 0, 
            "days": int(r_d_dayoff) + int(r_d_money)
        }
        for row in r_h:
            if row["unit"] == "hours": res["hours"] = int(row["sm"] or 0)
            elif row["unit"] == "overtime": res["overtime"] = int(row["sm"] or 0)
        return res

    # Списания из заначки учитываются только в пределах своего года: на 1 января
    # заначка формируется заново из остатка прошлого года, поэтому траты прошлых
    # лет её больше не уменьшают (и не уводят в минус чужой остаток). Для года
    # приёма окно прежнее — от начала учёта (1900-01-01), чтобы не менять
    # поведение по уже введённым в карточку данным.
    stash_from = "1900-01-01" if first_accounting_period else y_start_iso
    spent_before = get_prev_year_spent(stash_from, m_s_iso)
    spent_now = get_prev_year_spent(m_s_iso, m_e_iso)

    # 3. СПИСАНИЯ ТЕКУЩЕГО ГОДА (Реальные)
    def get_comp_real(s_iso, e_iso):
        r_m = db.conn.execute("""
            SELECT unit, SUM(amount_minutes) as sm 
            FROM compensation 
            WHERE employee_id=? 
            AND (event_date IS NOT NULL AND event_date != '' AND event_date != '1900-01-01')
            AND event_date >= ? 
            AND event_date < ? 
            GROUP BY unit
        """, (employee_id, s_iso, e_iso)).fetchall()

        r_d1 = db.conn.execute("""
            SELECT SUM(amount_days) as sd 
            FROM compensation 
            WHERE employee_id=? 
            AND unit='days' AND method='money' 
            AND (event_date IS NOT NULL AND event_date != '' AND event_date != '1900-01-01')
            AND event_date >= ? 
            AND event_date < ?
        """, (employee_id, s_iso, e_iso)).fetchone()["sd"] or 0

                # Дни отгула крепятся к году НАЧАЛА ПЕРИОДА (event_date записи):
        # период, перешагнувший 1 января, целиком оплачивается тем годом,
        # в котором начался — дни следующего года списываются его декабрём.
        effective_day = _period_dayoff_anchor_sql(
            "c.event_date", "cd.day_off_date", start_month)
        r_d2 = db.conn.execute(f"""
            SELECT COUNT(*) as cd 
            FROM comp_day_off_date cd
            JOIN compensation c ON c.id = cd.compensation_id
            WHERE cd.employee_id=? 
            AND c.event_date IS NOT NULL 
            AND c.event_date != '' 
            AND c.event_date != '1900-01-01' 
            AND {effective_day} >= ? 
            AND {effective_day} < ? 
        """, (employee_id, s_iso, e_iso)).fetchone()["cd"] or 0

        res = {"hours": 0, "overtime": 0, "days": int(r_d1 or 0) + int(r_d2 or 0)}
        for row in r_m:
            if row["unit"] == "hours": res["hours"] = int(row["sm"] or 0)
            elif row["unit"] == "overtime": res["overtime"] = int(row["sm"] or 0)
        return res

    comp_before = get_comp_real(y_start_iso, m_s_iso)
    comp_now = get_comp_real(m_s_iso, m_e_iso)

    # Накопления считаются от начала именно этого отчётного периода.
    period_holidays = db.get_holidays_month(y_start_iso, d_iso((period_end - timedelta(days=1)).date()))
    ytd_before = _get_accruals_for_period(db, employee_id, y_start, m_start, shift_checker, period_holidays)
    this_acc = _get_accruals_for_period(db, employee_id, m_start, m_end, shift_checker, period_holidays)
    norm_m = compute_month_norm_minutes(db, employee_id, year, month, shift_checker)

    # Дни сверх дневной копилки закрываются ночными часами (8 ч = день) —
    # то же правило, что окно компенсации показывает как «Итого: N дн.»
    # (дни + часы/8). Списание делится на «взято днями» и «взято часами»,
    # поэтому остатки и графа «Компенсировано» сходятся арифметически.

    # Заначка: её пул зафиксирован 1 января, лишние дни — из ночных часов.
    def _net_stash(cum_d, cum_h):
        over = max(0, cum_d - pd)
        return cum_d - over, cum_h + over * 480
    nb_d, nb_h = _net_stash(spent_before["days"], spent_before["hours"])
    ne_d, ne_h = _net_stash(spent_before["days"] + spent_now["days"],
                            spent_before["hours"] + spent_now["hours"])
    spent_before = dict(spent_before, days=nb_d, hours=nb_h)
    spent_now = dict(spent_now, days=ne_d - nb_d, hours=ne_h - nb_h)

    # Текущий год: копилка дней растёт с начислениями — считаем по месяцам.
    ex_b, ex_a = _current_year_day_netting(db, employee_id, year, month, base_d, y_start)
    if ex_a:
        comp_before = dict(comp_before, hours=comp_before["hours"] + ex_b * 480,
                           days=comp_before["days"] - ex_b)
        comp_now = dict(comp_now, hours=comp_now["hours"] + (ex_a - ex_b) * 480,
                        days=comp_now["days"] - (ex_a - ex_b))

    # 4. РАСЧЕТ ИТОГОВ (МАТЕМАТИКА)
    
    # Остатки Текущего Года (ЧЕРНЫЕ)
    start_h = base_h + ytd_before["night"] - comp_before["hours"]
    start_o = base_o + ytd_before["overtime_acc"] - comp_before["overtime"]
    start_d = base_d + ytd_before["days"] - comp_before["days"]
    
    # !!! ИСПРАВЛЕНИЕ: Вычитаем только comp_now (НЕ spent_now) !!!
    end_h = start_h + this_acc["night"] - comp_now["hours"]
    end_o = start_o + this_acc["overtime_acc"] - comp_now["overtime"]
    end_d = start_d + this_acc["days"] - comp_now["days"]

    # Остатки Прошлого Года (ЗЕЛЕНЫЕ)
    prev_h_start = ph - spent_before["hours"]
    prev_o_start = po - spent_before["overtime"]
    prev_d_start = pd - spent_before["days"]
    
    prev_h_end = prev_h_start - spent_now["hours"]
    prev_o_end = prev_o_start - spent_now["overtime"]
    prev_d_end = prev_d_start - spent_now["days"]

    result = {
        "norm_minutes": norm_m,
        "shift_minutes": this_acc["night"] if not shift_checker() else (norm_m + (this_acc["overtime_acc"] if norm_m > 0 else 0)),
        "is_shift": shift_checker(),
        "start_hours": start_h, "start_overtime": start_o, "start_days": start_d,
        "acc_hours": this_acc["night"], "acc_overtime": this_acc["overtime_acc"], "acc_days": this_acc["days"],
        "shift_night": this_acc["shift_night"], "shift_holiday": this_acc["shift_holiday"],
        
        # РАЗДЕЛЬНЫЕ СПИСАНИЯ
        "comp_h_real": comp_now["hours"], # Только этот год
        "comp_h_prev": spent_now["hours"], # Только прошлый
        "comp_o_real": comp_now["overtime"],
        "comp_o_prev": spent_now["overtime"],
        "comp_d_real": comp_now["days"],
        "comp_d_prev": spent_now["days"],
        "comp_hours": comp_now["hours"] + spent_now["hours"],
        "comp_overtime": comp_now["overtime"] + spent_now["overtime"],
        "comp_days": comp_now["days"] + spent_now["days"],

        "end_hours": end_h, "end_overtime": end_o, "end_days": end_d,
        "prev_h_start": prev_h_start, "prev_o_start": prev_o_start, "prev_d_start": prev_d_start,
        "prev_h_end": prev_h_end, "prev_o_end": prev_o_end, "prev_d_end": prev_d_end
    }
    if _cms_key is not None:
        _SUMMARY_CACHE["data"][_cms_key] = result
    return result

def validate_non_negative_over_year(db, employee_id: int, year: int) -> tuple[bool, str]:
    emp = db.get_employee(employee_id)
    hy, hm = safe_get_hire_date(emp["start_month"])
    shift_checker = build_shift_checker(db, employee_id)
    
    months_names = ["январе", "феврале", "марте", "апреле", "мае", "июне", 
                    "июле", "августе", "сентябре", "октябре", "ноябре", "декабре"]
    
    for m in range(1, 13):
        if year < hy or (year == hy and m < hm):
            continue
            
        s = compute_month_summary(db, employee_id, year, m)
        
        # Для сменщиков переработка может быть отрицательной внутри года —
        # это нормально, смены распределяются неравномерно.
        # Проверяем переработку только для пятидневщиков.
        is_shift_month = shift_checker(date(year, m, 1))
        
        if s["end_hours"] < 0: 
            return False, f"Ошибка: Не хватает ночных часов в {months_names[m-1]}."
        if not is_shift_month and s["end_overtime"] < 0: 
            return False, f"Ошибка: Не хватает переработки в {months_names[m-1]}."
        if s["end_days"] < 0: 
            return False, f"Ошибка: Не хватает дней отгула в {months_names[m-1]}."

        if s["prev_h_end"] < 0: 
            return False, f"Ошибка: В {months_names[m-1]} превышен лимит остатков прошлого года (Ночные)."
        if s["prev_o_end"] < 0: 
            return False, f"Ошибка: В {months_names[m-1]} превышен лимит остатков прошлого года (Сверх нормы)."
        if s["prev_d_end"] < 0: 
            return False, f"Ошибка: В {months_names[m-1]} превышен лимит остатков прошлого года (Дни)."
            
    return True, ""