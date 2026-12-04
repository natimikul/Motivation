"""Мотивация отдела — Streamlit-приложение.

Сбор данных от сотрудников, месячная статистика, график работ и выгрузка
отчёта для руководства (аналог файла «мотивация ОКТ»).

Расчёт зарплаты доступен только в разделе «Руководитель» (по паролю).
"""

import datetime as dt
import calendar
import os
import sqlite3
from io import BytesIO

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from prototyping.parse_and_aggregate import process_file

DB_PATH = "motivation.db"

MONTHS_SHORT = ["янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек"]
MONTHS_FULL = [
    "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
    "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь",
]

TYPE_LABELS = {"STI": "СТИ", "TDK": "ТДК"}

# Виды работ для графика (код, подпись)
ACTIVITIES = [
    ("STI", "Отгр СТИ + веб отправка"),
    ("TDK", "Отгр ТДК + веб отправка"),
    ("NTIN", "НТИН"),
    ("ACC_CLIENT", "Счет транзит + веб страница"),
    ("PKCB", "ПкЦБ транзит"),
    ("WEB", "Веб: локация, прибытие, расценка"),
    ("RB", "Разр РБ"),
    ("KZ", "Разреш КЗ"),
]
ACT_LABEL = dict(ACTIVITIES)

ACCOUNT_KINDS = {
    "client": "Счет КЗ под клиента (шт)",
    "pkcb": "ПкЦБ под клиента (шт)",
    "topup": "Счет на пополнение (строк)",
}

DEFAULT_CURATORS = [
    ("Саша", 0.0),
    ("Ксюша", 0.0),
]



# ----------------------------------------------------------------------------
# База данных
# ----------------------------------------------------------------------------
def connect():
    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL")
    return conn


def init_db():
    conn = connect()
    c = conn.cursor()
    c.executescript(
        """
        CREATE TABLE IF NOT EXISTS shipments (
            id INTEGER PRIMARY KEY,
            file TEXT, date TEXT, curator TEXT, type TEXT, value REAL
        );
        CREATE TABLE IF NOT EXISTS activities (
            date TEXT, curator TEXT, code TEXT, done INTEGER,
            PRIMARY KEY (date, curator, code)
        );
        CREATE TABLE IF NOT EXISTS ntin (
            date TEXT, curator TEXT, qty REAL, files_count REAL, note TEXT
        );
        CREATE TABLE IF NOT EXISTS accounts (
            date TEXT, curator TEXT, kind TEXT, qty REAL, note TEXT
        );
        CREATE TABLE IF NOT EXISTS permits_rb (
            date_issued TEXT, folder TEXT, docs REAL, rows_qty REAL,
            date_received TEXT, curator TEXT, note TEXT
        );
        CREATE TABLE IF NOT EXISTS permits_kz (
            stio_tdk TEXT, folder TEXT, responsible TEXT, status TEXT,
            date_prep TEXT, rows_qty REAL, task2 TEXT, date_submit TEXT,
            responsible2 TEXT, status2 TEXT, conclusion TEXT
        );
        CREATE TABLE IF NOT EXISTS tasks (
            date TEXT, task TEXT, department TEXT, counterparty TEXT
        );
        CREATE TABLE IF NOT EXISTS curators (
            name TEXT PRIMARY KEY, oklad REAL, rate_row REAL, rate_ntin REAL,
            rate_client REAL, rate_topup REAL, tax REAL, active INTEGER
        );
        """
    )
    conn.commit()

    # начальные кураторы и ставки
    count = conn.execute("SELECT COUNT(*) FROM curators").fetchone()[0]
    if count == 0:
        for name, oklad in DEFAULT_CURATORS:
            conn.execute(
                "INSERT INTO curators (name, oklad, rate_row, rate_ntin, rate_client, rate_topup, tax, active)"
                " VALUES (?, ?, 0, 0, 0, 0, 0, 1)",
                (name, oklad),
            )
        conn.commit()
    conn.close()


def read_df(sql, params=()):
    conn = connect()
    try:
        return pd.read_sql_query(sql, conn, params=params)
    finally:
        conn.close()


def run(sql, params=()):
    conn = connect()
    try:
        conn.execute(sql, params)
        conn.commit()
    finally:
        conn.close()


def run_many(sql, rows):
    if not rows:
        return
    conn = connect()
    try:
        conn.executemany(sql, rows)
        conn.commit()
    finally:
        conn.close()


def replace_period(table, date_col, ym, df, columns, curator_col=None, curators=None):
    """Удаляет записи выбранного месяца и вставляет новые (ISO-даты).

    Если задан curator_col и список curators — заменяются строки только этих кураторов.
    """
    conn = connect()
    try:
        if curator_col and curators:
            marks = ",".join("?" for _ in curators)
            ids = [
                row[0]
                for row in conn.execute(
                    f"SELECT rowid, {date_col}, {curator_col} FROM {table}"
                ).fetchall()
                if str(row[1] or "")[:7] == ym and row[2] in curators
            ]
        else:
            ids = [
                row[0]
                for row in conn.execute(f"SELECT rowid, {date_col} FROM {table}").fetchall()
                if str(row[1] or "")[:7] == ym
            ]
        for rid in ids:
            conn.execute(f"DELETE FROM {table} WHERE rowid = ?", (rid,))
        placeholders = ", ".join("?" for _ in columns)
        conn.executemany(
            f"INSERT INTO {table} ({', '.join(columns)}) VALUES ({placeholders})",
            [tuple(r) for r in df[columns].itertuples(index=False, name=None)],
        )
        conn.commit()
    finally:
        conn.close()


# ----------------------------------------------------------------------------
# Даты
# ----------------------------------------------------------------------------
def norm_date(value):
    """Приводит дату к ISO 'YYYY-MM-DD' (или None)."""
    if value is None or value == "":
        return None
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(value, (dt.datetime, dt.date)):
        return pd.Timestamp(value).strftime("%Y-%m-%d")
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y", "%d/%m/%Y"):
        try:
            return dt.datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def month_of(value):
    iso = norm_date(value)
    return iso[:7] if iso else None


def fmt_date(value):
    iso = norm_date(value)
    if not iso:
        return ""
    return dt.datetime.strptime(iso, "%Y-%m-%d").strftime("%d.%m.%Y")


def month_bounds(year, month):
    first = dt.date(year, month, 1)
    last = dt.date(year + (month == 12), month % 12 + 1, 1) - dt.timedelta(days=1)
    return first, last


# ----------------------------------------------------------------------------
# Загрузка отгрузочных документов
# ----------------------------------------------------------------------------
def file_already_loaded(file_name):
    return read_df("SELECT COUNT(*) AS n FROM shipments WHERE file = ?", (file_name,)).iloc[0]["n"] > 0


def save_shipment(rec):
    missing = []
    if not norm_date(rec.get("date")):
        missing.append("дата")
    if not rec.get("curator"):
        missing.append("куратор")
    run(
        "INSERT INTO shipments (file, date, curator, type, value) VALUES (?, ?, ?, ?, ?)",
        (
            rec.get("file"),
            rec.get("date"),
            rec.get("curator"),
            rec.get("type"),
            float(rec.get("value_col7_itogo") or 0),
        ),
    )
    return missing


# ----------------------------------------------------------------------------
# Расчёт показателей
# ----------------------------------------------------------------------------
def shipments_by_month(year):
    df = read_df("SELECT * FROM shipments")
    if df.empty:
        return df
    df["month"] = df["date"].apply(month_of)
    df["value"] = pd.to_numeric(df["value"], errors="coerce").fillna(0)
    return df


def statistics_table(year):
    """Сводная таблица: показатели × месяцы года."""
    df = shipments_by_month(year)
    ntin = read_df("SELECT * FROM ntin")
    acc = read_df("SELECT * FROM accounts")
    rb = read_df("SELECT * FROM permits_rb")
    kz = read_df("SELECT * FROM permits_kz")

    for frame, field in ((ntin, "date"), (acc, "date"), (rb, "date_issued"), (kz, "date_prep")):
        if not frame.empty:
            frame["month"] = frame[field].apply(month_of)

    months = [f"{year}-{m:02d}" for m in range(1, 13)]
    rows = []

    def add(label, values):
        rows.append({"Показатель": label, **{MONTHS_SHORT[i]: values.get(months[i], 0) for i in range(12)}})

    def ship_values(kind, metric):
        out = {}
        if not df.empty:
            sub = df[(df["type"] == kind) & (df["month"].astype(str).str[:4] == str(year))]
            for m, group in sub.groupby("month"):
                if metric == "rows":
                    out[m] = float(group["value"].sum())
                elif metric == "docs":
                    out[m] = int(len(group))
                else:  # каждый файл — отдельная отгрузка
                    out[m] = int(len(group))
        return out

    add("СТИ — строки", ship_values("STI", "rows"))
    add("СТИ — документы", ship_values("STI", "docs"))
    add("СТИ — отгрузки", ship_values("STI", "shipments"))
    add("ТДК — строки", ship_values("TDK", "rows"))
    add("ТДК — документы", ship_values("TDK", "docs"))
    add("ТДК — отгрузки", ship_values("TDK", "shipments"))

    for kind, label in ACCOUNT_KINDS.items():
        values = {}
        if not acc.empty:
            sub = acc[acc["kind"] == kind]
            for m, group in sub.groupby("month"):
                values[m] = float(pd.to_numeric(group["qty"], errors="coerce").fillna(0).sum())
        add(label, values)

    rb_docs, rb_rows = {}, {}
    if not rb.empty:
        for m, group in rb.groupby("month"):
            rb_docs[m] = float(pd.to_numeric(group["docs"], errors="coerce").fillna(0).sum())
            rb_rows[m] = float(pd.to_numeric(group["rows_qty"], errors="coerce").fillna(0).sum())
    add("Разрешение РБ — документы", rb_docs)
    add("Разрешение РБ — строки", rb_rows)

    kz_count = {}
    if not kz.empty:
        for m, group in kz.groupby("month"):
            kz_count[m] = int(len(group))
    add("Разрешение КЗ — шт", kz_count)

    ntin_qty, ntin_files = {}, {}
    if not ntin.empty:
        for m, group in ntin.groupby("month"):
            ntin_qty[m] = float(pd.to_numeric(group["qty"], errors="coerce").fillna(0).sum())
            ntin_files[m] = float(pd.to_numeric(group["files_count"], errors="coerce").fillna(0).sum())
    add("НТИН — шт", ntin_qty)
    add("НТИН — файлов загружено", ntin_files)

    return pd.DataFrame(rows)


def period_metrics(curator, year, month):
    """Показатели куратора за месяц (для личного кабинета и для расчёта)."""
    ym = f"{year}-{month:02d}"
    ship = read_df("SELECT * FROM shipments WHERE curator = ?", (curator,))
    if ship.empty:
        sti = tdk = 0.0
        sti_docs = tdk_docs = 0
    else:
        ship["month"] = ship["date"].apply(month_of)
        ship["value"] = pd.to_numeric(ship["value"], errors="coerce").fillna(0)
        sub = ship[ship["month"] == ym]
        sti = float(sub[sub["type"] == "STI"]["value"].sum())
        tdk = float(sub[sub["type"] == "TDK"]["value"].sum())
        sti_docs = int(len(sub[sub["type"] == "STI"]))
        tdk_docs = int(len(sub[sub["type"] == "TDK"]))

    ntin = read_df("SELECT * FROM ntin WHERE curator = ?", (curator,))
    ntin_qty = ntin_files = 0.0
    if not ntin.empty:
        ntin["month"] = ntin["date"].apply(month_of)
        sub = ntin[ntin["month"] == ym]
        ntin_qty = float(pd.to_numeric(sub["qty"], errors="coerce").fillna(0).sum())
        ntin_files = float(pd.to_numeric(sub["files_count"], errors="coerce").fillna(0).sum())

    acc = read_df("SELECT * FROM accounts WHERE curator = ?", (curator,))
    acc_values = {"client": 0.0, "pkcb": 0.0, "topup": 0.0}
    if not acc.empty:
        acc["month"] = acc["date"].apply(month_of)
        sub = acc[acc["month"] == ym]
        for kind in acc_values:
            acc_values[kind] = float(
                pd.to_numeric(sub[sub["kind"] == kind]["qty"], errors="coerce").fillna(0).sum()
            )

    rb = read_df("SELECT * FROM permits_rb WHERE curator = ?", (curator,))
    rb_rows = rb_docs = 0.0
    if not rb.empty:
        rb["month"] = rb["date_issued"].apply(month_of)
        sub = rb[rb["month"] == ym]
        rb_rows = float(pd.to_numeric(sub["rows_qty"], errors="coerce").fillna(0).sum())
        rb_docs = float(pd.to_numeric(sub["docs"], errors="coerce").fillna(0).sum())

    kz = read_df("SELECT * FROM permits_kz WHERE responsible = ?", (curator,))
    kz_count = 0
    if not kz.empty:
        kz["month"] = kz["date_prep"].apply(month_of)
        kz_count = int(len(kz[kz["month"] == ym]))

    return {
        "sti_rows": sti,
        "tdk_rows": tdk,
        "sti_docs": sti_docs,
        "tdk_docs": tdk_docs,
        "ntin_qty": ntin_qty,
        "ntin_files": ntin_files,
        "acc_client": acc_values["client"],
        "acc_pkcb": acc_values["pkcb"],
        "acc_topup": acc_values["topup"],
        "rb_docs": rb_docs,
        "rb_rows": rb_rows,
        "kz_count": kz_count,
    }


def salary_table(year, month):
    curators = read_df("SELECT * FROM curators WHERE active = 1 ORDER BY name")
    rows = []
    for _, c in curators.iterrows():
        m = period_metrics(c["name"], year, month)
        premium1 = (m["sti_rows"] + m["tdk_rows"]) * float(c["rate_row"] or 0)
        premium2 = (
            m["ntin_qty"] * float(c["rate_ntin"] or 0)
            + m["acc_client"] * float(c["rate_client"] or 0)
            + m["acc_topup"] * float(c["rate_topup"] or 0)
        )
        accrued = float(c["oklad"] or 0) + premium1 + premium2
        tax = float(c["tax"] or 0)
        rows.append(
            {
                "Куратор": c["name"],
                "Оклад": float(c["oklad"] or 0),
                "Строк СТИ": m["sti_rows"],
                "Строк ТДК": m["tdk_rows"],
                "Премия 1 (строки)": round(premium1, 2),
                "НТИН, шт": m["ntin_qty"],
                "Счета клиентов": m["acc_client"],
                "Счета пополнения": m["acc_topup"],
                "Премия 2": round(premium2, 2),
                "Начислено": round(accrued, 2),
                f"На руки (-{int(tax * 100)}%)": round(accrued * (1 - tax), 2),
            }
        )
    return pd.DataFrame(rows)


# ----------------------------------------------------------------------------
# Excel-отчёт
# ----------------------------------------------------------------------------
def _style_sheet(ws, header_rows=(1,), freeze="A2", widths=None):
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for cell in ws[1]:
        if cell.value is not None:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="305496")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.border = border
            if isinstance(cell.value, str) and len(cell.value) > 40:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    if freeze:
        ws.freeze_panes = freeze
    if widths:
        for idx, width in widths.items():
            ws.column_dimensions[get_column_letter(idx)].width = width


def _auto_width(ws, min_w=10, max_w=42):
    for col in range(1, ws.max_column + 1):
        longest = 0
        for row in range(1, min(ws.max_row, 200) + 1):
            value = ws.cell(row=row, column=col).value
            if value is not None:
                longest = max(longest, len(str(value)))
        ws.column_dimensions[get_column_letter(col)].width = max(min_w, min(max_w, longest + 2))


def schedule_frame(year, month):
    """Сетка графика: строки — даты × кураторы, столбцы — виды работ."""
    first, last = month_bounds(year, month)
    curators = read_df("SELECT name FROM curators WHERE active = 1 ORDER BY name")["name"].tolist()
    saved = read_df("SELECT * FROM activities")
    if not saved.empty:
        saved["month"] = saved["date"].apply(month_of)
        saved = saved[saved["month"] == f"{year}-{month:02d}"]

    rows = []
    day = first
    while day <= last:
        for curator in curators:
            row = {"Дата": day.strftime("%d.%m"), "Куратор": curator, "_iso": day.strftime("%Y-%m-%d")}
            for code, label in ACTIVITIES:
                mask = (
                    (saved["date"] == row["_iso"])
                    & (saved["curator"] == curator)
                    & (saved["code"] == code)
                ) if not saved.empty else None
                row[label] = bool(mask.any() and int(saved.loc[mask, "done"].iloc[0]) == 1) if mask is not None else False
            rows.append(row)
        day += dt.timedelta(days=1)
    return pd.DataFrame(rows)


def schedule_weekly(frame, year, month):
    """Сводка графика по неделям: куратор × вид работ."""
    if frame.empty:
        return pd.DataFrame()
    work = frame.copy()
    work["Дата ISO"] = pd.to_datetime(work["_iso"])
    work["Неделя"] = work["Дата ISO"].dt.isocalendar().week.astype(int)
    labels = [label for _, label in ACTIVITIES]
    long = work.melt(
        id_vars=["Неделя", "Куратор"], value_vars=labels, var_name="Вид работ", value_name="Отметка"
    )
    long = long[long["Отметка"]]
    if long.empty:
        return pd.DataFrame()
    pivot = long.pivot_table(
        index=["Неделя", "Куратор"], columns="Вид работ", values="Отметка", aggfunc="count", fill_value=0
    ).reset_index()
    pivot = pivot.rename(columns={"Неделя": "Неделя (ISO)"})
    return pivot


def schedule_pivot_blocks(year, month):
    """Блоки для Excel: куратор → таблица (виды работ × дни)."""
    frame = schedule_frame(year, month)
    if frame.empty:
        return []
    labels = [label for _, label in ACTIVITIES]
    blocks = []
    for curator in frame["Куратор"].unique():
        sub = frame[frame["Куратор"] == curator]
        days = sorted(sub["Дата"].unique(), key=lambda d: int(d.split(".")[0]))
        table = pd.DataFrame(index=labels, columns=days, data="")
        for _, row in sub.iterrows():
            for label in labels:
                if row[label]:
                    table.loc[label, row["Дата"]] = "✓"
        table = table.reset_index().rename(columns={"index": "Вид работ"})
        blocks.append((curator, table))
    return blocks


def db_bytes():
    """Слепок базы для резервной копии (с контрольной точкой WAL)."""
    conn = connect()
    try:
        conn.execute("PRAGMA wal_checkpoint(FULL)")
    finally:
        conn.close()
    with open(DB_PATH, "rb") as fh:
        return fh.read()


def restore_db(data):
    with open(DB_PATH, "wb") as fh:
        fh.write(data)


def build_report(year, month, include_salary=False):
    out = BytesIO()
    ym = f"{year}-{month:02d}"
    stats = statistics_table(year)
    sched = schedule_frame(year, month)
    weekly = schedule_weekly(sched, year, month)

    ship = read_df("SELECT * FROM shipments")
    if not ship.empty:
        ship["month"] = ship["date"].apply(month_of)
        ship["Тип"] = ship["type"].map(TYPE_LABELS).fillna(ship["type"])
        ship["Дата"] = ship["date"].apply(fmt_date)
        ship = ship.rename(columns={"curator": "Куратор", "value": "Строк (колонка 7)", "file": "Файл"})
    ntin = read_df("SELECT * FROM ntin")
    if not ntin.empty:
        ntin["Дата"] = ntin["date"].apply(fmt_date)
        ntin = ntin.rename(columns={"curator": "Куратор", "qty": "НТИН, шт", "files_count": "Файлов загружено", "note": "Примечание"})
    acc = read_df("SELECT * FROM accounts")
    if not acc.empty:
        acc["Дата"] = acc["date"].apply(fmt_date)
        acc["Вид"] = acc["kind"].map(ACCOUNT_KINDS).fillna(acc["kind"])
        acc = acc.rename(columns={"curator": "Куратор", "qty": "Количество", "note": "Примечание"})
    rb = read_df("SELECT * FROM permits_rb")
    if not rb.empty:
        rb["Дата оформления"] = rb["date_issued"].apply(fmt_date)
        rb["Дата получения"] = rb["date_received"].apply(fmt_date)
        rb = rb.rename(columns={"folder": "Папка", "docs": "Док-в", "rows_qty": "Строк", "curator": "Куратор", "note": "Примечание"})
    kz = read_df("SELECT * FROM permits_kz")
    if not kz.empty:
        kz["Дата подготовки"] = kz["date_prep"].apply(fmt_date)
        kz["Дата подачи"] = kz["date_submit"].apply(fmt_date)
        kz = kz.rename(
            columns={
                "stio_tdk": "СТИО/ТДК", "folder": "Папка", "responsible": "Ответственный",
                "status": "Статус", "rows_qty": "Кол-во строк", "task2": "Задача 2",
                "responsible2": "Ответственный 2", "status2": "Статус 2", "conclusion": "Заключение",
            }
        )
    tasks = read_df("SELECT * FROM tasks")
    if not tasks.empty:
        tasks["Дата"] = tasks["date"].apply(fmt_date)
        tasks = tasks.rename(columns={"task": "Задача", "department": "Отдел", "counterparty": "Контрагент"})

    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        stats.to_excel(writer, sheet_name="Статистика", index=False)

        sheet_name = f"График {MONTHS_FULL[month-1].upper()}"
        blocks = schedule_pivot_blocks(year, month)
        if not blocks:
            pd.DataFrame({"График": ["нет данных за период"]}).to_excel(writer, sheet_name=sheet_name, index=False, startrow=1)
        else:
            row_ptr = 1
            for curator, table in blocks:
                pd.DataFrame([[curator]]).to_excel(
                    writer, sheet_name=sheet_name, index=False, header=False, startrow=row_ptr - 1
                )
                table.to_excel(writer, sheet_name=sheet_name, index=False, startrow=row_ptr)
                row_ptr += len(table) + 4

        if not weekly.empty:
            weekly.to_excel(writer, sheet_name=sheet_name, index=False, startrow=row_ptr + 1)

        if not ship.empty:
            cols = ["Дата", "Тип", "Куратор", "Строк (колонка 7)", "Файл"]
            if "Папка №" in ship.columns:
                cols.append("Папка №")
            ship[[c for c in cols if c in ship.columns]].to_excel(writer, sheet_name="Отгрузки", index=False)
        if not ntin.empty:
            ntin[["Дата", "Куратор", "НТИН, шт", "Файлов загружено", "Примечание"]].to_excel(
                writer, sheet_name="НТИН", index=False
            )
        if not acc.empty:
            acc[["Дата", "Куратор", "Вид", "Количество", "Примечание"]].to_excel(
                writer, sheet_name="Счета", index=False
            )
        if not rb.empty:
            rb[["Дата оформления", "Папка", "Док-в", "Строк", "Дата получения", "Куратор", "Примечание"]].to_excel(
                writer, sheet_name="Разрешения РБ", index=False
            )
        if not kz.empty:
            kzcols = [
                "СТИО/ТДК", "Папка", "Ответственный", "Статус", "Дата подготовки", "Кол-во строк",
                "Задача 2", "Дата подачи", "Ответственный 2", "Статус 2", "Заключение",
            ]
            kz[kzcols].to_excel(writer, sheet_name="Разрешения КЗ", index=False)
        if not tasks.empty:
            tasks[["Дата", "Задача", "Отдел", "Контрагент"]].to_excel(writer, sheet_name="Задачи руководителя", index=False)

        if include_salary:
            salary_table(year, month).to_excel(writer, sheet_name="ЗП", index=False)

    out.seek(0)
    data = out.read()

    # оформление
    wb = __import__("openpyxl").load_workbook(BytesIO(data))
    for ws in wb.worksheets:
        _style_sheet(ws)
        _auto_width(ws)
        if ws.title == "Статистика":
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=2, max_col=13):
                for cell in row:
                    cell.alignment = Alignment(horizontal="right")
    result = BytesIO()
    wb.save(result)
    result.seek(0)
    return result.read()


# ----------------------------------------------------------------------------
# Интерфейс
# ----------------------------------------------------------------------------
def main():
    st.set_page_config(page_title="Мотивация отдела", page_icon="📊", layout="wide")
    init_db()
    os.makedirs("uploads", exist_ok=True)

    today = dt.date.today()
    curators = read_df("SELECT name FROM curators WHERE active = 1 ORDER BY name")["name"].tolist()

    with st.sidebar:
        st.header("Период отчёта")
        years = list(range(today.year - 1, today.year + 2))
        year = st.selectbox("Год", years, index=years.index(today.year))
        month = st.selectbox("Месяц", range(1, 13), index=today.month - 1, format_func=lambda m: MONTHS_FULL[m - 1])
        st.divider()
        role = st.radio("Раздел", ["Сотрудник", "Руководитель"])
        password_ok = True
        if role == "Руководитель":
            pwd = st.text_input("Пароль руководителя", type="password")
            try:
                expected = st.secrets.get("admin_password")
            except Exception:  # noqa: BLE001
                expected = None
            password_ok = bool(expected and pwd and pwd == expected)
            if not expected:
                st.warning("Пароль руководителя не настроен в секретах приложения.")
            if pwd and not password_ok:
                st.error("Неверный пароль")
        if role == "Сотрудник":
            me = st.selectbox("Кто вы", curators if curators else ["—"])

    st.title("Мотивация отдела")
    st.caption(f"Период: {MONTHS_FULL[month - 1]} {year}")

    is_admin = role == "Руководитель" and password_ok
    scope = curators if is_admin else ([me] if role == "Сотрудник" else [])

    tabs = st.tabs(
        ["Загрузка отгрузок", "График работ", "Показатели", "Сводка", "Выгрузка для руководства", "Архив: просмотр", "Задачи руководителя"]
    )

    # ---------------- Загрузка отгрузочных документов ----------------
    with tabs[0]:
        st.subheader("Отгрузочные документы (СТИ и ТДК)")
        st.caption(
            "Загрузите файл — из названия определится дата, куратор и тип (ТДК/СТИ). "
            "Значение берётся из строки «Итого» в 7-й колонке."
        )
        uploaded = st.file_uploader("Файлы Excel (.xlsx)", accept_multiple_files=True, type=["xlsx"])
        override = st.text_input("Куратор (если нужно заменить имя из файла)")
        if uploaded:
            for up in uploaded:
                path = os.path.join("uploads", up.name)
                with open(path, "wb") as fh:
                    fh.write(up.getbuffer())
                if file_already_loaded(up.name):
                    st.warning(f"«{up.name}» уже загружался — запись добавлена повторно.")
                try:
                    rec = process_file(path)
                except Exception as exc:  # noqa: BLE001
                    st.error(f"Не удалось обработать «{up.name}»: {exc}")
                    continue
                if override.strip():
                    rec["curator"] = override.strip()
                missing = save_shipment(rec)
                if missing:
                    st.warning(f"Не определены: {', '.join(missing)}. Проверьте название файла.")
                st.success(f"«{rec['file']}» добавлен.")
                st.write(
                    {
                        "Дата": rec.get("date"),
                        "Куратор": rec.get("curator"),
                        "Тип": TYPE_LABELS.get(rec.get("type"), rec.get("type")),
                        "Строк (колонка 7)": rec.get("value_col7_itogo"),
                    }
                )

        ship = read_df("SELECT * FROM shipments ORDER BY id DESC")
        if not ship.empty:
            view = ship.copy()
            view["type"] = view["type"].map(TYPE_LABELS).fillna(view["type"])
            view["date"] = view["date"].apply(fmt_date)
            view = view.rename(columns={"file": "Файл", "date": "Дата", "curator": "Куратор", "type": "Тип", "value": "Строк"})
            st.dataframe(view[["Дата", "Куратор", "Тип", "Строк", "Файл"]], width="stretch", hide_index=True)

    # ---------------- График работ ----------------
    with tabs[1]:
        st.subheader("График работ на месяц")
        st.caption("Выберите неделю: строки — виды работ, столбцы — дни и сотрудники. Отметки сохраняются только для выбранной недели.")
        if not curators:
            st.info("Нет активных кураторов — добавьте их в разделе «Руководитель».")
        else:
            picked = st.multiselect(
                "Показать кураторов",
                curators if is_admin else scope,
                default=curators if is_admin else scope,
            )
            frame = schedule_frame(year, month)
            weeks = [week for week in calendar.Calendar(firstweekday=0).monthdatescalendar(year, month)]
            week_index = st.selectbox(
                "Неделя", range(len(weeks)),
                format_func=lambda i: f"{weeks[i][0]:%d.%m} — {weeks[i][-1]:%d.%m}",
                key=f"week_{year}_{month}",
            )
            dates = [d for d in weeks[week_index] if d.month == month]
            view = frame[(frame["Куратор"].isin(picked)) & (frame["_iso"].isin([d.isoformat() for d in dates]))]
            if view.empty:
                st.info("Нет строк для отображения.")
            else:
                columns = {}
                for _, row in view.iterrows():
                    title = f"{row['Дата']} · {row['Куратор']}"
                    columns[title] = [bool(row[label]) for _, label in ACTIVITIES]
                grid = pd.DataFrame({"Вид работ": [label for _, label in ACTIVITIES], **columns})
                editor = st.data_editor(
                    grid,
                    hide_index=True,
                    width="stretch",
                    disabled=["Вид работ"],
                    key=f"sched_calendar_{year}_{month}_{week_index}_{'_'.join(picked)}",
                )
                if st.button("Сохранить неделю", type="primary"):
                    records = []
                    for _, row in view.iterrows():
                        title = f"{row['Дата']} · {row['Куратор']}"
                        for idx, (code, _) in enumerate(ACTIVITIES):
                            records.append((row["_iso"], row["Куратор"], code, int(editor.iloc[idx][title])))
                    conn = connect()
                    try:
                        conn.executemany(
                            "INSERT INTO activities (date, curator, code, done) VALUES (?, ?, ?, ?) "
                            "ON CONFLICT(date, curator, code) DO UPDATE SET done=excluded.done", records
                        )
                        conn.commit()
                    finally:
                        conn.close()
                    st.success("График сохранён.")

            weekly = schedule_weekly(schedule_frame(year, month), year, month)
            if not is_admin and not weekly.empty:
                weekly = weekly[weekly["Куратор"].isin(scope)]
            if not weekly.empty:
                st.markdown("**Итоги по неделям**")
                st.dataframe(weekly, width="stretch", hide_index=True)

    # ---------------- Показатели ----------------
    with tabs[2]:
        st.subheader("Показатели за месяц")
        if not is_admin:
            st.caption(f"Раздел показывает и принимает данные только по куратору: {', '.join(scope) or '—'}.")
        ym_start, ym_end = month_bounds(year, month)
        ym = f"{year}-{month:02d}"

        def month_slice(df, field, curator_col=None):
            if df.empty:
                return df
            df = df.copy()
            df["_m"] = df[field].apply(month_of)
            df = df[df["_m"] == ym].drop(columns=["_m"])
            if curator_col and not is_admin and scope:
                df = df[df[curator_col].isin(scope)]
            return df

        st.markdown("#### НТИН")
        ntin = month_slice(read_df("SELECT * FROM ntin"), "date", curator_col="curator")
        ntin_edit = ntin[["date", "curator", "qty", "files_count", "note"]].rename(
            columns={"date": "Дата", "curator": "Куратор", "qty": "НТИН, шт", "files_count": "Файлов", "note": "Примечание"}
        )
        if ntin_edit.empty:
            ntin_edit = pd.DataFrame(columns=["Дата", "Куратор", "НТИН, шт", "Файлов", "Примечание"])
        ntin_edit["Дата"] = ntin_edit["Дата"].apply(fmt_date)
        edited = st.data_editor(
            ntin_edit,
            num_rows="dynamic",
            width="stretch",
            hide_index=True,
            column_config={
                "Куратор": st.column_config.SelectboxColumn("Куратор", options=curators if is_admin else scope),
                "НТИН, шт": st.column_config.NumberColumn(min_value=0, step=1),
                "Файлов": st.column_config.NumberColumn(min_value=0, step=1),
            },
            key=f"ntin_{year}_{month}",
        )
        if st.button("Сохранить НТИН"):
            rows = []
            for _, r in edited.iterrows():
                iso = norm_date(r["Дата"])
                if not iso or not r["Куратор"]:
                    continue
                rows.append((iso, r["Куратор"], r["НТИН, шт"] or 0, r["Файлов"] or 0, r["Примечание"]))
            replace_period(
                "ntin", "date", ym,
                pd.DataFrame(rows, columns=["date", "curator", "qty", "files_count", "note"]),
                ["date", "curator", "qty", "files_count", "note"],
                curator_col="curator", curators=None if is_admin else scope,
            )
            st.success("НТИН сохранён.")

        st.divider()
        st.markdown("#### Счета")
        acc = month_slice(read_df("SELECT * FROM accounts"), "date", curator_col="curator")
        acc_edit = acc[["date", "curator", "kind", "qty", "note"]].rename(
            columns={"date": "Дата", "curator": "Куратор", "kind": "Вид", "qty": "Количество", "note": "Примечание"}
        )
        if acc_edit.empty:
            acc_edit = pd.DataFrame(columns=["Дата", "Куратор", "Вид", "Количество", "Примечание"])
        acc_edit["Дата"] = acc_edit["Дата"].apply(fmt_date)
        acc_edit["Вид"] = acc_edit["Вид"].map(ACCOUNT_KINDS).fillna(acc_edit["Вид"])
        edited_acc = st.data_editor(
            acc_edit,
            num_rows="dynamic",
            width="stretch",
            hide_index=True,
            column_config={
                "Куратор": st.column_config.SelectboxColumn("Куратор", options=curators if is_admin else scope),
                "Вид": st.column_config.SelectboxColumn("Вид", options=list(ACCOUNT_KINDS.values())),
                "Количество": st.column_config.NumberColumn(min_value=0, step=1),
            },
            key=f"acc_{year}_{month}",
        )
        if st.button("Сохранить счета"):
            reverse = {v: k for k, v in ACCOUNT_KINDS.items()}
            rows = []
            for _, r in edited_acc.iterrows():
                iso = norm_date(r["Дата"])
                if not iso or not r["Куратор"]:
                    continue
                rows.append((iso, r["Куратор"], reverse.get(r["Вид"], r["Вид"]), r["Количество"] or 0, r["Примечание"]))
            replace_period(
                "accounts", "date", ym,
                pd.DataFrame(rows, columns=["date", "curator", "kind", "qty", "note"]),
                ["date", "curator", "kind", "qty", "note"],
                curator_col="curator", curators=None if is_admin else scope,
            )
            st.success("Счета сохранены.")

        st.divider()
        st.markdown("#### Разрешения РБ")
        rb = month_slice(read_df("SELECT * FROM permits_rb"), "date_issued", curator_col="curator")
        rb_edit = rb[["date_issued", "folder", "docs", "rows_qty", "date_received", "curator", "note"]].rename(
            columns={
                "date_issued": "Дата оформления", "folder": "Папка", "docs": "Док-в",
                "rows_qty": "Строк", "date_received": "Дата получения", "curator": "Куратор", "note": "Примечание",
            }
        )
        if rb_edit.empty:
            rb_edit = pd.DataFrame(columns=["Дата оформления", "Папка", "Док-в", "Строк", "Дата получения", "Куратор", "Примечание"])
        rb_edit["Дата оформления"] = rb_edit["Дата оформления"].apply(fmt_date)
        rb_edit["Дата получения"] = rb_edit["Дата получения"].apply(fmt_date)
        edited_rb = st.data_editor(
            rb_edit,
            num_rows="dynamic",
            width="stretch",
            hide_index=True,
            column_config={"Куратор": st.column_config.SelectboxColumn("Куратор", options=curators if is_admin else scope)},
            key=f"rb_{year}_{month}",
        )
        if st.button("Сохранить разрешения РБ"):
            rows = []
            for _, r in edited_rb.iterrows():
                iso = norm_date(r["Дата оформления"])
                if not iso:
                    continue
                rows.append(
                    (iso, r["Папка"], r["Док-в"] or 0, r["Строк"] or 0,
                     norm_date(r["Дата получения"]), r["Куратор"], r["Примечание"])
                )
            replace_period(
                "permits_rb", "date_issued", ym,
                pd.DataFrame(rows, columns=["date_issued", "folder", "docs", "rows_qty", "date_received", "curator", "note"]),
                ["date_issued", "folder", "docs", "rows_qty", "date_received", "curator", "note"],
                curator_col="curator", curators=None if is_admin else scope,
            )
            st.success("Разрешения РБ сохранены.")

        st.divider()
        st.markdown("#### Разрешения КЗ")
        kz = month_slice(read_df("SELECT * FROM permits_kz"), "date_prep", curator_col="responsible")
        kz_edit = kz[["stio_tdk", "folder", "responsible", "status", "date_prep", "rows_qty",
                       "task2", "date_submit", "responsible2", "status2", "conclusion"]].rename(
            columns={
                "stio_tdk": "СТИО/ТДК", "folder": "Папка", "responsible": "Ответственный",
                "status": "Статус", "date_prep": "Дата подготовки", "rows_qty": "Кол-во строк",
                "task2": "Задача 2", "date_submit": "Дата подачи", "responsible2": "Ответственный 2",
                "status2": "Статус 2", "conclusion": "Заключение",
            }
        )
        if kz_edit.empty:
            kz_edit = pd.DataFrame(columns=["СТИО/ТДК", "Папка", "Ответственный", "Статус", "Дата подготовки",
                                            "Кол-во строк", "Задача 2", "Дата подачи", "Ответственный 2",
                                            "Статус 2", "Заключение"])
        for column in ("Дата подготовки", "Дата подачи"):
            kz_edit[column] = kz_edit[column].apply(fmt_date)
        edited_kz = st.data_editor(
            kz_edit,
            num_rows="dynamic",
            width="stretch",
            hide_index=True,
            column_config={
                "СТИО/ТДК": st.column_config.SelectboxColumn("СТИО/ТДК", options=["СТИО", "ТДК"]),
                "Статус": st.column_config.SelectboxColumn("Статус", options=["Выполнено", "В работе", "Ожидание"]),
                "Статус 2": st.column_config.SelectboxColumn("Статус 2", options=["Выполнено", "В работе", "Ожидание"]),
            },
            key=f"kz_{year}_{month}",
        )
        if st.button("Сохранить разрешения КЗ"):
            rows = []
            for _, r in edited_kz.iterrows():
                iso = norm_date(r["Дата подготовки"])
                if not iso:
                    continue
                rows.append(
                    (r["СТИО/ТДК"], r["Папка"], r["Ответственный"], r["Статус"], iso,
                     r["Кол-во строк"] or 0, r["Задача 2"], norm_date(r["Дата подачи"]),
                     r["Ответственный 2"], r["Статус 2"], r["Заключение"])
                )
            replace_period(
                "permits_kz", "date_prep", ym,
                pd.DataFrame(rows, columns=["stio_tdk", "folder", "responsible", "status", "date_prep",
                                            "rows_qty", "task2", "date_submit", "responsible2",
                                            "status2", "conclusion"]),
                ["stio_tdk", "folder", "responsible", "status", "date_prep", "rows_qty",
                 "task2", "date_submit", "responsible2", "status2", "conclusion"],
                curator_col="responsible", curators=None if is_admin else scope,
            )
            st.success("Разрешения КЗ сохранены.")

    # ---------------- Сводка ----------------
    with tabs[3]:
        st.subheader("Сводка показателей")
        if role == "Сотрудник" and curators:
            m = period_metrics(me, year, month)
            cols = st.columns(4)
            cols[0].metric("Строк СТИ", f"{m['sti_rows']:.0f}")
            cols[1].metric("Строк ТДК", f"{m['tdk_rows']:.0f}")
            cols[2].metric("НТИН, шт", f"{m['ntin_qty']:.0f}")
            cols[3].metric("Разрешений РБ", f"{m['rb_docs']:.0f}")
            st.dataframe(
                pd.DataFrame(
                    [
                        ("Строк СТИ", m["sti_rows"]),
                        ("Документов СТИ", m["sti_docs"]),
                        ("Строк ТДК", m["tdk_rows"]),
                        ("Документов ТДК", m["tdk_docs"]),
                        ("НТИН, шт", m["ntin_qty"]),
                        ("Файлов НТИН загружено", m["ntin_files"]),
                        ("Счета КЗ под клиента", m["acc_client"]),
                        ("ПкЦБ под клиента", m["acc_pkcb"]),
                        ("Счета на пополнение (строк)", m["acc_topup"]),
                        ("Разрешения РБ, документов", m["rb_docs"]),
                        ("Разрешения РБ, строк", m["rb_rows"]),
                        ("Разрешения КЗ, шт", m["kz_count"]),
                    ],
                    columns=["Показатель", "Значение"],
                ),
                width="stretch",
                hide_index=True,
            )
            st.caption("Зарплата и премии в личном кабинете не отображаются.")
        elif not is_admin:
            st.warning("Сводка по всему отделу доступна в разделе «Руководитель» (пароль в боковой панели).")
        else:
            st.markdown("**Показатели по месяцам**")
            st.dataframe(statistics_table(year), width="stretch", hide_index=True)
            st.markdown("**График: итоги по неделям**")
            weekly = schedule_weekly(schedule_frame(year, month), year, month)
            if weekly.empty:
                st.info("Отметок на графике за этот месяц пока нет.")
            else:
                st.dataframe(weekly, width="stretch", hide_index=True)

    # Архив просматривается непосредственно из файла, без импорта в базу.
    with tabs[5]:
        st.subheader("Архив: предварительный просмотр")
        if not is_admin:
            st.warning("Просмотр архива предусмотрен для руководителя.")
        else:
            st.warning("Предварительный просмотр: данные не сохраняются в базу. Итоги, пустые даты и формулы требуют проверки перед импортом.")
            archive = st.file_uploader("Выберите исходную книгу Excel", type=["xlsx"], key="archive_preview")
            if archive:
                try:
                    from openpyxl import load_workbook
                    book = load_workbook(BytesIO(archive.getvalue()), data_only=True, read_only=True)
                    sheet_name = st.selectbox("Лист книги", book.sheetnames, key="archive_sheet")
                    sheet = book[sheet_name]
                    raw = list(sheet.iter_rows(values_only=True))
                    book.close()
                    max_cols = max((len(row) for row in raw), default=0)
                    if raw and max_cols:
                        from openpyxl.utils import get_column_letter
                        preview = pd.DataFrame(raw, columns=[get_column_letter(i) for i in range(1, max_cols + 1)])
                        preview = preview.dropna(how="all").dropna(axis=1, how="all")
                        st.caption("Показаны исходные строки листа, включая заголовки и итоги; формулы отображаются по сохранённому в Excel результату.")
                        if st.checkbox("Показать только строки с датой выбранного месяца", key="archive_month_filter"):
                            ym = f"{year}-{month:02d}"
                            mask = preview.apply(lambda row: any(month_of(value) == ym for value in row), axis=1)
                            preview = preview[mask]
                            st.caption("Фильтр ищет дату в любой ячейке строки. Строки без даты, заголовки и итоги могут быть скрыты; графики с объединёнными датами смотрите без фильтра.")
                        st.dataframe(preview.astype(str).replace("None", ""), hide_index=False, width="stretch")
                    else:
                        st.info("Лист пуст.")
                except Exception as exc:
                    st.error(f"Не удалось прочитать книгу: {exc}")

    with tabs[6]:
        st.subheader("Задачи руководителя")
        if not is_admin:
            st.warning("Раздел доступен при выборе роли руководителя и вводе пароля.")
        else:
            st.caption("Задачи за выбранный месяц. Этот прототип пока не обеспечивает полноценное разграничение доступа.")
            tasks = read_df("SELECT * FROM tasks WHERE substr(date, 1, 7) = ?", (f"{year}-{month:02d}",))
            task_edit = tasks.rename(columns={"date": "Дата", "task": "Задача", "department": "Отдел", "counterparty": "Контрагент"})
            task_edit["Дата"] = task_edit["Дата"].apply(fmt_date)
            edited_tasks = st.data_editor(task_edit, num_rows="dynamic", width="stretch", hide_index=True, key=f"leader_tasks_{year}_{month}")
            if st.button("Сохранить задачи руководителя"):
                rows = []
                invalid = False
                for _, r in edited_tasks.iterrows():
                    iso = norm_date(r["Дата"])
                    if not iso or iso[:7] != f"{year}-{month:02d}" or not str(r["Задача"] or "").strip():
                        invalid = True
                        break
                    rows.append((iso, r["Задача"], r["Отдел"], r["Контрагент"]))
                if invalid:
                    st.error("Укажите задачу и дату выбранного месяца для каждой строки; изменения не сохранены.")
                else:
                    replace_period("tasks", "date", f"{year}-{month:02d}", pd.DataFrame(rows, columns=["date", "task", "department", "counterparty"]), ["date", "task", "department", "counterparty"])
                    st.success("Задачи сохранены.")

    # ---------------- Выгрузка ----------------
    with tabs[4]:
        st.subheader("Отчёт для руководства")
        st.caption(
            "Excel-файл, повторяющий структуру «мотивация ОКТ»: статистика по месяцам, график работ, "
            "отгрузки, НТИН, счета, разрешения и задачи руководителя."
        )
        if role != "Руководитель" or not password_ok:
            st.warning("Выгрузка отчёта доступна в разделе «Руководитель» (пароль в боковой панели).")
        else:
            include_salary = st.checkbox("Включить лист «ЗП» (расчёт зарплаты)", value=True)
            data = build_report(year, month, include_salary=include_salary)
            st.download_button(
                "Скачать отчёт для руководства (.xlsx)",
                data=data,
                file_name=f"мотивация_{MONTHS_FULL[month-1]}_{year}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
            st.markdown("**Расчёт зарплаты за период**")
            st.dataframe(salary_table(year, month), width="stretch", hide_index=True)

            with st.expander("Резервная копия базы"):
                st.caption(
                    "На бесплатном тарифе Streamlit Cloud файлы могут сбрасываться при обновлении приложения. "
                    "Перед обновлением скачайте копию базы и при необходимости восстановите её."
                )
                st.download_button(
                    "Скачать базу (motivation.db)",
                    data=db_bytes(),
                    file_name="motivation.db",
                    mime="application/octet-stream",
                )
                uploaded_db = st.file_uploader("Восстановить базу из файла", type=["db"], key="db_restore")
                if uploaded_db is not None and st.button("Восстановить базу"):
                    restore_db(uploaded_db.getbuffer())
                    st.success("База восстановлена.")
                    st.rerun()

            with st.expander("Настройки расчёта (оклады и ставки)"):
                cur = read_df("SELECT * FROM curators ORDER BY name")
                cur_edit = cur.rename(
                    columns={
                        "name": "Куратор", "oklad": "Оклад", "rate_row": "За строку",
                        "rate_ntin": "НТИН за шт", "rate_client": "За счет клиента",
                        "rate_topup": "За строку пополнения", "tax": "Налог", "active": "Активен",
                    }
                )
                edited_cur = st.data_editor(
                    cur_edit[["Куратор", "Оклад", "За строку", "НТИН за шт", "За счет клиента",
                              "За строку пополнения", "Налог", "Активен"]],
                    num_rows="dynamic",
                    width="stretch",
                    hide_index=True,
                    column_config={
                        "Оклад": st.column_config.NumberColumn(min_value=0, step=10),
                        "За строку": st.column_config.NumberColumn(min_value=0, step=0.01, format="%.2f"),
                        "НТИН за шт": st.column_config.NumberColumn(min_value=0, step=0.01, format="%.2f"),
                        "За счет клиента": st.column_config.NumberColumn(min_value=0, step=0.01, format="%.2f"),
                        "За строку пополнения": st.column_config.NumberColumn(min_value=0, step=0.01, format="%.2f"),
                        "Налог": st.column_config.NumberColumn(min_value=0, max_value=1, step=0.01, format="%.2f"),
                        "Активен": st.column_config.CheckboxColumn(default=True),
                    },
                    key="curators_editor",
                )
                if st.button("Сохранить настройки"):
                    conn = connect()
                    try:
                        conn.execute("DELETE FROM curators")
                        for _, r in edited_cur.iterrows():
                            if not r["Куратор"]:
                                continue
                            conn.execute(
                                "INSERT INTO curators (name, oklad, rate_row, rate_ntin, rate_client, rate_topup, tax, active)"
                                " VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                                (
                                    str(r["Куратор"]).strip(),
                                    float(r["Оклад"] or 0),
                                    float(r["За строку"] or 0),
                                    float(r["НТИН за шт"] or 0),
                                    float(r["За счет клиента"] or 0),
                                    float(r["За строку пополнения"] or 0),
                                    float(r["Налог"] if r["Налог"] is not None else 0.14),
                                    1 if r["Активен"] else 0,
                                ),
                            )
                        conn.commit()
                    finally:
                        conn.close()
                    st.success("Настройки сохранены. Обновите страницу.")
                    st.rerun()


if __name__ == "__main__":
    main()
