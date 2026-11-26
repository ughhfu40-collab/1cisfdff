"""Локальная сверка операций Магазина на Kaspi.kz с данными 1С.
Работает только с файлами на диске: без кабинетов, банков и облака.

Запуск:
  python reconcile.py kaspi.xlsx 1c.xlsx --from 2026-11-01 --to 2026-11-25 \
      [--payout-days 3] [--out recon_report.xlsx] [--kaspi-sheet ИМЯ] [--1c-sheet ИМЯ]

ВНИМАНИЕ: шаблоны колонок (KASPI_COLUMNS, ONEC_COLUMNS) придуманы для демо.
Реальные выгрузки Kaspi и 1С НЕ проверялись: названия колонок и форматы
нужно сверить с бухгалтером.

Условие демо: деньги за заказ ожидаются через --payout-days (по умолчанию 3)
дня после получения заказа покупателем. Сам срок — допущение демо; привязка
к получению заказа взята из правила Kaspi:
https://guide.kaspi.kz/partner/ru/shop/returns/q1346
"""
import argparse
import os
import re
import sys
import warnings
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.exceptions import InvalidFileException

DEMO_PAYOUT_DAYS = 3
TOLERANCE = Decimal("1.00")  # ₸, допуск на округление (включительно)
CENT = Decimal("0.01")
KASPI_RULE_URL = "https://guide.kaspi.kz/partner/ru/shop/returns/q1346"

# Поддерживаемые шаблоны: внутреннее имя поля -> заголовок колонки (НЕ ПРОВЕРЕНО на реальных выгрузках).
KASPI_COLUMNS = {
    "store": "Магазин", "order": "Номер заказа", "date": "Дата заказа",
    "status": "Статус выдачи", "issued": "Дата выдачи", "type": "Тип",
    "amount": "Сумма, ₸", "fee": "Комиссия, ₸", "paid_date": "Дата зачисления",
    "paid": "Зачислено, ₸",
}
ONEC_COLUMNS = {
    "store": "Магазин", "order": "Номер заказа", "date": "Дата документа",
    "type": "Тип", "amount": "Выручка, ₸", "fee": "Комиссия в 1С, ₸",
    "paid_date": "Дата поступления на счёт", "paid": "Поступило, ₸",
}
FIELD_KIND = {"store": "id", "order": "id", "date": "date", "issued": "date",
              "paid_date": "date", "status": "text", "type": "text",
              "amount": "money", "fee": "money", "paid": "money"}
KASPI_TYPES = {"Продажа": "sale", "Возврат": "return"}
ONEC_TYPES = {"Реализация": "sale", "Возврат": "return"}
TYPE_LABEL = {"sale": "Продажа", "return": "Возврат"}

STATUS_ORDER = {"Уточнить": 0, "Проверить": 1, "Ожидание": 2, "Сходится": 3}
FILLS = {s: PatternFill("solid", fgColor=c) for s, c in
         {"Проверить": "F8D7DA", "Уточнить": "FFE5B4", "Ожидание": "FFF3CD", "Сходится": "D4EDDA"}.items()}

# Вид суммы под вопросом: суммы разных видов нельзя складывать в «потерянные деньги».
KIND_EXPECTED, KIND_UNCONFIRMED, KIND_FEE, KIND_RETURN, KIND_OTHER = \
    "expected", "unconfirmed", "fee", "return", "other"
MAX_DIGITS = 15  # Excel хранит не больше 15 значащих цифр числа


class InputError(Exception):
    """Ошибка входных данных, после которой отчёт строить нельзя.
    kind — вид ошибки для интерфейса, src — «Kaspi» или «1С», sheets — листы файла."""

    def __init__(self, message, kind="input", src=None, sheets=None, missing=None):
        super().__init__(message)
        self.kind, self.src, self.sheets, self.missing = kind, src, sheets, missing


@dataclass
class Row:
    src: str          # "Kaspi" или "1С"
    file: str
    sheet: str
    rownum: int       # номер строки в Excel
    data: dict
    errors: list = field(default_factory=list)

    @property
    def ref(self):
        return f"{self.src} стр. {self.rownum}"


@dataclass
class Issue:
    status: str
    reason: str
    kind: str = KIND_OTHER
    amount: Decimal = Decimal(0)
    detail: str = ""


@dataclass
class Item:
    store: str
    order: str
    op: str                    # sale / return / ? (неизвестно)
    k: list = field(default_factory=list)
    c: list = field(default_factory=list)
    issues: list = field(default_factory=list)
    status: str = "Сходится"
    kaspi_status: str = "—"

    @property
    def amount(self):
        return sum((i.amount for i in self.issues), Decimal(0))

    @property
    def rows_k(self):
        return ", ".join(str(n) for n in sorted(r.rownum for r in self.k)) or "—"

    @property
    def rows_c(self):
        return ", ".join(str(n) for n in sorted(r.rownum for r in self.c)) or "—"


# ---------------------------------------------------------------- парсинг ячеек

_MONEY_TEXT = re.compile(r"^-?\d+(?:[.,]\d{1,2})?$")
_DATE_FORMATS = ("%Y-%m-%d", "%d.%m.%Y")


def fmt_money(v):
    if v is None:
        return "пусто"
    s = f"{v:,.2f}".replace(",", " ").replace(".", ",")
    return s[:-3] if s.endswith(",00") else s


def _to_money(dec, raw, from_float=False):
    """Проверяет длину ДО округления до тиынов: иначе quantize падает на длинных числах."""
    if not dec.is_finite():
        raise ValueError(f"не число: {raw!r}")
    int_digits = dec.adjusted() + 1 if dec != 0 else 1
    total = len(dec.as_tuple().digits)
    if int_digits > MAX_DIGITS or (not from_float and total > MAX_DIGITS):
        raise ValueError(f"слишком длинное число {raw!r}: Excel точно хранит не больше {MAX_DIGITS} цифр")
    try:
        return dec.quantize(CENT)
    except InvalidOperation as e:
        raise ValueError(f"не удалось округлить {raw!r} до тиынов") from e


def parse_money(v):
    """Деньги -> Decimal с точностью до тиына. Пустая ячейка -> None (это не ноль)."""
    if v is None:
        return None
    if isinstance(v, bool):
        raise ValueError(f"логическое значение {v!r} вместо суммы")
    try:
        if isinstance(v, int):
            return _to_money(Decimal(v), v)
        if isinstance(v, float):
            return _to_money(Decimal(repr(v)), v, from_float=True)
        if isinstance(v, Decimal):
            return _to_money(v, v)
        if isinstance(v, str):
            s = v.replace("\u00a0", "").replace(" ", "").strip()
            if s == "":
                return None
            if not _MONEY_TEXT.match(s):
                raise ValueError(f"текст {v!r} не похож на сумму (поддерживается 1234,50 или 1 234.50)")
            return _to_money(Decimal(s.replace(",", ".")), v)
    except InvalidOperation as e:
        raise ValueError(f"не удалось прочитать сумму {v!r}") from e
    raise ValueError(f"тип {type(v).__name__} вместо суммы")


def parse_date(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        s = v.strip()
        if s == "":
            return None
        if s.startswith("#"):
            raise ValueError(f"ошибка Excel {s}: вероятно, число даты вне допустимого диапазона")
        for f in _DATE_FORMATS:
            try:
                return datetime.strptime(s, f).date()
            except ValueError:
                pass
        raise ValueError(f"текст {v!r} не похож на дату (поддерживается 2026-11-18 или 18.11.2026)")
    raise ValueError(f"тип {type(v).__name__} вместо даты")


def parse_id(v):
    """Идентификатор: обрезаем пробелы по краям, ведущие нули сохраняются (если ячейка текстовая)."""
    if v is None:
        return None
    if isinstance(v, bool):
        raise ValueError(f"логическое значение {v!r} вместо идентификатора")
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        raise ValueError(f"дробное число {v!r} вместо идентификатора")
    if isinstance(v, str):
        s = v.strip()
        return s or None
    raise ValueError(f"тип {type(v).__name__} вместо идентификатора")


def parse_text(v):
    if v is None:
        return None
    if not isinstance(v, str):
        raise ValueError(f"тип {type(v).__name__} вместо текста")
    s = " ".join(v.split())
    return s or None


PARSERS = {"money": parse_money, "date": parse_date, "id": parse_id, "text": parse_text}


def _norm_header(v):
    return " ".join(str(v).split()) if v is not None else ""


# ---------------------------------------------------------------- импорт файла

def read_table(path, sheet, columns, src):
    # openpyxl предупреждает о датах вне диапазона и подставляет #VALUE!; это ловит parse_date.
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message=".*outside the limits for dates.*", category=UserWarning)
        return _read_table(path, sheet, columns, src)


def _read_table(path, sheet, columns, src):
    """Читает лист по заголовкам шаблона. Файловые ошибки -> InputError,
    ошибки ячеек -> Row.errors (строка не пропускается)."""
    if not os.path.isfile(path):
        raise InputError(f"{src}: файл не найден: {path}", "missing_file", src)
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except (BadZipFile, InvalidFileException, OSError, KeyError, ValueError) as e:
        raise InputError(f"{src}: файл {path} не открывается как XLSX ({type(e).__name__})",
                         "corrupt", src) from e
    try:
        if sheet is None:
            if len(wb.sheetnames) != 1:
                raise InputError(f"{src}: в файле {path} несколько листов {wb.sheetnames}; "
                                 f"укажите нужный через --{'kaspi' if src == 'Kaspi' else '1c'}-sheet",
                                 "multi_sheet", src, list(wb.sheetnames))
            sheet = wb.sheetnames[0]
        if sheet not in wb.sheetnames:
            raise InputError(f"{src}: в файле {path} нет листа «{sheet}». Есть: {wb.sheetnames}",
                             "no_sheet", src, list(wb.sheetnames))
        ws = wb[sheet]
        it = ws.iter_rows(values_only=True)
        header = next(it, None)
        if header is None:
            raise InputError(f"{src}: файл {path}, лист «{sheet}» пуст — нет строки заголовков", "empty_sheet", src)
        names = [_norm_header(h) for h in header]
        seen, dups = {}, []
        for idx, n in enumerate(names):
            if not n:
                continue
            if n in seen:
                dups.append(n)
            seen.setdefault(n, idx)
        if dups:
            raise InputError(f"{src}: файл {path}, лист «{sheet}»: повторяются заголовки {sorted(set(dups))}",
                             "dup_columns", src, missing=sorted(set(dups)))
        missing = [h for h in columns.values() if h not in seen]
        if missing:
            raise InputError(f"{src}: файл {path}, лист «{sheet}»: нет обязательных колонок {missing}. "
                             f"Шаблон: {list(columns.values())}", "missing_columns", src, missing=missing)
        pos = {fld: seen[h] for fld, h in columns.items()}
        rows = []
        for rownum, values in enumerate(it, start=2):
            values = tuple(values) + (None,) * max(0, len(names) - len(values))
            if all(v is None or (isinstance(v, str) and not v.strip()) for v in values):
                continue
            data, errors = {}, []
            for fld, idx in pos.items():
                try:
                    data[fld] = PARSERS[FIELD_KIND[fld]](values[idx])
                except ValueError as e:
                    data[fld] = None
                    errors.append(f"{os.path.basename(path)}, лист «{sheet}», строка {rownum}, "
                                  f"поле «{columns[fld]}»: {e}")
            for fld in ("store", "order", "date"):
                if data.get(fld) is None and not any(f"«{columns[fld]}»" in e for e in errors):
                    errors.append(f"{os.path.basename(path)}, лист «{sheet}», строка {rownum}, "
                                  f"поле «{columns[fld]}»: пусто")
            rows.append(Row(src, path, sheet, rownum, data, errors))
        return rows
    finally:
        wb.close()


# ---------------------------------------------------------------- сопоставление

def _op(row):
    types = KASPI_TYPES if row.src == "Kaspi" else ONEC_TYPES
    return types.get(row.data.get("type"))


def _sort_key(r):
    d = r.data
    return (d.get("date") or date.min, d.get("amount") if d.get("amount") is not None else Decimal(0),
            d.get("fee") or Decimal(0), d.get("paid") or Decimal(0), r.src, r.rownum)


def _bucket(r, period):
    """Положение даты операции относительно периода сверки: -1 до, 0 внутри, 1 после."""
    dt = r.data.get("date")
    if period is None or dt is None:
        return 0
    return -1 if dt < period[0] else (1 if dt > period[1] else 0)


def match(krows, crows, period=None):
    """Сопоставляет операции внутри «магазин + номер заказа + тип». Неоднозначное -> Уточнить.
    Возвраты парой только при одинаковой сумме И одинаковом положении дат относительно
    периода сверки: общего ID операции в шаблоне нет."""
    items = []
    groups = defaultdict(lambda: ([], []))
    for r in krows + crows:
        d = r.data
        if r.errors and (d.get("store") is None or d.get("order") is None):
            it = Item(d.get("store") or "?", d.get("order") or "?", "?")
            (it.k if r.src == "Kaspi" else it.c).append(r)
            it.issues.append(Issue("Уточнить", "Ошибка импорта", detail="; ".join(r.errors)))
            items.append(it)
            continue
        groups[(d["store"], d["order"])][0 if r.src == "Kaspi" else 1].append(r)

    for (store, order), (ks, cs) in groups.items():
        ks, cs = sorted(ks, key=_sort_key), sorted(cs, key=_sort_key)
        bad = [r for r in ks + cs if r.errors]
        if bad:
            it = Item(store, order, "?", ks, cs)
            it.issues.append(Issue("Уточнить", "Ошибка импорта",
                                   detail="; ".join(e for r in bad for e in r.errors)))
            items.append(it)
            continue
        unknown = [r for r in ks + cs if _op(r) is None]
        for r in unknown:
            it = Item(store, order, "?")
            (it.k if r.src == "Kaspi" else it.c).append(r)
            it.issues.append(Issue("Уточнить", "Незнакомый тип операции",
                                   detail=f"{r.ref}: «{r.data.get('type')}»"))
            items.append(it)
        ks = [r for r in ks if _op(r)]
        cs = [r for r in cs if _op(r)]

        # Продажи: однозначно только одна строка с каждой стороны.
        k_s = [r for r in ks if _op(r) == "sale"]
        c_s = [r for r in cs if _op(r) == "sale"]
        if len(k_s) > 1 or len(c_s) > 1:
            it = Item(store, order, "sale", k_s, c_s)
            it.issues.append(Issue("Уточнить", "Несколько продаж по одному заказу",
                                   detail="Нельзя однозначно сопоставить строки: "
                                          + ", ".join(r.ref for r in k_s + c_s)))
            items.append(it)
        elif k_s or c_s:
            items.append(Item(store, order, "sale", k_s, c_s))

        # Возвраты: пара только при единственном совпадении суммы с каждой стороны.
        k_r = [r for r in ks if _op(r) == "return"]
        c_r = [r for r in cs if _op(r) == "return"]
        # ДОПУЩЕНИЕ: общего ID возврата в шаблоне нет, поэтому пара только при той же сумме
        # и той же дате. Правило для реальных выгрузок неизвестно — иначе «Уточнить».
        by_amt = defaultdict(lambda: ([], []))
        for r in k_r:
            by_amt[r.data["amount"]][0].append(r)
        for r in c_r:
            by_amt[r.data["amount"]][1].append(r)
        left_k, left_c = [], []
        for amt in sorted(by_amt, key=lambda a: (a is None, a or 0)):
            ka_all, ca_all = by_amt[amt]
            rest_k, rest_c, multi = [], [], False
            for dt in sorted({r.data["date"] for r in ka_all + ca_all}):
                ka = [r for r in ka_all if r.data["date"] == dt]
                ca = [r for r in ca_all if r.data["date"] == dt]
                if len(ka) == 1 and len(ca) == 1:
                    items.append(Item(store, order, "return", ka, ca))
                else:
                    multi = multi or (len(ka) > 1 and bool(ca)) or (len(ca) > 1 and bool(ka))
                    rest_k += ka
                    rest_c += ca
            if rest_k and rest_c:
                # остаток одной суммы с обеих сторон: однозначной пары нет
                it = Item(store, order, "return", rest_k, rest_c)
                reason = ("Несколько возвратов на одну сумму" if multi
                          else "Возврат совпадает по сумме, но даты разные")
                it.issues.append(Issue("Уточнить", reason,
                                       detail="Общего ID операции нет, правило сопоставления для реальных "
                                              "выгрузок неизвестно: "
                                              + ", ".join(f"{r.ref} ({r.data['date']:%d.%m.%Y})"
                                                          for r in rest_k + rest_c)))
                items.append(it)
            else:
                left_k += rest_k
                left_c += rest_c
        if left_k and left_c:
            it = Item(store, order, "return", left_k, left_c)
            it.issues.append(Issue("Уточнить", "Возвраты не сопоставляются по сумме",
                                   detail="Суммы возвратов в Kaspi и 1С разные: "
                                          + ", ".join(f"{r.ref} ({fmt_money(r.data['amount'])})"
                                                      for r in left_k + left_c)))
            items.append(it)
        else:
            for r in left_k:
                items.append(Item(store, order, "return", [r], []))
            for r in left_c:
                items.append(Item(store, order, "return", [], [r]))
    return items


# ---------------------------------------------------------------- проверки

def _diff(a, b):
    return abs(a - b) > TOLERANCE


def _compare_money(issues, label, kind, kv, cv, kname, cname, both_empty_ok=True):
    """Сравнивает одно денежное поле. Пустое и ноль — разные значения."""
    if kv is None and cv is None:
        if not both_empty_ok:
            issues.append(Issue("Уточнить", f"Пустое значение: {label}",
                                detail=f"{label}: пусто и в Kaspi, и в 1С — совпадением это не считается"))
        return
    if kv is None or cv is None:
        issues.append(Issue("Уточнить", f"Пустое значение: {label}",
                            detail=f"{kname} {fmt_money(kv)} vs {cname} {fmt_money(cv)}"))
    elif _diff(kv, cv):
        issues.append(Issue("Проверить", f"{label} расходится", kind, abs(kv - cv),
                            f"Kaspi {fmt_money(kv)} vs 1С {fmt_money(cv)}"))


def _check_sign(issues, r, op):
    a = r.data.get("amount")
    if a is None:
        issues.append(Issue("Уточнить", "Пустая сумма операции", detail=r.ref))
    elif (op == "sale" and a <= 0) or (op == "return" and a >= 0):
        issues.append(Issue("Уточнить", "Знак суммы не соответствует типу операции",
                            detail=f"{r.ref}: {TYPE_LABEL[op]} на {fmt_money(a)}"))


def _within(dt, period):
    return dt is not None and period[0] <= dt <= period[1]


def _due(issued, payout_days):
    """Срок выплаты; None, если дата выходит за пределы календаря."""
    try:
        return issued + timedelta(days=payout_days)
    except OverflowError:
        return None


def _window(period, statement):
    """Выплата видна в отчёте, если её дата внутри выписки и не позже конца периода сверки:
    отчёт показывает состояние на конец периода сверки."""
    return statement[0], min(statement[1], period[1])


def _where(dt, period, statement):
    if dt > period[1]:
        return f"{dt:%d.%m.%Y} после конца периода сверки {period[1]:%d.%m.%Y}"
    return f"{dt:%d.%m.%Y} вне выписки {_p(statement)}"


def _check_payout(issues, r, op):
    """Валидность выплаты строки: сумма и дата вместе, знак, дата не раньше операции."""
    d = r.data
    paid, pd = d.get("paid"), d.get("paid_date")
    if (paid is None) != (pd is None):
        cols = KASPI_COLUMNS if r.src == "Kaspi" else ONEC_COLUMNS
        empty = cols["paid"] if paid is None else cols["paid_date"]
        if r.src == "1С":
            reason = "Нет даты поступления в 1С" if pd is None else "Нет суммы поступления в 1С"
        else:
            reason = "Выплата без даты или дата без суммы"
        issues.append(Issue("Уточнить", reason,
                            detail=f"{r.ref}, поле «{empty}»: пусто "
                                   f"(сумма {fmt_money(paid)}, дата {pd.strftime('%d.%m.%Y') if pd else 'пусто'})"))
        return
    if paid is None:
        return
    if (op == "sale" and paid <= 0) or (op == "return" and paid > 0):
        issues.append(Issue("Уточнить", "Знак выплаты не соответствует операции",
                            detail=f"{r.ref}: {TYPE_LABEL[op]}, выплата {fmt_money(paid)}"))
    elif op == "return" and d.get("date") and pd < d["date"]:
        issues.append(Issue("Уточнить", "Выплата раньше операции",
                            detail=f"{r.ref}: выплата {pd:%d.%m.%Y} раньше возврата {d['date']:%d.%m.%Y}"))


def _p(period):
    return f"{period[0]:%d.%m.%Y}–{period[1]:%d.%m.%Y}"


def classify(it, period, statement, payout_days):
    """period — период сверки, statement — период банковской выписки (оба включительно)."""
    if it.issues:           # неоднозначность или ошибка импорта уже найдены
        return
    k = it.k[0] if it.k else None
    c = it.c[0] if it.c else None
    for r in it.k + it.c:
        _check_sign(it.issues, r, it.op)
    if it.issues:
        return
    kd = k.data if k else None
    cd = c.data if c else None

    if it.op == "return":
        if bool(k) != bool(c):
            r = k or c
            payout_issues = []
            _check_payout(payout_issues, r, "return")
            it.issues.extend(payout_issues)
            # Сумма для сводки — из выплаты, только если выплата прошла проверку; иначе из документа.
            d = r.data
            paid_ok = d["paid"] is not None and not payout_issues
            paid_seen = paid_ok and _within(d["paid_date"], _window(period, statement))
            amt = abs(d["paid"] if paid_seen else d["amount"])
            note = (f"; выплата {_where(d['paid_date'], period, statement)}, сумма взята из документа"
                    if paid_ok and not paid_seen else "")
            if k:
                it.issues.append(Issue("Проверить", "Возврат не проведён в 1С", KIND_RETURN, amt,
                                       f"{k.ref}: возврат есть в Kaspi, в 1С документа нет{note}"))
            else:
                it.issues.append(Issue("Проверить", "Возврат есть в 1С, нет в Kaspi", KIND_RETURN, amt,
                                       f"{c.ref}: возврат есть в 1С, в Kaspi документа нет{note}"))
        else:
            for r in (k, c):
                _check_payout(it.issues, r, "return")
            if it.issues:
                return
            _compare_money(it.issues, "Комиссия по возврату", KIND_FEE, kd["fee"], cd["fee"], "Kaspi", "1С",
                           both_empty_ok=False)
            win = _window(period, statement)
            k_vis = kd["paid"] is not None and _within(kd["paid_date"], win)
            c_vis = cd["paid"] is not None and _within(cd["paid_date"], win)
            if k_vis and c_vis:
                _compare_money(it.issues, "Зачисление по возврату", KIND_OTHER, kd["paid"], cd["paid"], "Kaspi", "1С")
            elif k_vis or c_vis:
                seen, other = (k, c) if k_vis else (c, k)
                od = other.data
                where = _where(od["paid_date"], period, statement) if od["paid"] is not None else "нет"
                it.issues.append(Issue("Проверить", "Зачисление по возврату в разных периодах", KIND_RETURN,
                                       abs(seen.data["paid"]),
                                       f"{seen.ref}: {seen.data['paid_date']:%d.%m.%Y}; {other.ref}: {where}"))
            elif kd["paid"] is None and cd["paid"] is None:
                it.issues.append(Issue("Уточнить", "Документы возврата совпали; движение денег не проверено",
                                       detail=f"{k.ref} и {c.ref}: сумма и дата выплаты пусты в обоих файлах; "
                                              "правило для реальных выгрузок не подтверждено"))
            else:
                if not it.issues:
                    it.issues.append(Issue("Ожидание", "Зачисление по возврату после периода",
                                           detail="; ".join(f"{r.ref}: {_where(r.data['paid_date'], period, statement)}"
                                                            for r in (k, c) if r.data["paid"] is not None)))
        return

    # --- продажа
    if k and not c:
        it.kaspi_status = kd.get("status") or "—"
        it.issues.append(Issue("Проверить", "Нет в 1С", KIND_OTHER, kd["amount"],
                               f"{k.ref}: заказ есть в Kaspi, в 1С нет"))
        return
    if c and not k:
        it.issues.append(Issue("Проверить", "Нет в Kaspi", KIND_OTHER, cd["amount"],
                               f"{c.ref}: есть в 1С, нет в Kaspi — дубль или ошибка номера?"))
        return

    it.kaspi_status = kd.get("status") or "—"
    issues = it.issues
    if _diff(kd["amount"], cd["amount"]):
        issues.append(Issue("Проверить", "Сумма продажи расходится", KIND_OTHER,
                            abs(kd["amount"] - cd["amount"]),
                            f"Kaspi {fmt_money(kd['amount'])} vs 1С {fmt_money(cd['amount'])}"))
    net = kd["amount"] - (kd["fee"] or 0)
    if kd["fee"] is not None and kd["fee"] > kd["amount"]:
        # Отрицательная «выплата» не может быть ожидаемой: показываем противоречие, сумму в сводку не берём.
        issues.append(Issue("Уточнить", "Комиссия больше суммы продажи",
                            detail=f"{k.ref}: сумма {fmt_money(kd['amount'])}, комиссия {fmt_money(kd['fee'])}"))
        return
    status, issued, odate = kd.get("status"), kd.get("issued"), kd.get("date")
    paid, paid_date = kd.get("paid"), kd.get("paid_date")
    c_paid, c_paid_date = cd.get("paid"), cd.get("paid_date")

    # Неподтверждённые суммы (статус неизвестен) — отдельная категория, не «ожидаемые выплаты».
    if status is None:
        issues.append(Issue("Уточнить", "Неизвестен статус выдачи", KIND_UNCONFIRMED, net,
                            "Нет статуса выдачи: нельзя решить, ждать ли деньги"))
        return
    if status not in ("Выдан", "В пути"):
        issues.append(Issue("Уточнить", "Незнакомый статус выдачи", KIND_UNCONFIRMED, net,
                            f"Статус «{status}» не входит в шаблон (Выдан / В пути)"))
        return
    if (paid is None) != (paid_date is None):
        issues.append(Issue("Уточнить", "Противоречивые даты",
                            detail="Зачисление в Kaspi указано без даты или дата без суммы"))
        return
    for r in (k, c):
        _check_payout(issues, r, "sale")
    if any(i.status == "Уточнить" for i in issues):
        return
    if c_paid is not None and c_paid_date is None:
        issues.append(Issue("Уточнить", "Нет даты поступления в 1С",
                            detail=f"{c.ref}: поступило {fmt_money(c_paid)}, дата не указана"))
        return

    if status == "В пути":
        if issued is not None or paid is not None:
            issues.append(Issue("Уточнить", "Противоречивые даты",
                                detail="Заказ «В пути», но есть дата выдачи или зачисление"))
        elif c_paid is not None:
            issues.append(Issue("Уточнить", "В 1С есть поступление, а Kaspi: «В пути»", KIND_OTHER,
                                c_paid, f"1С {fmt_money(c_paid)}: проверьте статус заказа"))
        elif not issues:
            issues.append(Issue("Ожидание", "Заказ не выдан",
                                detail=f"В пути {(period[1] - odate).days} дн.: деньги до выдачи не ожидаются"))
        return

    # status == "Выдан"
    if issued is None:
        issues.append(Issue("Уточнить", "Пустая дата выдачи", KIND_UNCONFIRMED, net,
                            "Заказ «Выдан», но дата выдачи не указана"))
        return
    if odate and issued < odate:
        issues.append(Issue("Уточнить", "Противоречивые даты",
                            detail=f"Выдан {issued:%d.%m} раньше даты заказа {odate:%d.%m}"))
        return
    if paid_date and paid_date < issued:
        issues.append(Issue("Уточнить", "Противоречивые даты",
                            detail=f"Зачисление {paid_date:%d.%m} раньше выдачи {issued:%d.%m}"))
        return
    if c_paid_date and c_paid_date < issued:
        issues.append(Issue("Уточнить", "Поступление в 1С раньше выдачи",
                            detail=f"{c.ref}: поступление {c_paid_date:%d.%m} раньше выдачи {issued:%d.%m}"))
        return
    due = _due(issued, payout_days)
    if due is None:
        issues.append(Issue("Уточнить", "Дата вне допустимого диапазона", KIND_UNCONFIRMED, net,
                            f"Выдан {issued:%d.%m.%Y}: срок выплаты +{payout_days} дн. выходит за пределы календаря"))
        return

    # Отчёт — состояние на конец периода сверки: зачисление учитывается, только если его
    # дата внутри выписки и не позже конца периода. Декабрьская выплата не закрывает ноябрь.
    win = _window(period, statement)
    k_seen = paid is not None and _within(paid_date, win)
    c_seen = c_paid is not None and _within(c_paid_date, win)
    k_pre = paid is not None and paid_date < win[0]
    c_pre = c_paid is not None and c_paid_date < win[0]
    if k_pre and (c_pre or c_paid is None):
        # Выплата отражена до начала выписки: она не «отсутствует» и не ожидается.
        # Сверяем то, что есть в файлах, но выпиской это движение не подтверждено.
        note = f"выплата отражена до начала выписки {win[0]:%d.%m.%Y} (Kaspi {paid_date:%d.%m.%Y})"
        _compare_money(issues, "Комиссия", KIND_FEE, kd["fee"], cd["fee"], "Kaspi", "1С", both_empty_ok=False)
        if c_paid is None:
            issues.append(Issue("Проверить", "Зачисление не отражено в 1С", KIND_OTHER, paid,
                                f"Kaspi {fmt_money(paid)}; {note}"))
        elif _diff(paid, c_paid):
            issues.append(Issue("Проверить", "Зачисление расходится", KIND_OTHER, abs(paid - c_paid),
                                f"Kaspi {fmt_money(paid)} vs 1С {fmt_money(c_paid)}; {note}"))
        elif not issues:
            issues.append(Issue("Сходится", "Выплата до начала выписки", detail=note[0].upper() + note[1:]))
        return
    if not k_seen:
        note = f"; зачисление Kaspi {_where(paid_date, period, statement)}" if paid is not None else ""
        if c_seen:
            reason = ("Поступление в 1С и зачисление Kaspi в разных периодах" if paid is not None
                      else "В 1С поступление, в Kaspi зачисления нет")
            issues.append(Issue("Проверить", reason, KIND_OTHER, c_paid,
                                f"1С {fmt_money(c_paid)} от {c_paid_date:%d.%m.%Y}{note}"))
        elif due > win[1]:
            if not issues:
                issues.append(Issue("Ожидание", "Срок выплаты после конца выписки",
                                    detail=f"Выдан {issued:%d.%m}, срок {due:%d.%m} позже {win[1]:%d.%m}{note}"))
        elif kd["fee"] is None:
            issues.append(Issue("Уточнить", "Комиссия пустая: ожидаемая выплата не подтверждена",
                                KIND_UNCONFIRMED, kd["amount"],
                                f"{k.ref}: комиссия не указана, сумма к выплате неизвестна{note}"))
        elif due < win[0]:
            issues.append(Issue("Уточнить", "Выписка не покрывает дату", KIND_UNCONFIRMED, net,
                                f"Выплата ожидалась до {due:%d.%m}, а выписка начинается {win[0]:%d.%m}{note}"))
        else:
            issues.append(Issue("Проверить", "Выдан, нет зачисления", KIND_EXPECTED, net,
                                f"Выдан {issued:%d.%m}, ожидали до {due:%d.%m}, выписка {_p(statement)}{note}"))
        return

    # Зачисление в выписке: комиссию и зачисление сравниваем независимо.
    _compare_money(issues, "Комиссия", KIND_FEE, kd["fee"], cd["fee"], "Kaspi", "1С", both_empty_ok=False)
    if not c_seen:
        extra = f" (в 1С {_where(c_paid_date, period, statement)})" if c_paid is not None else ""
        issues.append(Issue("Проверить", "Зачисление не отражено в 1С", KIND_OTHER, paid,
                            f"Kaspi {fmt_money(paid)} от {paid_date:%d.%m}, в 1С нет{extra}"))
    elif _diff(paid, c_paid):
        issues.append(Issue("Проверить", "Зачисление расходится", KIND_OTHER, abs(paid - c_paid),
                            f"Kaspi {fmt_money(paid)} vs 1С {fmt_money(c_paid)}"))


def _final_status(it):
    if not it.issues:
        return "Сходится"
    return min((i.status for i in it.issues), key=STATUS_ORDER.get)


def _primary_date(it):
    rows = it.k or it.c
    dates = [r.data.get("date") for r in rows]
    return None if any(d is None for d in dates) else min(dates)


def _row_scope_dates(r, op, payout_days):
    """Даты, по которым строка попадает в сверку (см. DEMO.md):
    продажа Kaspi — дата заказа, срок выплаты после выдачи, дата зачисления;
    продажа 1С — дата документа и дата поступления; возврат — только дата самой операции."""
    d = r.data
    if op != "sale":
        return [d.get("date")]
    dates = [d.get("date"), d.get("paid_date")]
    if r.src == "Kaspi" and d.get("status") == "Выдан" and d.get("issued"):
        dates.append(_due(d["issued"], payout_days))
    return dates


def _in_scope(it, period, payout_days):
    rows = it.k + it.c
    if any(r.errors for r in rows) or any(r.data.get("date") is None for r in rows):
        return True        # без даты или с ошибкой строку нельзя молча исключать
    scope_rows = rows        # для продажи учитываем даты и Kaspi, и 1С
    return any(_within(dt, period) for r in scope_rows for dt in _row_scope_dates(r, it.op, payout_days))


@dataclass
class Result:
    items: list
    excluded: list
    st_from: date
    st_to: date
    payout_days: int
    stmt_from: date = None
    stmt_to: date = None


def reconcile(kaspi_path, onec_path, st_from, st_to, payout_days=DEMO_PAYOUT_DAYS,
              kaspi_sheet=None, onec_sheet=None, stmt_from=None, stmt_to=None):
    """st_from/st_to — период сверки; stmt_from/stmt_to — период банковской выписки
    (по умолчанию совпадает с периодом сверки)."""
    stmt_from = stmt_from or st_from
    stmt_to = stmt_to or st_to
    if st_from > st_to:
        raise InputError(f"Начало периода сверки {st_from:%d.%m.%Y} позже конца {st_to:%d.%m.%Y}", "period")
    if stmt_from > stmt_to:
        raise InputError(f"Начало периода выписки {stmt_from:%d.%m.%Y} позже конца {stmt_to:%d.%m.%Y}",
                         "statement_period")
    if payout_days < 0:
        raise InputError(f"--payout-days не может быть отрицательным: {payout_days}", "payout_days")
    period, statement = (st_from, st_to), (stmt_from, stmt_to)
    krows = read_table(kaspi_path, kaspi_sheet, KASPI_COLUMNS, "Kaspi")
    crows = read_table(onec_path, onec_sheet, ONEC_COLUMNS, "1С")
    items, excluded = [], []
    for it in match(krows, crows, period):
        if not _in_scope(it, period, payout_days):
            excluded.append(it)
            continue
        classify(it, period, statement, payout_days)
        it.status = _final_status(it)
        items.append(it)
    items.sort(key=lambda i: (STATUS_ORDER[i.status], i.store, i.order, i.op,
                              str(_primary_date(i) or ""), str(i.amount)))
    return Result(items, excluded, st_from, st_to, payout_days, stmt_from, stmt_to)


# ---------------------------------------------------------------- отчёт

ROW_HEADERS = ["Магазин", "Заказ", "Операция", "Строки Kaspi", "Строки 1С", "Статус выдачи (Kaspi)",
               "Результат", "Причины", "Подробности", "Сумма под вопросом, ₸"]
SUM_HEADERS = ["Магазин", "Проверить, строк", "Уточнить, строк", "Ожидание, строк",
               "Ожидаемые выплаты без зачисления, ₸", "Суммы при неизвестном статусе, ₸",
               "Разницы по комиссиям, ₸", "Возвраты не сведены, ₸", "Прочие расхождения, ₸",
               "Причины (строк)"]
SUM_KINDS = (KIND_EXPECTED, KIND_UNCONFIRMED, KIND_FEE, KIND_RETURN, KIND_OTHER)
MONEY_FMT = "# ##0.00"


def _row_values(it):
    return [it.store, it.order, TYPE_LABEL.get(it.op, "?"), it.rows_k, it.rows_c, it.kaspi_status,
            it.status, "; ".join(i.reason for i in it.issues),
            "; ".join(i.detail for i in it.issues if i.detail), it.amount or None]


def summarize(result):
    by_store = {}
    for it in result.items:
        s = by_store.setdefault(it.store, {"Проверить": 0, "Уточнить": 0, "Ожидание": 0,
                                           "kinds": defaultdict(Decimal), "reasons": defaultdict(int)})
        if it.status in ("Проверить", "Уточнить", "Ожидание"):
            s[it.status] += 1
        if it.status in ("Проверить", "Уточнить"):
            for i in it.issues:
                s["kinds"][i.kind] += i.amount
                s["reasons"][i.reason] += 1
    return by_store


def _put(ws, row, col, value):
    """Пишет значение; входной текст остаётся текстом (без превращения «=...» в формулу)."""
    cell = ws.cell(row=row, column=col, value=value)
    if isinstance(value, str):
        cell.data_type = "s"
    return cell


def write_report(result, out_path, naive=False):
    """naive=True воспроизводит старый способ записи (ws.max_row на каждую строку) — только для замера."""
    wb = Workbook()
    ss = wb.active
    ss.title = "Сводка"
    notes = [
        f"Период сверки {result.st_from:%d.%m.%Y}–{result.st_to:%d.%m.%Y}; банковская выписка "
        f"{result.stmt_from:%d.%m.%Y}–{result.stmt_to:%d.%m.%Y}.",
        f"Условие демо: деньги ожидаются через {result.payout_days} дн. после получения заказа "
        f"покупателем ({KASPI_RULE_URL}). Зачисления вне выписки не учитываются.",
        "В сверку попадают: продажа — если дата заказа, срок выплаты или дата зачисления в периоде; "
        "возврат — по дате самого возврата.",
        "Данные вымышленные. Схемы колонок Kaspi и 1С НЕ проверены на реальных выгрузках.",
        "Суммы в колонках разного вида: их нельзя складывать и считать потерянными деньгами.",
        f"Исключено вне периода сверки: {len(result.excluded)}.",
    ]
    for n in notes:
        ss.append([n])
        ss.cell(row=ss.max_row, column=1).font = Font(italic=True)
    ss.append([])
    hdr = len(notes) + 2
    ss.append(SUM_HEADERS)
    for col in range(1, len(SUM_HEADERS) + 1):
        cell = ss.cell(row=hdr, column=col)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    r = hdr
    for store, s in summarize(result).items():
        r += 1
        vals = [store, s["Проверить"], s["Уточнить"], s["Ожидание"]] + \
               [s["kinds"].get(k) or Decimal(0) for k in SUM_KINDS] + \
               ["; ".join(f"{k}: {v}" for k, v in s["reasons"].items()) or "—"]
        for col, v in enumerate(vals, start=1):
            cell = _put(ss, r, col, v)
            if 5 <= col <= 9:
                cell.number_format = MONEY_FMT
        ss.cell(row=r, column=10).alignment = Alignment(wrap_text=True, vertical="top")
        if s["Проверить"] or s["Уточнить"]:
            for col in (1, 2, 3):
                ss.cell(row=r, column=col).fill = FILLS["Проверить" if s["Проверить"] else "Уточнить"]
    for col, w in zip("ABCDEFGHIJ", (12, 11, 11, 11, 16, 16, 14, 14, 14, 60)):
        ss.column_dimensions[col].width = w

    ws = wb.create_sheet("Строки")
    ws.append(ROW_HEADERS)
    ncols = len(ROW_HEADERS)
    if naive:
        for it in result.items:
            ws.append(_row_values(it))
            for cell in ws[ws.max_row]:
                cell.fill = FILLS[it.status]
                if isinstance(cell.value, str):
                    cell.data_type = "s"
            ws[ws.max_row][ncols - 1].number_format = MONEY_FMT
    else:
        for i, it in enumerate(result.items, start=2):
            fill = FILLS[it.status]
            for col, v in enumerate(_row_values(it), start=1):
                _put(ws, i, col, v).fill = fill
            ws.cell(row=i, column=ncols).number_format = MONEY_FMT
    for col in range(1, ncols + 1):
        ws.cell(row=1, column=col).font = Font(bold=True)
    for col, w in zip("ABCDEFGHIJ", (12, 10, 10, 10, 10, 14, 11, 34, 60, 14)):
        ws.column_dimensions[col].width = w

    fs = wb.create_sheet("Поля и допущения")
    fs.append(["Поле / параметр", "Файл", "Статус", "Что уточнить у бухгалтера"])
    for row in [
        ("Все заголовки шаблона Kaspi", "Kaspi", "вымышлено, НЕ проверено", ", ".join(KASPI_COLUMNS.values())),
        ("Все заголовки шаблона 1С", "1С", "вымышлено, НЕ проверено", ", ".join(ONEC_COLUMNS.values())),
        ("Магазин", "оба", "вымышлено", "Как называется точка в выгрузках и совпадает ли с 1С"),
        ("Номер заказа", "оба", "вымышлено", "Есть ли номер заказа Kaspi в 1С; хранится ли он текстом (ведущие нули)"),
        ("Статус выдачи, Дата выдачи", "Kaspi", "вымышлено", "Откуда брать статус и дату получения заказа покупателем"),
        ("Тип операции", "оба", "вымышлено", "Значения: Kaspi Продажа/Возврат, 1С Реализация/Возврат — какие реальные?"),
        ("Сумма, Комиссия, Зачислено", "Kaspi", "вымышлено", "Точные названия колонок и знак сумм у возвратов"),
        ("Дата зачисления", "Kaspi", "вымышлено", "Привязано ли зачисление к заказу или приходит одной суммой за день"),
        ("Комиссия в 1С, Поступило", "1С", "вымышлено", "Из какого отчёта 1С брать (ОСВ по 1274/7210, выписка)"),
        ("Срок выплаты после выдачи", "параметр", f"условие демо: {result.payout_days} дн.", "Реальный срок по договору с Kaspi"),
        ("Сопоставление возвратов", "логика", "допущение",
         "Пара только при той же сумме и датах в одном периоде; есть ли у возврата свой ID операции"),
        ("Период выписки", "параметр", "--statement-from/--statement-to",
         "За какой период выгружается выписка; учитывать ли зачисления по дате выписки или по дате операции"),
        ("Допуск 1,00 ₸", "параметр", "допущение", "Какой допуск на округление считать нормой"),
        ("Форматы текста", "импорт", "допущение", "Суммы 1234,50 / 1 234.50; даты 2026-11-18 / 18.11.2026"),
    ]:
        fs.append(row)
    for col in range(1, 5):
        fs.cell(row=1, column=col).font = Font(bold=True)
    for col, w in zip("ABCD", (30, 10, 24, 80)):
        fs.column_dimensions[col].width = w
    wb.save(out_path)


# ---------------------------------------------------------------- общий интерфейс CLI и веба

STATUS_NAMES = ("Проверить", "Уточнить", "Ожидание", "Сходится")
KIND_TITLES = dict(zip(SUM_KINDS, SUM_HEADERS[4:9]))


def list_sheets(path, src):
    """Имена листов XLSX; ошибки файла — InputError с видом ошибки."""
    if not os.path.isfile(path):
        raise InputError(f"{src}: файл не найден: {path}", "missing_file", src)
    try:
        wb = load_workbook(path, read_only=True)
    except (BadZipFile, InvalidFileException, OSError, KeyError, ValueError) as e:
        raise InputError(f"{src}: файл {path} не открывается как XLSX ({type(e).__name__})", "corrupt", src) from e
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def run_files(kaspi_path, onec_path, st_from, st_to, payout_days=DEMO_PAYOUT_DAYS, kaspi_sheet=None,
              onec_sheet=None, stmt_from=None, stmt_to=None, out=None):
    """Единая точка запуска сверки для CLI и веб-приложения. out — путь Excel-отчёта или None."""
    if out is not None:
        for p in (kaspi_path, onec_path):
            if _same_path(out, p):
                raise InputError(f"Путь отчёта {out} совпадает с входным файлом {p}", "out_path")
    res = reconcile(kaspi_path, onec_path, st_from, st_to, payout_days, kaspi_sheet, onec_sheet,
                    stmt_from, stmt_to)
    if out is not None:
        try:
            write_report(res, out)
        except OSError as e:
            raise InputError(f"не удалось записать отчёт {out}: {e.strerror or e}", "write") from e
    return res


def item_to_dict(it):
    return {
        "store": it.store, "order": it.order, "op": TYPE_LABEL.get(it.op, "?"),
        "rows_k": it.rows_k, "rows_c": it.rows_c, "kaspi_status": it.kaspi_status,
        "status": it.status, "reasons": [i.reason for i in it.issues],
        "details": [i.detail for i in it.issues if i.detail],
        "amount": str(it.amount),
        "import_error": any(i.reason == "Ошибка импорта" for i in it.issues),
    }


def result_to_dict(res):
    """Результат сверки в виде, пригодном для JSON и веб-страницы (суммы — строки Decimal)."""
    counts = {s: 0 for s in STATUS_NAMES}
    for it in res.items:
        counts[it.status] += 1
    stores = []
    for store, s in summarize(res).items():
        stores.append({"store": store, "Проверить": s["Проверить"], "Уточнить": s["Уточнить"],
                       "Ожидание": s["Ожидание"],
                       "kinds": {k: str(s["kinds"].get(k) or Decimal(0)) for k in SUM_KINDS},
                       "reasons": dict(s["reasons"])})
    return {
        "period": [res.st_from.isoformat(), res.st_to.isoformat()],
        "statement": [res.stmt_from.isoformat(), res.stmt_to.isoformat()],
        "payout_days": res.payout_days,
        "counts": counts, "excluded": len(res.excluded), "stores": stores,
        "import_errors": sum(1 for it in res.items if any(i.reason == "Ошибка импорта" for i in it.issues)),
        "items": [item_to_dict(it) for it in res.items],
    }


# ---------------------------------------------------------------- CLI

def _iso(s):
    try:
        return date.fromisoformat(s)
    except ValueError:
        raise argparse.ArgumentTypeError(f"неверная дата {s!r}, нужен формат ГГГГ-ММ-ДД")


def _same_path(a, b):
    try:
        return os.path.realpath(a) == os.path.realpath(b) or \
            (os.path.exists(a) and os.path.exists(b) and os.path.samefile(a, b))
    except OSError:
        return False


def main(argv=None):
    ap = argparse.ArgumentParser(description="Локальная сверка Kaspi ↔ 1С (демо)")
    ap.add_argument("kaspi")
    ap.add_argument("onec")
    ap.add_argument("--from", dest="st_from", required=True, type=_iso)
    ap.add_argument("--to", dest="st_to", required=True, type=_iso)
    ap.add_argument("--statement-from", type=_iso, help="начало банковской выписки (по умолчанию --from)")
    ap.add_argument("--statement-to", type=_iso, help="конец банковской выписки (по умолчанию --to)")
    ap.add_argument("--payout-days", type=int, default=DEMO_PAYOUT_DAYS)
    ap.add_argument("--out", default="recon_report.xlsx")
    ap.add_argument("--kaspi-sheet")
    ap.add_argument("--1c-sheet", dest="onec_sheet")
    a = ap.parse_args(argv)
    try:
        res = run_files(a.kaspi, a.onec, a.st_from, a.st_to, a.payout_days, a.kaspi_sheet, a.onec_sheet,
                        a.statement_from, a.statement_to, out=a.out)
    except InputError as e:
        print(f"Ошибка: {e}", file=sys.stderr)
        return 2
    for it in res.items:
        print(f"{it.store:10} {it.order:7} {TYPE_LABEL.get(it.op, '?'):8} {it.status:10} "
              f"{'; '.join(i.reason for i in it.issues):45} {fmt_money(it.amount):>10}")
    errs = [i.detail for it in res.items for i in it.issues if i.reason == "Ошибка импорта"]
    for e in errs:
        print(f"Диагностика импорта: {e}", file=sys.stderr)
    print(f"\nИсключено вне периода: {len(res.excluded)}. Отчёт: {a.out} (листы: Сводка, Строки, Поля и допущения)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
