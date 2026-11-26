"""Регрессии, найденные на 73aa8ce: периоды сверки и выписки, возвраты на границе
месяца, пустые данные, запись текста и диагностика. Данные вымышленные."""
import sys
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import make_sample  # noqa: E402
import reconcile as rc  # noqa: E402
from test_reconcile import KH, CH, save, ksale, csale, kret, cret  # noqa: E402

d = date
NOV = ["--from", "2026-11-01", "--to", "2026-11-30"]


def files(tmp_path, k, c):
    return save(tmp_path / "k.xlsx", KH, k), save(tmp_path / "c.xlsx", CH, c)


def cli(tmp_path, k, c, *args):
    kp, cp = files(tmp_path, k, c)
    out = tmp_path / "r.xlsx"
    code = rc.main([kp, cp, "--out", str(out), *args])
    rows = []
    if code == 0:
        ws = load_workbook(out)["Строки"]
        rows = [dict(zip(rc.ROW_HEADERS, r)) for r in ws.iter_rows(min_row=2, values_only=True)]
    return code, rows


def nov(tmp_path, k, c, **kw):
    kp, cp = files(tmp_path, k, c)
    params = dict(st_from=d(2026, 11, 1), st_to=d(2026, 11, 30))
    params.update(kw)
    return rc.reconcile(kp, cp, **params)


# ------------------------------------------------------------ 1. периоды сверки и выписки

def test_demo_command_without_statement_args_still_works(tmp_path):
    code, rows = cli(tmp_path, make_sample.kaspi, make_sample.onec, "--from", "2026-11-01", "--to", "2026-11-25")
    assert code == 0 and len(rows) == 11


def test_october_order_with_november_due_is_visible(tmp_path):
    # заказ и выдача 30.10, выплата ожидалась 02.11, денег нет
    k = [ksale("K-1", odate=d(2026, 10, 30), issued=d(2026, 10, 30), paid_date=None, paid=None)]
    c = [csale("K-1", ddate=d(2026, 10, 30), fee=0, paid_date=None, paid=None)]
    res = nov(tmp_path, k, c)
    [it] = res.items
    assert it.status == "Проверить" and it.issues[0].reason == "Выдан, нет зачисления"


def test_october_order_paid_in_november_is_reconciled(tmp_path):
    k = [ksale("K-1", odate=d(2026, 10, 30), issued=d(2026, 10, 31), paid_date=d(2026, 11, 2))]
    c = [csale("K-1", ddate=d(2026, 10, 31), paid_date=d(2026, 11, 2))]
    [it] = nov(tmp_path, k, c).items
    assert it.status == "Сходится"


def test_december_payout_does_not_close_november_gap(tmp_path):
    k = [ksale("K-1", odate=d(2026, 11, 19), issued=d(2026, 11, 20), paid_date=d(2026, 12, 3))]
    c = [csale("K-1", ddate=d(2026, 11, 20), paid_date=d(2026, 12, 3))]
    [it] = nov(tmp_path, k, c).items
    assert it.status == "Проверить"
    assert it.issues[0].reason == "Выдан, нет зачисления"
    # формулировка уточнена: выплата после конца периода сверки, а не просто «вне выписки»
    assert "03.12" in it.issues[0].detail and "после конца периода сверки" in it.issues[0].detail


def test_statement_not_covering_due_reachable_via_cli(tmp_path):
    k = [ksale("K-1", odate=d(2026, 11, 2), issued=d(2026, 11, 3), paid_date=None, paid=None)]
    c = [csale("K-1", ddate=d(2026, 11, 3), fee=0, paid_date=None, paid=None)]
    code, rows = cli(tmp_path, k, c, *NOV, "--statement-from", "2026-11-10", "--statement-to", "2026-11-30")
    assert code == 0
    assert rows[0]["Результат"] == "Уточнить" and rows[0]["Причины"] == "Выписка не покрывает дату"


def test_statement_period_validated(tmp_path, capsys):
    code, _ = cli(tmp_path, make_sample.kaspi, make_sample.onec, *NOV,
                  "--statement-from", "2026-11-30", "--statement-to", "2026-11-01")
    assert code == 2 and "выписки" in capsys.readouterr().err


# ------------------------------------------------------------ 2. возвраты на границе месяца

def test_return_same_amount_across_months_is_ambiguous(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000, odate=d(2026, 11, 28))]
    c = [csale("K-1"), cret("K-1", -2000, ddate=d(2026, 12, 2))]
    res = nov(tmp_path, k, c)
    [amb] = [i for i in res.items if i.op == "return"]
    assert amb.status == "Уточнить"
    assert amb.rows_k == "3" and amb.rows_c == "3"
    assert "Kaspi стр. 3" in amb.issues[0].detail and "1С стр. 3" in amb.issues[0].detail


def test_old_1c_return_does_not_create_false_duplicate(tmp_path):
    k = [ksale("K-1", odate=d(2026, 10, 5), issued=d(2026, 10, 6), paid_date=d(2026, 10, 7)),
         kret("K-1", -2000, odate=d(2026, 10, 15)), kret("K-1", -2000, odate=d(2026, 11, 15))]
    c = [csale("K-1", ddate=d(2026, 10, 6), paid_date=d(2026, 10, 7)),
         cret("K-1", -2000, ddate=d(2026, 10, 15)), cret("K-1", -2000, ddate=d(2026, 11, 15))]
    res = nov(tmp_path, k, c)
    assert [(i.op, i.status) for i in res.items] == [("return", "Сходится")]


def test_current_return_without_1c_pair_is_not_hidden_by_old_row(tmp_path):
    k = [ksale("K-1", odate=d(2026, 10, 5), issued=d(2026, 10, 6), paid_date=d(2026, 10, 7)),
         kret("K-1", -2000, odate=d(2026, 10, 15)), kret("K-1", -2000, odate=d(2026, 11, 15))]
    c = [csale("K-1", ddate=d(2026, 10, 6), paid_date=d(2026, 10, 7)),
         cret("K-1", -2000, ddate=d(2026, 10, 15))]
    [it] = nov(tmp_path, k, c).items
    assert it.issues[0].reason == "Возврат не проведён в 1С"


# ------------------------------------------------------------ 3. пустые данные

def test_paid_sale_with_both_fees_empty(tmp_path):
    [it] = nov(tmp_path, [ksale("K-1", fee=None)], [csale("K-1", fee=None)]).items
    assert it.status == "Уточнить" and "Комиссия" in it.issues[0].reason


def test_paid_sale_without_1c_receipt_date(tmp_path):
    [it] = nov(tmp_path, [ksale("K-1")], [csale("K-1", paid_date=None)]).items
    assert it.status == "Уточнить" and it.issues[0].reason == "Нет даты поступления в 1С"


def test_1c_receipt_before_issue(tmp_path):
    [it] = nov(tmp_path, [ksale("K-1")], [csale("K-1", paid_date=d(2026, 11, 5))]).items
    assert it.status == "Уточнить" and it.issues[0].reason == "Поступление в 1С раньше выдачи"


def test_unknown_status_amount_is_separate_category(tmp_path):
    kp, cp = files(tmp_path, make_sample.kaspi, make_sample.onec)
    out = tmp_path / "r.xlsx"
    assert rc.main([kp, cp, "--from", "2026-11-01", "--to", "2026-11-25", "--out", str(out)]) == 0
    ws = load_workbook(out)["Сводка"]
    rows = list(ws.iter_rows(values_only=True))
    h = next(i for i, r in enumerate(rows) if r[0] == "Магазин")
    hdr, data = rows[h], {r[0]: r for r in rows[h + 1:]}
    g = dict(zip(hdr, data["Магазин Г"]))
    assert g["Ожидаемые выплаты без зачисления, ₸"] == 40725
    assert g["Суммы при неизвестном статусе, ₸"] == 34390


# ------------------------------------------------------------ 4. запись текста и диагностика

def test_text_values_written_as_text(tmp_path):
    ids = ["=1+1", "007", "12345678901234567890"]
    kp, cp = files(tmp_path, [ksale(i) for i in ids], [csale(i) for i in ids])
    for p in (kp, cp):            # во входном файле «=1+1» — именно текст, а не формула
        wb = load_workbook(p)
        for row in wb.active.iter_rows(min_row=2):
            row[1].data_type = "s"
        wb.save(p)
    out = tmp_path / "r.xlsx"
    assert rc.main([kp, cp, *NOV, "--out", str(out)]) == 0
    ws = load_workbook(out)["Строки"]
    cells = {ws.cell(row=r, column=2).value: ws.cell(row=r, column=2).data_type
             for r in range(2, ws.max_row + 1)}
    assert cells == {i: "s" for i in ids}


def test_too_long_numeric_string_is_diagnosed(tmp_path):
    row = ksale("K-1")
    row[6] = "1234567890123456789"
    [it] = nov(tmp_path, [row], [csale("K-1")]).items
    assert it.status == "Уточнить" and "слишком длинное число" in it.issues[0].detail
    assert "строка 2" in it.issues[0].detail and "«Сумма, ₸»" in it.issues[0].detail


def test_date_overflow_in_computation_is_diagnosed(tmp_path):
    k = [ksale("K-1", odate=d(9999, 12, 30), issued=d(9999, 12, 30), paid_date=None, paid=None)]
    c = [csale("K-1", fee=0, paid_date=None, paid=None)]
    code, rows = cli(tmp_path, k, c, "--from", "9999-12-01", "--to", "9999-12-31")
    assert code == 0
    assert rows[0]["Результат"] == "Уточнить" and "вне допустимого диапазона" in rows[0]["Причины"]


def test_date_serial_overflow_in_cell_is_diagnosed(tmp_path):
    kp, cp = files(tmp_path, [ksale("K-1")], [csale("K-1")])
    wb = load_workbook(kp)
    wb.active["E2"].value = 10 ** 9
    wb.active["E2"].number_format = "yyyy-mm-dd"
    wb.save(kp)
    res = rc.reconcile(kp, cp, d(2026, 11, 1), d(2026, 11, 30))
    [it] = res.items
    assert it.status == "Уточнить"
    assert "«Дата выдачи»" in it.issues[0].detail and "вне допустимого диапазона" in it.issues[0].detail


def test_unwritable_report_path(tmp_path, capsys):
    kp, cp = files(tmp_path, make_sample.kaspi, make_sample.onec)
    code = rc.main([kp, cp, *NOV, "--out", str(tmp_path / "нет_папки" / "r.xlsx")])
    assert code == 2 and "не удалось записать отчёт" in capsys.readouterr().err
