"""CLI-регрессии, воспроизведённые на d598053. Каждый тест запускает reconcile.py
отдельным процессом на вымышленных XLSX и читает готовый отчёт."""
import subprocess
import sys
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import make_sample  # noqa: E402
import reconcile as rc  # noqa: E402
from test_reconcile import KH, CH, save, ksale, csale, kret, cret  # noqa: E402

d = date
NOV = ["--from", "2026-11-01", "--to", "2026-11-30"]


def cli(tmp_path, k, c, *args):
    kp = save(tmp_path / "k.xlsx", KH, k)
    cp = save(tmp_path / "c.xlsx", CH, c)
    out = tmp_path / "r.xlsx"
    p = subprocess.run([sys.executable, str(ROOT / "reconcile.py"), kp, cp, "--out", str(out), *args],
                       capture_output=True, text=True, cwd=tmp_path)
    assert "Traceback" not in p.stderr, p.stderr
    assert p.returncode == 0, p.stderr
    wb = load_workbook(out)
    rows = [dict(zip(rc.ROW_HEADERS, r)) for r in wb["Строки"].iter_rows(min_row=2, values_only=True)]
    summ = list(wb["Сводка"].iter_rows(values_only=True))
    h = next(i for i, r in enumerate(summ) if r[0] == "Магазин")
    summary = {r[0]: dict(zip(summ[h], r)) for r in summ[h + 1:]}
    return rows, summary


def only(rows, op="Продажа"):
    [r] = [r for r in rows if r["Операция"] == op]
    return r


# ------------------------------------------------------------ исходная команда и 11 примеров

def test_demo_command_and_11_examples(tmp_path):
    rows, _ = cli(tmp_path, make_sample.kaspi, make_sample.onec, "--from", "2026-11-01", "--to", "2026-11-25")
    got = {(r["Магазин"], r["Заказ"]): (r["Результат"], r["Сумма под вопросом, ₸"] or 0) for r in rows}
    assert got == {
        ("Магазин А", "K-1001"): ("Сходится", 0), ("Магазин А", "K-1002"): ("Сходится", 0),
        ("Магазин А", "K-1003"): ("Ожидание", 0), ("Магазин Б", "K-2001"): ("Проверить", 9600),
        ("Магазин Б", "K-2002"): ("Проверить", 13200), ("Магазин В", "K-3001"): ("Проверить", 4000),
        ("Магазин В", "K-3099"): ("Проверить", 25000), ("Магазин Г", "K-4001"): ("Ожидание", 0),
        ("Магазин Г", "K-4002"): ("Проверить", 40725), ("Магазин Г", "K-4003"): ("Уточнить", 34390),
        ("Магазин Г", "K-4004"): ("Проверить", 950),
    }


# ------------------------------------------------------------ 1. состояние на конец периода

def test_kaspi_october_but_1c_receipt_in_november_is_visible(tmp_path):
    k = [ksale("K-1", odate=d(2026, 10, 5), issued=d(2026, 10, 6), paid_date=d(2026, 10, 7))]
    c = [csale("K-1", ddate=d(2026, 10, 6), paid_date=d(2026, 11, 3))]
    rows, _ = cli(tmp_path, k, c, *NOV)
    r = only(rows)
    assert r["Результат"] == "Проверить"
    assert "07.10" in r["Подробности"] and "03.11" in r["Подробности"]


def test_december_payout_inside_long_statement_does_not_close_november(tmp_path):
    k = [ksale("K-1", odate=d(2026, 11, 19), issued=d(2026, 11, 20), paid_date=d(2026, 12, 3))]
    c = [csale("K-1", ddate=d(2026, 11, 20), paid_date=d(2026, 12, 3))]
    rows, _ = cli(tmp_path, k, c, *NOV, "--statement-from", "2026-11-01", "--statement-to", "2026-12-31")
    r = only(rows)
    assert r["Результат"] == "Проверить" and r["Причины"] == "Выдан, нет зачисления"
    assert "после конца периода сверки" in r["Подробности"]


def test_december_return_payout_does_not_close_november_return(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000, odate=d(2026, 11, 20))]
    k[1][8] = d(2026, 12, 3)            # зачисление по возврату в Kaspi — декабрь
    c = [csale("K-1"), cret("K-1", -2000, ddate=d(2026, 11, 20))]
    rows, _ = cli(tmp_path, k, c, *NOV, "--statement-from", "2026-11-01", "--statement-to", "2026-12-31")
    r = only(rows, "Возврат")
    assert r["Результат"] != "Сходится" and "03.12" in r["Подробности"]


# ------------------------------------------------------------ 2. возвраты и выплаты

def test_same_amount_returns_on_different_days_need_clarification(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000, odate=d(2026, 11, 2))]
    c = [csale("K-1"), cret("K-1", -2000, ddate=d(2026, 11, 24))]
    rows, _ = cli(tmp_path, k, c, *NOV)
    r = only(rows, "Возврат")
    assert r["Результат"] == "Уточнить"
    assert "02.11.2026" in r["Подробности"] and "24.11.2026" in r["Подробности"]
    assert r["Строки Kaspi"] == "3" and r["Строки 1С"] == "3"


def test_negative_payout_on_sale(tmp_path):
    rows, _ = cli(tmp_path, [ksale("K-1", paid=-9000)], [csale("K-1")], *NOV)
    r = only(rows)
    assert r["Результат"] == "Уточнить" and "выплат" in r["Причины"].lower()


def test_payout_date_before_return_date(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000, odate=d(2026, 11, 20))]
    k[1][8] = d(2026, 11, 10)
    c = [csale("K-1"), cret("K-1", -2000, ddate=d(2026, 11, 20))]
    rows, _ = cli(tmp_path, k, c, *NOV)
    assert only(rows, "Возврат")["Результат"] == "Уточнить"


def test_return_payout_without_date(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000)]
    k[1][8] = None
    c = [csale("K-1"), cret("K-1", -2000)]
    rows, _ = cli(tmp_path, k, c, *NOV)
    assert only(rows, "Возврат")["Результат"] == "Уточнить"


def test_return_with_both_fees_empty(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000)]
    c = [csale("K-1"), cret("K-1", -2000)]
    k[1][7] = None
    c[1][5] = None
    rows, _ = cli(tmp_path, k, c, *NOV)
    r = only(rows, "Возврат")
    assert r["Результат"] == "Уточнить" and "Комиссия" in r["Причины"]


# ------------------------------------------------------------ 3. падения и числа

def test_in_transit_without_order_date(tmp_path):
    rows, _ = cli(tmp_path, [ksale("K-1", odate=None, status="В пути", issued=None, paid_date=None, paid=None)],
                  [csale("K-1", fee=0, paid_date=None, paid=None)], *NOV)
    r = only(rows, "?")
    assert r["Результат"] == "Уточнить"
    assert "строка 2" in r["Подробности"] and "«Дата заказа»" in r["Подробности"]


def test_return_without_date(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000)]
    k[1][2] = None
    rows, _ = cli(tmp_path, k, [csale("K-1"), cret("K-1", -2000)], *NOV)
    bad = [r for r in rows if r["Результат"] == "Уточнить"]
    assert bad and any("строка 3" in r["Подробности"] and "«Дата заказа»" in r["Подробности"] for r in bad)


def test_forty_digit_text_amount(tmp_path):
    row = ksale("K-1")
    row[6] = "1" * 40
    rows, _ = cli(tmp_path, [row], [csale("K-1")], *NOV)
    r = rows[0]
    assert r["Результат"] == "Уточнить" and "слишком длинное число" in r["Подробности"]


def test_big_number_stored_as_excel_number(tmp_path):
    row = ksale("K-1")
    row[6] = 12345678901234567890      # в Excel станет числом 1,23E+19
    rows, _ = cli(tmp_path, [row], [csale("K-1")], *NOV)
    r = rows[0]
    assert r["Результат"] == "Уточнить" and "слишком длинное число" in r["Подробности"]


def test_unpaid_sale_with_empty_fee_is_not_confirmed_expected(tmp_path):
    k = [ksale("K-1", fee=None, paid_date=None, paid=None)]
    c = [csale("K-1", fee=0, paid_date=None, paid=None)]
    rows, summary = cli(tmp_path, k, c, *NOV)
    r = only(rows)
    assert r["Результат"] == "Уточнить" and "Комиссия" in r["Причины"]
    s = summary["М"]
    assert s["Ожидаемые выплаты без зачисления, ₸"] == 0
    assert s["Суммы при неизвестном статусе, ₸"] == 10000


# ------------------------------------------------------------ регрессии, воспроизведённые на ed995af

def test_1c_receipt_date_without_amount(tmp_path):
    rows, _ = cli(tmp_path, [ksale("K-1")], [csale("K-1", paid=None)], *NOV)
    r = only(rows)
    assert r["Результат"] == "Уточнить"
    assert "1С стр. 2" in r["Подробности"] and "«Поступило, ₸»" in r["Подробности"]


def test_unpaid_sale_fee_exceeds_amount(tmp_path):
    k = [ksale("K-1", amount=1000, fee=1500, paid_date=None, paid=None)]
    c = [csale("K-1", amount=1000, fee=0, paid_date=None, paid=None)]
    rows, summary = cli(tmp_path, k, c, *NOV)
    r = only(rows)
    assert r["Результат"] == "Уточнить" and "Комиссия больше суммы" in r["Причины"]
    s = summary["М"]
    assert s["Ожидаемые выплаты без зачисления, ₸"] == 0
    assert all((v or 0) >= 0 for key, v in s.items() if key.endswith("₸"))


def test_one_sided_return_checks_payout_and_keeps_missing_pair(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000)]
    k[1][9] = 1800                      # выплата по возврату с неверным знаком
    rows, summary = cli(tmp_path, k, [csale("K-1")], *NOV)
    r = only(rows, "Возврат")
    assert r["Результат"] == "Уточнить"
    assert "Знак выплаты" in r["Причины"] and "Возврат не проведён в 1С" in r["Причины"]
    assert summary["М"]["Возвраты не сведены, ₸"] == 2000


def test_matched_return_documents_without_money_movement(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000)]
    c = [csale("K-1"), cret("K-1", -2000)]
    for row, (di, pi) in ((k[1], (8, 9)), (c[1], (6, 7))):
        row[di] = None
        row[pi] = None
    rows, _ = cli(tmp_path, k, c, *NOV)
    r = only(rows, "Возврат")
    assert r["Результат"] != "Сходится"
    assert "Документы возврата совпали" in r["Причины"] and "движение денег не проверено" in r["Причины"]


# ------------------------------------------------------------ регрессии, воспроизведённые на 308211e

DEMO_PERIOD = ["--from", "2026-11-01", "--to", "2026-11-25"]


def test_payout_before_statement_start_is_not_missing(tmp_path):
    k = [ksale("K-1", odate=d(2026, 10, 28), issued=d(2026, 10, 29), paid_date=d(2026, 10, 30), paid=9000)]
    c = [csale("K-1", ddate=d(2026, 10, 29), paid_date=d(2026, 10, 30), paid=9000)]
    rows, summary = cli(tmp_path, k, c, *DEMO_PERIOD)
    for r in rows:
        assert r["Причины"] != "Выдан, нет зачисления"
        assert r["Результат"] == "Сходится" and "до начала выписки" in (r["Подробности"] or "")
    assert all(s["Ожидаемые выплаты без зачисления, ₸"] == 0 for s in summary.values())


def test_one_sided_return_payout_after_period_uses_document_amount(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000, odate=d(2026, 11, 10))]
    k[1][8], k[1][9] = d(2026, 12, 3), -1800
    rows, summary = cli(tmp_path, k, [csale("K-1")], *NOV)
    r = only(rows, "Возврат")
    assert "Возврат не проведён в 1С" in r["Причины"] and r["Сумма под вопросом, ₸"] == 2000
    assert summary["М"]["Возвраты не сведены, ₸"] == 2000
    # то же правило для возврата, который есть только в 1С
    c = [csale("K-1"), cret("K-1", -2000, ddate=d(2026, 11, 10))]
    c[1][6], c[1][7] = d(2026, 12, 3), -1800
    rows, summary = cli(tmp_path, [ksale("K-1")], c, *NOV)
    r = only(rows, "Возврат")
    assert "Возврат есть в 1С, нет в Kaspi" in r["Причины"] and r["Сумма под вопросом, ₸"] == 2000
