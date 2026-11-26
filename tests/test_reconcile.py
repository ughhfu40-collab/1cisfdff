"""Регрессионные тесты демо сверки. Все данные вымышленные."""
import random
import sys
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import make_sample  # noqa: E402
import reconcile as rc  # noqa: E402

d = date
KH = make_sample.KASPI_HEADER
CH = make_sample.ONEC_HEADER
P = dict(st_from=d(2026, 11, 1), st_to=d(2026, 11, 25), payout_days=3)


def save(path, header, rows, title=None, cols_order=None):
    wb = Workbook()
    ws = wb.active
    if title:
        ws.title = title
    idx = list(range(len(header))) if cols_order is None else cols_order
    ws.append([header[i] for i in idx])
    for r in rows:
        ws.append([r[i] for i in idx])
    wb.save(path)
    return str(path)


def run(tmp_path, krows, crows, **kw):
    k = save(tmp_path / "k.xlsx", KH, krows)
    c = save(tmp_path / "c.xlsx", CH, crows)
    params = {**P, **kw}
    return rc.reconcile(k, c, params["st_from"], params["st_to"], params["payout_days"])


def by_order(res):
    out = {}
    for it in res.items:
        out.setdefault((it.store, it.order), []).append(it)
    return out


def sig(res):
    """Результат без номеров исходных строк — для сравнения перестановок."""
    return sorted((it.store, it.order, it.op, it.status, tuple(i.reason for i in it.issues), it.amount)
                  for it in res.items)


def ksale(order, amount=10000, fee=1000, status="Выдан", odate=d(2026, 11, 5), issued=d(2026, 11, 6),
          paid_date=d(2026, 11, 7), paid=9000, store="М"):
    return [store, order, odate, status, issued, "Продажа", amount, fee, paid_date, paid]


def csale(order, amount=10000, fee=1000, ddate=d(2026, 11, 6), paid_date=d(2026, 11, 7), paid=9000, store="М"):
    return [store, order, ddate, "Реализация", amount, fee, paid_date, paid]


def kret(order, amount, odate=d(2026, 11, 10), store="М"):
    fee = int(amount * 0.1)
    return [store, order, odate, "Возврат", odate, "Возврат", amount, fee, odate, amount - fee]


def cret(order, amount, ddate=d(2026, 11, 10), store="М"):
    fee = int(amount * 0.1)
    return [store, order, ddate, "Возврат", amount, fee, ddate, amount - fee]


# ------------------------------------------------------------ исходные 11 примеров

EXPECTED_DEMO = {
    ("Магазин А", "K-1001"): ("Сходится", 0),
    ("Магазин А", "K-1002"): ("Сходится", 0),
    ("Магазин А", "K-1003"): ("Ожидание", 0),
    ("Магазин Б", "K-2001"): ("Проверить", 9600),
    ("Магазин Б", "K-2002"): ("Проверить", 13200),
    ("Магазин В", "K-3001"): ("Проверить", 4000),
    ("Магазин В", "K-3099"): ("Проверить", 25000),
    ("Магазин Г", "K-4001"): ("Ожидание", 0),
    ("Магазин Г", "K-4002"): ("Проверить", 40725),
    ("Магазин Г", "K-4003"): ("Уточнить", 34390),
    ("Магазин Г", "K-4004"): ("Проверить", 950),
}


def test_demo_examples_keep_statuses_and_amounts(tmp_path):
    res = run(tmp_path, make_sample.kaspi, make_sample.onec)
    got = {(i.store, i.order): (i.status, i.amount) for i in res.items}
    assert got == {k: (s, Decimal(a)) for k, (s, a) in EXPECTED_DEMO.items()}


def test_demo_report_has_three_sheets(tmp_path):
    k = save(tmp_path / "k.xlsx", KH, make_sample.kaspi)
    c = save(tmp_path / "c.xlsx", CH, make_sample.onec)
    out = tmp_path / "r.xlsx"
    assert rc.main([k, c, "--from", "2026-11-01", "--to", "2026-11-25", "--out", str(out)]) == 0
    assert load_workbook(out).sheetnames == ["Сводка", "Строки", "Поля и допущения"]


# ------------------------------------------------------------ 1. все операции сохраняются

def test_sale_with_two_partial_returns_matches_each(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000), kret("K-1", -3000)]
    c = [csale("K-1"), cret("K-1", -3000), cret("K-1", -2000)]
    res = run(tmp_path, k, c)
    items = by_order(res)[("М", "K-1")]
    assert len(items) == 3
    assert all(i.status == "Сходится" for i in items)


def test_return_missing_in_1c_is_not_lost(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000), kret("K-1", -3000)]
    c = [csale("K-1"), cret("K-1", -2000)]
    res = run(tmp_path, k, c)
    bad = [i for i in res.items if i.status != "Сходится"]
    assert len(bad) == 1 and bad[0].issues[0].reason == "Возврат не проведён в 1С"
    assert bad[0].amount == Decimal(2700)


def test_two_sale_rows_in_1c_are_ambiguous_with_row_numbers(tmp_path):
    res = run(tmp_path, [ksale("K-1")], [csale("K-1"), csale("K-1", amount=5000)])
    [it] = res.items
    assert it.status == "Уточнить"
    assert it.rows_k == "2" and it.rows_c == "2, 3"
    assert "1С стр. 2" in it.issues[0].detail and "1С стр. 3" in it.issues[0].detail


def test_ambiguous_returns_same_amount_twice(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000), kret("K-1", -2000, odate=d(2026, 11, 11))]
    c = [csale("K-1"), cret("K-1", -2000), cret("K-1", -2000)]
    res = run(tmp_path, k, c)
    amb = [i for i in res.items if i.status == "Уточнить"]
    assert len(amb) == 1 and len(amb[0].k) == 2 and len(amb[0].c) == 2


def test_same_order_number_in_different_stores(tmp_path):
    k = [ksale("K-1", store="А"), ksale("K-1", store="Б", amount=20000, fee=2000, paid=18000)]
    c = [csale("K-1", store="Б", amount=20000, fee=2000, paid=18000), csale("K-1", store="А")]
    res = run(tmp_path, k, c)
    assert {(i.store, i.status) for i in res.items} == {("А", "Сходится"), ("Б", "Сходится")}


def test_row_permutation_gives_same_result(tmp_path):
    k = list(make_sample.kaspi) + [kret("K-1001", -5000, store="Магазин А")]
    c = list(make_sample.onec)
    base = sig(run(tmp_path, k, c))
    rnd = random.Random(7)
    for n in range(5):
        k2, c2 = k[:], c[:]
        rnd.shuffle(k2)
        rnd.shuffle(c2)
        sub = tmp_path / f"p{n}"
        sub.mkdir()
        assert sig(run(sub, k2, c2)) == base


# ------------------------------------------------------------ 2. период и статусы

@pytest.mark.parametrize("args, msg", [
    (["--from", "2026-11-25", "--to", "2026-11-01"], "позже конца"),
    (["--from", "2026-13-01", "--to", "2026-11-25"], "неверная дата"),
    (["--from", "2026-11-01", "--to", "2026-11-25", "--payout-days", "-1"], "отрицательным"),
])
def test_bad_period_args_rejected(tmp_path, capsys, args, msg):
    k = save(tmp_path / "k.xlsx", KH, make_sample.kaspi)
    c = save(tmp_path / "c.xlsx", CH, make_sample.onec)
    try:
        code = rc.main([k, c, "--out", str(tmp_path / "r.xlsx")] + args)
    except SystemExit as e:   # argparse
        code = e.code
    assert code == 2
    assert msg in capsys.readouterr().err


def _unpaid(issued, odate=None):
    return [ksale("K-1", odate=odate or issued, issued=issued, paid_date=None, paid=None)], \
           [csale("K-1", ddate=issued, fee=0, paid_date=None, paid=None)]


def test_due_on_start_boundary_is_covered(tmp_path):
    # заказ и выдача 09.11, срок при 0 днях = 09.11 = начало выписки -> покрыт
    k, c = _unpaid(d(2026, 11, 9))
    it = run(tmp_path, k, c, st_from=d(2026, 11, 9), payout_days=0).items[0]
    assert it.status == "Проверить" and it.issues[0].reason == "Выдан, нет зачисления"


def test_unpaid_operation_before_period_is_excluded(tmp_path):
    k, c = _unpaid(d(2026, 10, 27))   # дата операции 27.10 вне периода 01.11–25.11
    res = run(tmp_path, k, c)
    assert res.items == [] and len(res.excluded) == 1


def test_due_before_statement_start():
    # Операция в периоде по дате заказа, но выписка начинается позже срока выплаты.
    # При текущих правилах такое возможно, если период отчёта уже, чем период выписки;
    # проверяем само правило классификации.
    it = rc.Item("М", "K-1", "sale")
    k = rc.Row("Kaspi", "k", "S", 2, dict(store="М", order="K-1", date=d(2026, 11, 2), status="Выдан",
                                          issued=d(2026, 11, 2), type="Продажа", amount=Decimal(100),
                                          fee=Decimal(10), paid_date=None, paid=None))
    c = rc.Row("1С", "c", "S", 2, dict(store="М", order="K-1", date=d(2026, 11, 2), type="Реализация",
                                       amount=Decimal(100), fee=Decimal(0), paid_date=None, paid=None))
    it.k, it.c = [k], [c]
    period = (d(2026, 11, 1), d(2026, 11, 30))
    statement = (d(2026, 11, 10), d(2026, 11, 30))
    rc.classify(it, period, statement, 3)   # срок 05.11 < начала выписки 10.11
    assert it.issues[0].reason == "Выписка не покрывает дату"
    assert rc._final_status(it) == "Уточнить"


def test_due_on_end_boundary_and_after(tmp_path):
    k, c = _unpaid(d(2026, 11, 22))            # срок 25.11 = конец периода
    assert run(tmp_path, k, c).items[0].status == "Проверить"
    k, c = _unpaid(d(2026, 11, 23))            # срок 26.11 > конца
    it = run(tmp_path, k, c).items[0]
    assert it.status == "Ожидание" and it.issues[0].reason == "Срок выплаты после конца выписки"


def test_operation_date_period_boundaries(tmp_path):
    rows_k = [ksale("A", odate=d(2026, 11, 1), issued=d(2026, 11, 1), paid_date=d(2026, 11, 2), paid=9000),
              ksale("B", odate=d(2026, 11, 25), issued=d(2026, 11, 25), paid_date=d(2026, 11, 25)),
              ksale("C", odate=d(2026, 10, 31), issued=d(2026, 10, 31), paid_date=d(2026, 11, 1)),
              ksale("D", odate=d(2026, 11, 26), issued=d(2026, 11, 26), paid_date=d(2026, 11, 26))]
    # Даты 1С согласованы с Kaspi: после d598053 продажа отбирается по датам обеих сторон,
    # и прежние даты-заглушки 1С (06.11/07.11) втягивали заказ D от 26.11 в ноябрь.
    rows_c = [csale(r[1], ddate=r[4], paid_date=r[8]) for r in rows_k]
    res = run(tmp_path, rows_k, rows_c)
    # C: заказ 31.10, но зачисление 01.11 — внутри периода. Раньше (73aa8ce) тест ждал, что
    # C исключён по дате заказа; это закрепляло ошибку: октябрьский заказ с ноябрьской
    # выплатой пропадал из ноябрьской сверки.
    assert sorted(i.order for i in res.items) == ["A", "B", "C"]
    assert sorted(i.order for i in res.excluded) == ["D"]


def test_return_after_month_close_is_excluded(tmp_path):
    k = [ksale("K-1"), kret("K-1", -2000, odate=d(2026, 12, 3))]
    c = [csale("K-1")]
    res = run(tmp_path, k, c, st_to=d(2026, 11, 30))
    assert [(i.op, i.status) for i in res.items] == [("sale", "Сходится")]
    assert [i.op for i in res.excluded] == ["return"]


@pytest.mark.parametrize("change, reason", [
    (dict(issued=None, paid_date=None, paid=None), "Пустая дата выдачи"),
    (dict(status="Отменён"), "Незнакомый статус выдачи"),
    (dict(issued=d(2026, 11, 4)), "Противоречивые даты"),            # выдан раньше заказа 05.11
    (dict(paid_date=d(2026, 11, 5)), "Противоречивые даты"),          # зачислено раньше выдачи 06.11
    (dict(status="В пути", issued=d(2026, 11, 6)), "Противоречивые даты"),
])
def test_bad_delivery_data_gives_clarify(tmp_path, change, reason):
    base = dict(order="K-1")
    base.update(change)
    res = run(tmp_path, [ksale(**base)], [csale("K-1")])
    it = res.items[0]
    assert it.status == "Уточнить" and it.issues[0].reason == reason


def test_money_in_1c_but_kaspi_in_transit(tmp_path):
    k = [ksale("K-1", status="В пути", issued=None, paid_date=None, paid=None)]
    res = run(tmp_path, k, [csale("K-1")])
    it = res.items[0]
    assert it.status == "Уточнить" and "В пути" in it.issues[0].reason


# ------------------------------------------------------------ 3. безопасный импорт

def test_column_order_does_not_matter(tmp_path):
    order_k = [9, 3, 0, 7, 1, 5, 2, 8, 4, 6]
    order_c = [7, 0, 6, 1, 5, 2, 4, 3]
    k = save(tmp_path / "k.xlsx", KH, make_sample.kaspi, cols_order=order_k)
    c = save(tmp_path / "c.xlsx", CH, make_sample.onec, cols_order=order_c)
    reordered = rc.reconcile(k, c, **P)
    original = rc.reconcile(save(tmp_path / "k2.xlsx", KH, make_sample.kaspi),
                            save(tmp_path / "c2.xlsx", CH, make_sample.onec), **P)
    assert sig(reordered) == sig(original)
    assert [(i.rows_k, i.rows_c) for i in reordered.items] == [(i.rows_k, i.rows_c) for i in original.items]


@pytest.mark.parametrize("mutate, msg", [
    (lambda h: h[:-1], "нет обязательных колонок"),
    (lambda h: h[:-1] + [h[0]], "повторяются заголовки"),
])
def test_bad_headers_rejected(tmp_path, mutate, msg):
    hdr = mutate(list(KH))
    wb = Workbook()
    wb.active.append(hdr)
    wb.save(tmp_path / "k.xlsx")
    c = save(tmp_path / "c.xlsx", CH, make_sample.onec)
    with pytest.raises(rc.InputError, match=msg):
        rc.reconcile(str(tmp_path / "k.xlsx"), c, **P)


def test_headers_with_extra_spaces_accepted(tmp_path):
    hdr = ["  " + h.replace(", ", ",  ") + " " for h in KH]
    k = save(tmp_path / "k.xlsx", hdr, make_sample.kaspi)
    c = save(tmp_path / "c.xlsx", CH, make_sample.onec)
    assert len(rc.reconcile(k, c, **P).items) == 11


def test_wrong_sheet_missing_and_corrupt_files(tmp_path):
    k = save(tmp_path / "k.xlsx", KH, make_sample.kaspi, title="Kaspi")
    c = save(tmp_path / "c.xlsx", CH, make_sample.onec)
    with pytest.raises(rc.InputError, match="нет листа «Заказы»"):
        rc.reconcile(k, c, **P, kaspi_sheet="Заказы")
    with pytest.raises(rc.InputError, match="файл не найден"):
        rc.reconcile(str(tmp_path / "nope.xlsx"), c, **P)
    bad = tmp_path / "bad.xlsx"
    bad.write_bytes(b"not a zip")
    with pytest.raises(rc.InputError, match="не открывается как XLSX"):
        rc.reconcile(str(bad), c, **P)
    wb = Workbook()
    wb.create_sheet("Второй")
    wb.save(tmp_path / "two.xlsx")
    with pytest.raises(rc.InputError, match="несколько листов"):
        rc.reconcile(str(tmp_path / "two.xlsx"), c, **P)


def test_supported_text_number_and_date_are_parsed(tmp_path):
    k = [["М", "K-1", "05.11.2026", "Выдан", "2026-11-06", "Продажа", "10 000,00", "1000", "07.11.2026", "9 000.00"]]
    res = run(tmp_path, k, [csale("K-1")])
    assert res.items[0].status == "Сходится"


@pytest.mark.parametrize("col, value, field_name", [
    (6, "10к", "Сумма, ₸"),
    (2, "5 ноября", "Дата заказа"),
    (7, True, "Комиссия, ₸"),
])
def test_bad_cell_is_diagnosed_not_skipped(tmp_path, col, value, field_name):
    row = ksale("K-1")
    row[col] = value
    res = run(tmp_path, [row], [csale("K-1")])
    [it] = res.items
    assert it.status == "Уточнить"
    det = it.issues[0].detail
    assert "k.xlsx" in det and "лист «Sheet»" in det and "строка 2" in det and f"«{field_name}»" in det


def test_empty_store_or_order_is_diagnosed(tmp_path):
    row = ksale("K-1")
    row[0] = "   "
    res = run(tmp_path, [row], [csale("K-1")])
    statuses = sorted(i.status for i in res.items)
    assert statuses == ["Проверить", "Уточнить"]   # строка с пустым магазином + «Нет в Kaspi»
    assert any("«Магазин»: пусто" in i.issues[0].detail for i in res.items)


def test_identifiers_trimmed_leading_zeros_kept(tmp_path):
    k = [ksale(" 007 ", store=" М ")]
    c = [csale("007", store="М")]
    res = run(tmp_path, k, c)
    assert [(i.store, i.order, i.status) for i in res.items] == [("М", "007", "Сходится")]
    res = run(tmp_path, [ksale("007")], [csale("7")])
    assert len(res.items) == 2    # 007 и 7 — разные номера


# ------------------------------------------------------------ 4. независимые поля и деньги

def test_all_differences_reported(tmp_path):
    res = run(tmp_path, [ksale("K-1", amount=10000, fee=1000, paid=9000)],
              [csale("K-1", amount=11000, fee=500, paid=8000)])
    reasons = [i.reason for i in res.items[0].issues]
    assert reasons == ["Сумма продажи расходится", "Комиссия расходится", "Зачисление расходится"]


def test_incompatible_operation_types(tmp_path):
    res = run(tmp_path, [ksale("K-1")], [cret("K-1", -10000)])
    assert all(i.status != "Сходится" for i in res.items)
    res = run(tmp_path, [ksale("K-1")[:5] + ["Обмен"] + ksale("K-1")[6:]], [csale("K-1")])
    assert any(i.issues and i.issues[0].reason == "Незнакомый тип операции" for i in res.items)
    res = run(tmp_path, [ksale("K-1", amount=-10000)], [csale("K-1", amount=-10000)])
    assert res.items[0].issues[0].reason == "Знак суммы не соответствует типу операции"


def test_empty_is_not_zero(tmp_path):
    res = run(tmp_path, [ksale("K-1", fee=None, paid=10000)], [csale("K-1", fee=0, paid=10000)])
    it = res.items[0]
    assert it.status == "Уточнить" and it.issues[0].reason == "Пустое значение: Комиссия"


def test_tolerance_uses_exact_money():
    # 2,14 − 1,14 = 1,00: в float это 1.0000000000000002 и выходило за допуск.
    assert rc.parse_money(2.14) - rc.parse_money(1.14) == Decimal("1.00")
    assert not rc._diff(rc.parse_money(1.14), rc.parse_money(2.14))


def test_tolerance_in_reconcile_and_fraction_kept_in_excel(tmp_path):
    k = [ksale("K-1", fee=1.14, paid=9998.86), ksale("K-2", fee=1.14, paid=9998.86)]
    c = [csale("K-1", fee=2.14, paid=9998.86), csale("K-2", fee=3.69, paid=9998.86)]
    kp = save(tmp_path / "k.xlsx", KH, k)
    cp = save(tmp_path / "c.xlsx", CH, c)
    out = tmp_path / "r.xlsx"
    assert rc.main([kp, cp, "--from", "2026-11-01", "--to", "2026-11-25", "--out", str(out)]) == 0
    ws = load_workbook(out)["Строки"]
    rows = {r[1]: r for r in ws.iter_rows(min_row=2, values_only=True)}
    assert rows["K-1"][6] == "Сходится"
    assert rows["K-2"][6] == "Проверить" and abs(rows["K-2"][9] - 2.55) < 1e-9


def test_summary_separates_kinds(tmp_path):
    k = save(tmp_path / "k.xlsx", KH, make_sample.kaspi)
    c = save(tmp_path / "c.xlsx", CH, make_sample.onec)
    out = tmp_path / "r.xlsx"
    rc.main([k, c, "--from", "2026-11-01", "--to", "2026-11-25", "--out", str(out)])
    ws = load_workbook(out)["Сводка"]
    hdr_row = next(i for i, r in enumerate(ws.iter_rows(values_only=True), 1) if r[0] == "Магазин")
    data = {r[0]: r for r in ws.iter_rows(min_row=hdr_row + 1, values_only=True)}
    # Магазин Г: подтверждённые ожидаемые выплаты 40 725 отдельно от 34 390 при неизвестном
    # статусе (раньше тест закреплял их сумму 75 115), комиссия 950, возвратов нет
    g = data["Магазин Г"]
    assert (g[4], g[5], g[6], g[7]) == (40725, 34390, 950, 0)
    assert data["Магазин Б"][6] == 9600 and data["Магазин Б"][7] == 13200
    assert data["Магазин В"][8] == 29000
    assert any("нельзя складывать" in str(r[0]) for r in ws.iter_rows(max_row=8, values_only=True))


# ------------------------------------------------------------ 5. защита входных файлов и запись

def test_report_path_cannot_overwrite_input(tmp_path, capsys):
    k = save(tmp_path / "k.xlsx", KH, make_sample.kaspi)
    c = save(tmp_path / "c.xlsx", CH, make_sample.onec)
    before = (tmp_path / "c.xlsx").read_bytes()
    for out in (k, c, str(tmp_path / "." / "c.xlsx")):
        assert rc.main([k, c, "--from", "2026-11-01", "--to", "2026-11-25", "--out", out]) == 2
    assert "совпадает с входным файлом" in capsys.readouterr().err
    assert (tmp_path / "c.xlsx").read_bytes() == before


def test_fast_writer_equals_naive_writer(tmp_path):
    k = save(tmp_path / "k.xlsx", KH, make_sample.kaspi)
    c = save(tmp_path / "c.xlsx", CH, make_sample.onec)
    res = rc.reconcile(k, c, **P)
    rc.write_report(res, tmp_path / "fast.xlsx")
    rc.write_report(res, tmp_path / "naive.xlsx", naive=True)
    a, b = load_workbook(tmp_path / "fast.xlsx"), load_workbook(tmp_path / "naive.xlsx")
    for name in a.sheetnames:
        va = [[(c.value, c.fill.fgColor.rgb, c.number_format) for c in r] for r in a[name].iter_rows()]
        vb = [[(c.value, c.fill.fgColor.rgb, c.number_format) for c in r] for r in b[name].iter_rows()]
        assert va == vb, name
