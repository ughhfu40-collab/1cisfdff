"""Локальная сверка заказов Магазина на Kaspi.kz с данными 1С.
Работает только с файлами на диске: без кабинетов, банков и облака.

Запуск:
  python reconcile.py kaspi.xlsx 1c.xlsx --from 2026-11-01 --to 2026-11-25 [--payout-days 3]

--from/--to   период банковской выписки, которую бухгалтер загрузил в 1С;
--payout-days ГИПОТЕЗА: через сколько дней после выдачи Kaspi зачисляет деньги.
              Реальный срок взять из договора магазина с Kaspi.
"""
import argparse
from collections import defaultdict
from datetime import date, datetime, timedelta
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

TOLERANCE = 1  # ₸, допуск на округление
FILLS = {"Проверить": "F8D7DA", "Уточнить": "FFE5B4", "Ожидание": "FFF3CD", "Сходится": "D4EDDA"}


def as_date(v):
    return v.date() if isinstance(v, datetime) else v


def load_kaspi(path):
    rows = list(load_workbook(path, data_only=True).active.iter_rows(values_only=True))[1:]
    out = {}
    for r in rows:
        if not r or not r[1]:
            continue
        store, order, odate, status, issued, typ, amount, fee, pdate, paid = r[:10]
        out[(store, order)] = dict(store=store, order=order, date=as_date(odate),
                                   status=status, issued=as_date(issued), type=typ,
                                   amount=amount or 0, fee=fee or 0,
                                   paid_date=as_date(pdate), paid=paid)
    return out


def load_1c(path):
    rows = list(load_workbook(path, data_only=True).active.iter_rows(values_only=True))[1:]
    out = {}
    for r in rows:
        if not r or not r[1]:
            continue
        store, order, ddate, typ, amount, fee, pdate, paid = r[:8]
        out[(store, order)] = dict(store=store, order=order, date=as_date(ddate), type=typ,
                                   amount=amount or 0, fee=fee or 0,
                                   paid_date=as_date(pdate), paid=paid)
    return out


def classify(k, c, st_from, st_to, payout_days):
    """Возвращает (статус, причина, подробности, сумма под вопросом в ₸)."""
    if k and not c:
        if k["type"] == "Возврат":
            return ("Проверить", "Возврат не проведён в 1С",
                    "Возврат есть в Kaspi, в 1С документа нет", abs(k["paid"] or k["amount"]))
        return "Проверить", "Нет в 1С", "Заказ есть в Kaspi, в 1С нет", k["amount"]
    if c and not k:
        return "Проверить", "Нет в Kaspi", "Есть в 1С, нет в Kaspi: дубль или ошибка номера?", c["amount"]
    if abs(k["amount"] - c["amount"]) > TOLERANCE:
        return ("Проверить", "Сумма продажи", f"Kaspi {k['amount']:_} vs 1С {c['amount']:_}",
                abs(k["amount"] - c["amount"]))

    net = k["amount"] - k["fee"]
    if k["type"] == "Продажа" and k["paid"] is None:
        if not k["status"]:
            return ("Уточнить", "Неизвестен статус выдачи",
                    "Нет статуса выдачи: нельзя решить, ждать ли деньги", net)
        if k["status"] == "В пути":
            days = (st_to - k["date"]).days
            return ("Ожидание", "Заказ не выдан",
                    f"В пути {days} дн.: деньги до выдачи не ожидаются", 0)
        if k["status"] == "Выдан":
            due = k["issued"] + timedelta(days=payout_days)
            if due <= st_to:
                return ("Проверить", "Выдан, нет зачисления",
                        f"Выдан {k['issued']:%d.%m}, ожидали до {due:%d.%m}, выписка по {st_to:%d.%m}", net)
            return ("Ожидание", "Срок выплаты после конца выписки",
                    f"Выдан {k['issued']:%d.%m}, срок {due:%d.%m} позже конца выписки {st_to:%d.%m}", 0)

    if k["paid"] is not None:
        if abs(k["fee"] - c["fee"]) > TOLERANCE:
            return ("Проверить", "Комиссия расходится",
                    f"Kaspi {k['fee']:_} vs 1С {c['fee']:_}", abs(k["fee"] - c["fee"]))
        if c["paid"] is None or abs(k["paid"] - c["paid"]) > TOLERANCE:
            return ("Проверить", "Зачисление расходится",
                    f"Kaspi {k['paid']:_} vs 1С {c['paid']}", abs(k["paid"] - (c["paid"] or 0)))
    return "Сходится", "", "", 0


def autosize(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("kaspi")
    ap.add_argument("onec")
    ap.add_argument("--from", dest="st_from", required=True)
    ap.add_argument("--to", dest="st_to", required=True)
    ap.add_argument("--payout-days", type=int, default=3)
    a = ap.parse_args()
    st_from, st_to = date.fromisoformat(a.st_from), date.fromisoformat(a.st_to)
    k, c = load_kaspi(a.kaspi), load_1c(a.onec)

    results = []
    for key in sorted(set(k) | set(c)):
        kr, cr = k.get(key), c.get(key)
        status, reason, detail, amount = classify(kr, cr, st_from, st_to, a.payout_days)
        base = kr or cr
        results.append(dict(store=base["store"], order=base["order"],
                            kaspi_status=(kr or {}).get("status") or "—",
                            status=status, reason=reason, detail=detail.replace("_", " "), amount=amount))

    wb = Workbook()
    # --- Лист 1: сводка для решения
    ss = wb.active
    ss.title = "Сводка"
    ss.append([f"Выписка {st_from:%d.%m.%Y}–{st_to:%d.%m.%Y}. Срок выплаты после выдачи: "
               f"{a.payout_days} дн. (гипотеза). Данные вымышленные."])
    ss.append([])
    ss.append(["Магазин", "Проверить, строк", "Проверить, ₸", "Причины (строк / ₸)",
               "Уточнить статус, строк", "Ожидание, строк"])
    by_store = defaultdict(list)
    for r in results:
        by_store[r["store"]].append(r)
    for store, rows in by_store.items():
        chk = [r for r in rows if r["status"] == "Проверить"]
        reasons = defaultdict(lambda: [0, 0])
        for r in chk:
            reasons[r["reason"]][0] += 1
            reasons[r["reason"]][1] += r["amount"]
        reason_txt = "; ".join(f"{n}: {cnt} / {s:_} ₸".replace("_", " ")
                               for n, (cnt, s) in reasons.items()) or "—"
        ss.append([store, len(chk), sum(r["amount"] for r in chk), reason_txt,
                   sum(r["status"] == "Уточнить" for r in rows),
                   sum(r["status"] == "Ожидание" for r in rows)])
        if chk:
            for cell in ss[ss.max_row][:3]:
                cell.fill = PatternFill("solid", fgColor=FILLS["Проверить"])
    for row in ss.iter_rows(min_row=4):
        row[2].number_format = "# ##0"
        row[3].alignment = Alignment(wrap_text=True, vertical="top")
    ss["A1"].font = Font(italic=True)
    for cell in ss[3]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in {"A": 12, "B": 12, "C": 14, "D": 60, "E": 14, "F": 12}.items():
        ss.column_dimensions[col].width = w

    # --- Лист 2: все строки
    ws = wb.create_sheet("Строки")
    ws.append(["Магазин", "Заказ", "Статус выдачи (Kaspi)", "Результат", "Причина",
               "Подробности", "Сумма под вопросом, ₸"])
    order = {"Проверить": 0, "Уточнить": 1, "Ожидание": 2, "Сходится": 3}
    for r in sorted(results, key=lambda r: (order[r["status"]], r["store"], r["order"])):
        ws.append([r["store"], r["order"], r["kaspi_status"], r["status"], r["reason"],
                   r["detail"], r["amount"] or None])
        for cell in ws[ws.max_row]:
            cell.fill = PatternFill("solid", fgColor=FILLS[r["status"]])
        ws[ws.max_row][6].number_format = "# ##0"
    autosize(ws, {"A": 12, "B": 10, "C": 14, "D": 12, "E": 30, "F": 60, "G": 14})

    # --- Лист 3: что вымышлено и что уточнить
    fs = wb.create_sheet("Поля и допущения")
    fs.append(["Поле в демо", "Файл", "Статус", "Что уточнить у бухгалтера"])
    for row in [
        ("Магазин", "оба", "вымышлено", "Как в выгрузках называется точка/магазин и совпадает ли с 1С"),
        ("Номер заказа", "оба", "вымышлено", "Есть ли номер заказа Kaspi в 1С и в каком поле"),
        ("Статус выдачи, Дата выдачи", "Kaspi", "вымышлено", "Где бухгалтер берёт статус: выгрузка заказов, Аналитика, у клиента?"),
        ("Сумма, Комиссия, Зачислено", "Kaspi", "вымышлено", "Точные названия колонок в выгрузке Kaspi Pay/Магазина"),
        ("Дата зачисления", "Kaspi", "вымышлено", "Есть ли связь зачисления с заказом или только общая сумма за день"),
        ("Комиссия в 1С, Поступило", "1С", "вымышлено", "Из какого отчёта 1С брать: ОСВ по 1274/7210, выписка, свой отчёт"),
        ("Срок выплаты после выдачи", "параметр", "гипотеза: 3 дн.", "Реальный срок по договору магазина с Kaspi"),
        ("Период выписки", "параметр", "задаётся при запуске", "За какой период бухгалтер обычно сверяет"),
        ("Допуск 1 ₸", "параметр", "гипотеза", "Какой допуск на округление считать нормой"),
    ]:
        fs.append(row)
    autosize(fs, {"A": 28, "B": 10, "C": 20, "D": 70})

    wb.save("recon_report.xlsx")

    for r in results:
        print(f"{r['store']:10} {r['order']:7} {r['kaspi_status']:7} {r['status']:10} "
              f"{r['reason']:34} " + f"{r['amount']:>8_}".replace("_", " "))
    print("\nОтчёт: recon_report.xlsx (листы: Сводка, Строки, Поля и допущения)")


if __name__ == "__main__":
    main()
