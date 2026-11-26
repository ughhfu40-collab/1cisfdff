"""Замер записи отчёта на 10 000 вымышленных строк.

Запуск: python bench.py [число_строк]
Сравнивает:
  1) старую версию reconcile.py из базового коммита (если доступен git);
  2) новую версию с прежним способом записи (naive=True);
  3) новую версию с оптимизированной записью.
Проверяет, что (2) и (3) дают одинаковые ячейки отчёта.
"""
import os
import subprocess
import sys
import tempfile
import time
from datetime import date, timedelta

from openpyxl import Workbook, load_workbook

import make_sample
import reconcile as rc

BASE = "f0b1a0968077efb40e3614be50ad430f541b00ea"


def gen(n, kpath, cpath):
    statuses = ["Выдан", "Выдан", "Выдан", "В пути", None]
    k, c = Workbook(), Workbook()
    k.active.append(make_sample.KASPI_HEADER)
    c.active.append(make_sample.ONEC_HEADER)
    start = date(2026, 11, 1)
    for i in range(n):
        od = start + timedelta(days=i % 20)
        st = statuses[i % len(statuses)]
        iss = od + timedelta(days=1) if st == "Выдан" else None
        amt = 10000 + (i % 97) * 100
        fee = amt // 10
        paid = amt - fee if st == "Выдан" and i % 7 else None
        pd = iss + timedelta(days=1) if paid else None
        order = f"K-{i:06d}"
        k.active.append([f"Магазин {i % 30}", order, od, st, iss, "Продажа", amt, fee, pd, paid])
        if i % 50:
            c.active.append([f"Магазин {i % 30}", order, iss or od, "Реализация", amt,
                             fee if paid else 0, pd, (paid - (i % 11 == 0) * 500) if paid else None])
    k.save(kpath)
    c.save(cpath)


def sheet_values(path):
    wb = load_workbook(path)
    return {n: [[(x.value, x.fill.fgColor.rgb, x.number_format) for x in r] for r in wb[n].iter_rows()]
            for n in wb.sheetnames}


def main():
    n = int(sys.argv[1]) if len(sys.argv) > 1 else 10000
    tmp = tempfile.mkdtemp()
    kp, cp = os.path.join(tmp, "k.xlsx"), os.path.join(tmp, "c.xlsx")
    gen(n, kp, cp)
    args = (date(2026, 11, 1), date(2026, 11, 25), 3)

    old = os.path.join(tmp, "old_reconcile.py")
    try:
        src = subprocess.run(["git", "show", f"{BASE}:reconcile.py"], capture_output=True, check=True,
                             cwd=os.path.dirname(os.path.abspath(__file__))).stdout
        with open(old, "wb") as f:
            f.write(src)
        t = time.perf_counter()
        subprocess.run([sys.executable, old, kp, cp, "--from", "2026-11-01", "--to", "2026-11-25"],
                       cwd=tmp, check=True, capture_output=True)
        print(f"Старая версия (базовый коммит), весь запуск: {time.perf_counter() - t:.2f} с")
    except (subprocess.CalledProcessError, FileNotFoundError):
        print("Старая версия: git недоступен, пропущено")

    t = time.perf_counter()
    res = rc.reconcile(kp, cp, *args)
    t_rec = time.perf_counter() - t
    timings = {}
    for naive in (True, False):
        out = os.path.join(tmp, f"r_{naive}.xlsx")
        t = time.perf_counter()
        rc.write_report(res, out, naive=naive)
        timings[naive] = time.perf_counter() - t
    same = sheet_values(os.path.join(tmp, "r_True.xlsx")) == sheet_values(os.path.join(tmp, "r_False.xlsx"))
    print(f"Строк: Kaspi {n}, позиций в отчёте {len(res.items)}, исключено {len(res.excluded)}")
    print(f"Новая версия, импорт+сверка: {t_rec:.2f} с")
    print(f"Запись отчёта, прежний способ (max_row на каждую строку): {timings[True]:.2f} с")
    print(f"Запись отчёта, оптимизированная:                         {timings[False]:.2f} с")
    print(f"Ячейки, заливка и форматы одинаковы: {same}")
    return 0 if same else 1


if __name__ == "__main__":
    sys.exit(main())
