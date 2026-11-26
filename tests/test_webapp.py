"""Проверки веб-приложения на вымышленных XLSX: аккаунты, доступ, сверка, ошибки файлов, демо = CLI."""
import hashlib
import io
import logging
import os
import re
import subprocess
import sys
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import bench  # noqa: E402
import make_sample  # noqa: E402
import reconcile as engine  # noqa: E402
from test_reconcile import CH, KH, csale, ksale, save  # noqa: E402
from webapp import create_app  # noqa: E402

PW = "Proverka2026"
SAMPLES = {"kaspi": ROOT / "kaspi_sample.xlsx", "onec": ROOT / "1c_sample.xlsx"}


@pytest.fixture
def app(tmp_path):
    return create_app(str(tmp_path / "data"), testing=True)


def csrf(client):
    client.get("/login")
    with client.session_transaction() as s:
        return s["csrf"]


def post(client, url, data=None, **kw):
    data = dict(data or {})
    data.setdefault("csrf", csrf(client))
    return client.post(url, data=data, **kw)


def register(client, email="buh@example.kz", pw=PW):
    r = post(client, "/register", {"email": email, "password": pw, "password2": pw})
    assert r.status_code == 302, r.get_data(as_text=True)
    page = client.get("/registered").get_data(as_text=True)
    return re.search(r'id="recovery-code">([A-Z0-9-]+)<', page).group(1)


def login(client, email="buh@example.kz", pw=PW):
    return post(client, "/login", {"email": email, "password": pw})


def upload(client, kaspi=SAMPLES["kaspi"], onec=SAMPLES["onec"], frm="2026-11-01", to="2026-11-25", **extra):
    data = {"from": frm, "to": to}
    if kaspi is not None:
        data["kaspi"] = (open(kaspi, "rb") if not isinstance(kaspi, tuple) else kaspi[0],
                         kaspi[1] if isinstance(kaspi, tuple) else os.path.basename(kaspi))
    if onec is not None:
        data["onec"] = (open(onec, "rb") if not isinstance(onec, tuple) else onec[0],
                        onec[1] if isinstance(onec, tuple) else os.path.basename(onec))
    data.update(extra)
    return post(client, "/app/run", data, content_type="multipart/form-data")


def sha(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


# ------------------------------------------------------------ главная и демо

def test_landing_texts_and_buttons(app):
    html = app.test_client().get("/").get_data(as_text=True)
    assert "Сверка Kaspi и 1С по всем магазинам" in html
    assert "Загрузите две выгрузки и сразу увидите, какие выплаты, комиссии и возвраты требуют проверки." in html
    assert ">Войти<" in html and "Попробовать на примере" in html
    assert "локально" in html and "Данные вымышлены" in html


def test_demo_matches_cli_report(app, tmp_path):
    out = tmp_path / "cli.xlsx"
    p = subprocess.run([sys.executable, str(ROOT / "reconcile.py"), str(SAMPLES["kaspi"]), str(SAMPLES["onec"]),
                        "--from", "2026-11-01", "--to", "2026-11-25", "--out", str(out)], capture_output=True)
    assert p.returncode == 0
    wb = load_workbook(out)
    cli_rows = {(r[0], r[1]): (r[6], r[7], Decimal(str(r[9] or 0)))
                for r in wb["Строки"].iter_rows(min_row=2, values_only=True)}
    assert len(cli_rows) == 11
    with app.test_request_context():
        res = engine.result_to_dict(engine.run_files(str(SAMPLES["kaspi"]), str(SAMPLES["onec"]),
                                                     date(2026, 11, 1), date(2026, 11, 25)))
    web_rows = {(i["store"], i["order"]): (i["status"], "; ".join(i["reasons"]), Decimal(i["amount"]))
                for i in res["items"]}
    assert web_rows == {k: (s, r or "", a) for k, (s, r, a) in cli_rows.items()}
    # сводка: те же суммы по видам
    summ = list(wb["Сводка"].iter_rows(values_only=True))
    h = next(i for i, r in enumerate(summ) if r[0] == "Магазин")
    cli_sum = {r[0]: [Decimal(str(v)) for v in r[4:9]] for r in summ[h + 1:]}
    web_sum = {s["store"]: [Decimal(s["kinds"][k]) for k in engine.SUM_KINDS] for s in res["stores"]}
    assert web_sum == cli_sum
    # и страница демо показывает все 11 строк с теми же статусами
    html = app.test_client().get("/demo?status=all").get_data(as_text=True)
    for (store, order), (status, _, _) in cli_rows.items():
        assert re.search(rf"<td>{order}</td>.*?status-{status.lower()}", html, re.S)


def test_demo_filters_and_download_without_account(app):
    c = app.test_client()
    html = c.get("/demo").get_data(as_text=True)
    assert "Демо: данные вымышлены" in html and "Найдено строк: 7" in html
    assert "Найдено строк: 4" in c.get("/demo?store=Магазин Г&status=all").get_data(as_text=True)
    assert "Найдено строк: 1" in c.get("/demo?q=4002&status=all").get_data(as_text=True)
    assert "Найдено строк: 2" in c.get("/demo?status=Сходится").get_data(as_text=True)
    r = c.get("/demo/report.xlsx")
    assert r.status_code == 200
    assert load_workbook(io.BytesIO(r.data)).sheetnames == ["Сводка", "Строки", "Поля и допущения"]


# ------------------------------------------------------------ аккаунты

def test_full_user_journey_and_logout_blocks_old_links(app):
    c = app.test_client()
    assert c.get("/app").status_code == 302
    register(c)
    r = c.get("/login?email=buh@example.kz")
    assert 'value="buh@example.kz"' in r.get_data(as_text=True)
    assert login(c).headers["Location"].endswith("/app")
    assert "Новая сверка" in c.get("/app").get_data(as_text=True)
    r = upload(c)
    assert r.status_code == 302
    run_url = r.headers["Location"]
    page = c.get(run_url).get_data(as_text=True)
    assert "Результат сверки" in page and "Найдено строк: 7" in page
    rep = c.get(run_url + "/report.xlsx")
    assert rep.status_code == 200 and load_workbook(io.BytesIO(rep.data)).sheetnames[0] == "Сводка"
    post(c, "/logout")
    assert c.get(run_url).status_code == 302
    assert c.get(run_url + "/report.xlsx").status_code == 302
    assert c.get("/app").status_code == 302


def test_old_session_cookie_rejected_after_logout(app):
    c = app.test_client()
    register(c)
    login(c)
    cookie = c.get_cookie("session").value
    post(c, "/logout")
    c2 = app.test_client()
    c2.set_cookie("session", cookie)
    assert c2.get("/app").status_code == 302


def test_login_errors_keep_email(app):
    c = app.test_client()
    r = post(c, "/login", {"email": "", "password": ""})
    t = r.get_data(as_text=True)
    assert "Введите электронную почту." in t and "Введите пароль." in t
    register(c)
    r = post(c, "/login", {"email": "buh@example.kz", "password": "wrong-pass-1"})
    t = r.get_data(as_text=True)
    assert "Неверная почта или пароль" in t and 'value="buh@example.kz"' in t


def test_login_rate_limited(app):
    c = app.test_client()
    register(c)
    for _ in range(5):
        post(c, "/login", {"email": "buh@example.kz", "password": "wrong-pass-1"})
    t = login(c).get_data(as_text=True)
    assert "Слишком много неудачных попыток" in t


def test_registration_validation_and_duplicate(app):
    c = app.test_client()
    t = c.get("/register").get_data(as_text=True)
    assert "не короче 10 символов" in t and "только на этом компьютере" in t
    t = post(c, "/register", {"email": "x@example.kz", "password": "short1", "password2": "short1"}).get_data(as_text=True)
    assert "Пароль не подходит" in t
    t = post(c, "/register", {"email": "x@example.kz", "password": PW, "password2": PW + "x"}).get_data(as_text=True)
    assert "Пароли не совпадают" in t
    register(c, "x@example.kz")
    t = post(c, "/register", {"email": "X@Example.kz", "password": PW, "password2": PW}).get_data(as_text=True)
    assert "уже есть" in t


def test_recovery_code_one_time_and_ends_sessions(app):
    c = app.test_client()
    code = register(c)
    login(c)
    other = app.test_client()
    login(other)
    new_pw = "NovyiParol2027"
    t = post(app.test_client(), "/recover", {"email": "buh@example.kz", "code": code.lower(),
                                             "password": new_pw, "password2": new_pw}).get_data(as_text=True)
    assert "Пароль изменён" in t
    assert other.get("/app").status_code == 302                 # прежние входы завершены
    assert login(app.test_client(), pw=PW).status_code == 400   # старый пароль не подходит
    assert login(app.test_client(), pw=new_pw).status_code == 302
    t = post(app.test_client(), "/recover", {"email": "buh@example.kz", "code": code,
                                             "password": PW, "password2": PW}).get_data(as_text=True)
    assert "не подходят" in t                                    # код одноразовый


def test_change_password(app):
    c = app.test_client()
    register(c)
    login(c)
    new_pw = "SmenaParolya77"
    t = post(c, "/account", {"current": PW, "password": new_pw, "password2": new_pw}).get_data(as_text=True)
    assert "Пароль изменён" in t
    post(c, "/logout")
    assert login(c, pw=new_pw).status_code == 302


def test_other_users_result_is_not_accessible(app):
    a, b = app.test_client(), app.test_client()
    register(a, "a@example.kz")
    register(b, "b@example.kz")
    login(a, "a@example.kz")
    login(b, "b@example.kz")
    run_url = upload(a).headers["Location"]
    assert b.get(run_url).status_code == 404
    assert b.get(run_url + "/report.xlsx").status_code == 404


def test_post_without_csrf_rejected(app):
    c = app.test_client()
    assert c.post("/login", data={"email": "a@b.kz", "password": "x"}).status_code == 400


def test_password_not_logged(app, caplog):
    caplog.set_level(logging.DEBUG)
    c = app.test_client()
    register(c)
    login(c)
    assert PW not in caplog.text


# ------------------------------------------------------------ рабочий экран и ошибки файлов

@pytest.fixture
def user(app):
    c = app.test_client()
    register(c)
    login(c)
    return c


def test_missing_file(user):
    t = upload(user, onec=None).get_data(as_text=True)
    assert "Не выбран файл: «Выгрузка 1С»" in t
    assert "Выбран файл: <strong>kaspi_sample.xlsx</strong>" in t   # Kaspi выбирать заново не нужно
    r = upload(user, kaspi=None)                                    # досылаем только 1С
    assert r.status_code == 302


def test_wrong_format_and_corrupt(user, tmp_path):
    t = upload(user, onec=(io.BytesIO(b"a;b"), "1c.csv")).get_data(as_text=True)
    assert "не Excel .xlsx" in t and "Выберите заново: Выгрузка 1С" in t
    t = upload(user, onec=(io.BytesIO(b"not a zip"), "1c.xlsx")).get_data(as_text=True)
    assert "не открывается как Excel" in t and "Выберите заново: Выгрузка 1С" in t


def test_missing_columns(user, tmp_path):
    wb = Workbook()
    wb.active.append(CH[:-1])
    p = tmp_path / "bad.xlsx"
    wb.save(p)
    t = upload(user, onec=p).get_data(as_text=True)
    assert "нет обязательных колонок: Поступило, ₸" in t


def test_multi_sheet_choice_without_reupload(user, tmp_path):
    wb = load_workbook(SAMPLES["kaspi"])
    wb.active.title = "Заказы"
    wb.create_sheet("Справка")
    wb.move_sheet("Справка", offset=-1)
    p = tmp_path / "kaspi_two.xlsx"
    wb.save(p)
    t = upload(user, kaspi=p).get_data(as_text=True)
    assert "несколько листов" in t and '<option>Заказы</option>' in t
    r = upload(user, kaspi=None, onec=None, kaspi_sheet="Заказы")
    assert r.status_code == 302
    assert "Найдено строк: 7" in user.get(r.headers["Location"]).get_data(as_text=True)


def test_dates_errors_keep_form(user):
    t = upload(user, frm="2026-11-25", to="2026-11-01").get_data(as_text=True)
    assert "Дата начала сверки позже даты конца" in t
    assert 'value="2026-11-25"' in t and "файлы выбирать заново не нужно" in t
    assert upload(user, kaspi=None, onec=None, frm="2026-11-01", to="2026-11-25").status_code == 302
    t = upload(user, stmt_from="2026-11-30", stmt_to="2026-11-01").get_data(as_text=True)
    assert "Начало банковской выписки позже её конца" in t


def test_empty_period_and_no_discrepancies(user, tmp_path):
    r = upload(user, frm="2025-01-01", to="2025-01-31")
    assert "За выбранный период операций нет" in user.get(r.headers["Location"]).get_data(as_text=True)
    k = save(tmp_path / "k.xlsx", KH, [ksale("K-1")])
    c = save(tmp_path / "c.xlsx", CH, [csale("K-1")])
    r = upload(user, kaspi=k, onec=c, frm="2026-11-01", to="2026-11-30")
    assert "Расхождений не найдено" in user.get(r.headers["Location"]).get_data(as_text=True)


def test_row_diagnostics_shown(user, tmp_path):
    row = ksale("K-1")
    row[6] = "10к"
    k = save(tmp_path / "k.xlsx", KH, [row])
    c = save(tmp_path / "c.xlsx", CH, [csale("K-1")])
    r = upload(user, kaspi=k, onec=c, frm="2026-11-01", to="2026-11-30")
    t = user.get(r.headers["Location"]).get_data(as_text=True)
    assert "не удалось прочитать: 1" in t and "строка 2" in t and "«Сумма, ₸»" in t


def test_two_runs_isolated_inputs_untouched_tmp_cleaned(app, user, tmp_path):
    before = {k: sha(p) for k, p in SAMPLES.items()}
    r1 = upload(user).headers["Location"]
    k = save(tmp_path / "k.xlsx", KH, [ksale("K-1")])
    c = save(tmp_path / "c.xlsx", CH, [csale("K-1")])
    r2 = upload(user, kaspi=k, onec=c, frm="2026-11-01", to="2026-11-30").headers["Location"]
    assert r1 != r2
    assert "Найдено строк: 7" in user.get(r1).get_data(as_text=True)
    assert "Найдено строк: 0" in user.get(r2).get_data(as_text=True)
    rep1 = load_workbook(io.BytesIO(user.get(r1 + "/report.xlsx").data))["Строки"].max_row
    rep2 = load_workbook(io.BytesIO(user.get(r2 + "/report.xlsx").data))["Строки"].max_row
    assert (rep1, rep2) == (12, 2)
    assert {k: sha(p) for k, p in SAMPLES.items()} == before
    leftovers = [f for _, _, fs in os.walk(app.store.tmp_dir) for f in fs]
    assert leftovers == []
    # после ошибки, которую нельзя исправить без нового файла, временные файлы тоже удаляются
    upload(user, onec=(io.BytesIO(b"bad"), "1c.xlsx"))
    post(user, "/app/clear")
    assert [f for _, _, fs in os.walk(app.store.tmp_dir) for f in fs] == []


def test_ten_thousand_rows(user, tmp_path):
    k, c = tmp_path / "k10k.xlsx", tmp_path / "c10k.xlsx"
    bench.gen(10000, str(k), str(c))
    r = upload(user, kaspi=k, onec=c, frm="2026-11-01", to="2026-11-25")
    assert r.status_code == 302
    url = r.headers["Location"]
    page = user.get(url + "?status=all").get_data(as_text=True)
    assert "Найдено строк: 10000" in page and "Страница 1 из 200" in page
    assert "Найдено строк: 1" in user.get(url + "?status=all&q=K-000123").get_data(as_text=True)
    t = user.get(url + "?status=all&store=Магазин 7&page=3").get_data(as_text=True)
    assert "Страница 3 из" in t
    rep = user.get(url + "/report.xlsx")
    assert rep.status_code == 200
    assert load_workbook(io.BytesIO(rep.data), read_only=True)["Строки"].max_row == 10001
