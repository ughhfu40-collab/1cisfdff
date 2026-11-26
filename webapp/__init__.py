"""Локальное веб-приложение сверки Kaspi ↔ 1С поверх движка reconcile.py.

Работает только на этом компьютере (127.0.0.1). Выгрузки и отчёты никуда не отправляются.
"""
import io
import logging
import math
import os
import re
import secrets
import shutil
import sys
import tempfile
import time
from datetime import date, datetime
from decimal import Decimal
from functools import lru_cache

from flask import (Flask, abort, flash, g, redirect, render_template, request, send_file, session,
                   url_for)
from flask_login import (LoginManager, UserMixin, current_user, login_required, login_user,
                         logout_user)

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)
import reconcile as engine  # noqa: E402

from .store import Store  # noqa: E402

APP_MARKER = "kaspi-1c-recon"
DEMO_FILES = {"kaspi": "kaspi_sample.xlsx", "onec": "1c_sample.xlsx"}
DEMO_PERIOD = (date(2026, 11, 1), date(2026, 11, 25))
PAGE_SIZE = 50
SIDES = {"kaspi": "Выгрузка Kaspi", "onec": "Выгрузка 1С"}
SRC_SIDE = {"Kaspi": "kaspi", "1С": "onec"}
PASSWORD_RULES = [
    ("len", "не короче 10 символов", lambda p: len(p) >= 10),
    ("letter", "есть хотя бы одна буква", lambda p: any(ch.isalpha() for ch in p)),
    ("digit", "есть хотя бы одна цифра", lambda p: any(ch.isdigit() for ch in p)),
]
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


# ---------------------------------------------------------------- форматирование

def fmt_money(value):
    if value in (None, ""):
        return "—"
    d = Decimal(str(value))
    s = f"{d:,.2f}".replace(",", " ").replace(".", ",")
    if s.endswith(",00"):
        s = s[:-3]
    return f"{s} ₸"


def fmt_date(value):
    if not value:
        return "—"
    if isinstance(value, str):
        value = date.fromisoformat(value)
    return value.strftime("%d.%m.%Y")


def fmt_ts(ts):
    return datetime.fromtimestamp(ts).strftime("%d.%m.%Y %H:%M")


def password_problems(pw):
    return [text for _key, text, ok in PASSWORD_RULES if not ok(pw)]


# ---------------------------------------------------------------- пользователь и сессии

class SessionUser(UserMixin):
    """id — токен серверной сессии: после выхода токен удаляется и старая ссылка не работает."""

    def __init__(self, token, row):
        self.id = token
        self.uid = row["id"]
        self.email = row["email"]


def filter_items(items, store="", status="problems", q=""):
    if status == "problems":
        allowed = {"Проверить", "Уточнить"}
    elif status in engine.STATUS_NAMES:
        allowed = {status}
    else:
        allowed = None
    q = (q or "").strip().lower()
    out = []
    for it in items:
        if store and it["store"] != store:
            continue
        if allowed is not None and it["status"] not in allowed:
            continue
        if q and q not in str(it["order"]).lower():
            continue
        out.append(it)
    return out


def create_app(data_dir=None, testing=False):
    data_dir = data_dir or os.environ.get("RECON_DATA_DIR") or os.path.join(ROOT, "data")
    os.makedirs(data_dir, exist_ok=True)
    app = Flask(__name__, static_folder="static", template_folder="templates")
    key_path = os.path.join(data_dir, "secret.key")
    if not os.path.exists(key_path):
        with open(key_path, "wb") as f:
            f.write(secrets.token_bytes(32))
        os.chmod(key_path, 0o600)
    with open(key_path, "rb") as f:
        app.secret_key = f.read()
    app.config.update(
        TESTING=testing,
        SESSION_COOKIE_HTTPONLY=True,
        SESSION_COOKIE_SAMESITE="Lax",
        MAX_CONTENT_LENGTH=200 * 1024 * 1024,
        SHUTDOWN=None,
    )
    # Логи без содержимого выгрузок и паролей: строки запросов werkzeug не пишем.
    logging.getLogger("werkzeug").setLevel(logging.ERROR)
    store = Store(data_dir)
    store.clean_tmp(max_age=0)
    app.store = store

    login_manager = LoginManager(app)
    login_manager.login_view = "login"
    login_manager.login_message = "Войдите, чтобы открыть рабочий экран."
    login_manager.session_protection = "strong"

    @login_manager.user_loader
    def load_user(token):
        row = store.session_user(token)
        return SessionUser(token, row) if row else None

    app.jinja_env.filters.update(money=fmt_money, ddmmyyyy=fmt_date, ts=fmt_ts)

    # ------------------------------------------------------------ безопасность запросов
    @app.before_request
    def csrf_protect():
        if "csrf" not in session:
            session["csrf"] = secrets.token_urlsafe(24)
        if request.method == "POST":
            sent = request.form.get("csrf", "")
            if not secrets.compare_digest(sent, session["csrf"]):
                abort(400, "Форма устарела. Обновите страницу и повторите действие.")

    @app.after_request
    def no_store(resp):
        resp.headers["Cache-Control"] = "no-store"
        resp.headers["X-Content-Type-Options"] = "nosniff"
        resp.headers["X-Frame-Options"] = "DENY"
        resp.headers["Referrer-Policy"] = "no-referrer"
        resp.headers["Content-Security-Policy"] = (
            "default-src 'self'; img-src 'self' data:; style-src 'self'; script-src 'self'; "
            "form-action 'self'; frame-ancestors 'none'")
        return resp

    @app.context_processor
    def inject():
        return {"csrf_token": session.get("csrf", ""), "rules": PASSWORD_RULES,
                "can_shutdown": app.config["SHUTDOWN"] is not None}

    @app.errorhandler(400)
    def bad_request(e):
        return render_template("message.html", title="Не удалось выполнить действие",
                               text=getattr(e, "description", "")), 400

    @app.errorhandler(404)
    def not_found(e):
        return render_template("message.html", title="Страница не найдена",
                               text="Такой страницы или отчёта нет, либо у вас нет к нему доступа."), 404

    @app.errorhandler(413)
    def too_large(e):
        return render_template("message.html", title="Файл слишком большой",
                               text="Максимальный размер загрузки — 200 МБ."), 413

    # ------------------------------------------------------------ демо
    @lru_cache(maxsize=1)
    def demo_result():
        res = engine.run_files(os.path.join(ROOT, DEMO_FILES["kaspi"]), os.path.join(ROOT, DEMO_FILES["onec"]),
                               *DEMO_PERIOD)
        return engine.result_to_dict(res)

    def results_context(result):
        store_f = request.args.get("store", "")
        status_f = request.args.get("status", "problems")
        q = request.args.get("q", "")
        items = filter_items(result["items"], store_f, status_f, q)
        pages = max(1, math.ceil(len(items) / PAGE_SIZE))
        try:
            page = min(max(1, int(request.args.get("page", 1))), pages)
        except ValueError:
            page = 1
        return dict(result=result, items=items[(page - 1) * PAGE_SIZE: page * PAGE_SIZE], total=len(items),
                    page=page, pages=pages, store_f=store_f, status_f=status_f, q=q,
                    stores=sorted({s["store"] for s in result["stores"]} |
                                  {it["store"] for it in result["items"]}),
                    kind_titles=engine.KIND_TITLES, statuses=engine.STATUS_NAMES)

    @app.get("/")
    def landing():
        example = [it for it in demo_result()["items"] if it["status"] in ("Проверить", "Уточнить")][:4]
        return render_template("landing.html", example=example)

    @app.get("/demo")
    def demo():
        return render_template("results.html", demo=True, run=None,
                               **results_context(demo_result()))

    @app.get("/demo/report.xlsx")
    def demo_report():
        res = engine.run_files(os.path.join(ROOT, DEMO_FILES["kaspi"]), os.path.join(ROOT, DEMO_FILES["onec"]),
                               *DEMO_PERIOD)
        buf = io.BytesIO()
        engine.write_report(res, buf)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name="демо_сверка_Kaspi_1С.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    @app.get("/samples/<name>")
    def sample(name):
        if name not in DEMO_FILES.values():
            abort(404)
        return send_file(os.path.join(ROOT, name), as_attachment=True, download_name=name)

    @app.get("/health")
    def health():
        return {"app": APP_MARKER}

    # ------------------------------------------------------------ вход и аккаунт
    @app.route("/login", methods=["GET", "POST"])
    def login():
        if current_user.is_authenticated:
            return redirect(url_for("workspace"))
        email = request.values.get("email", "").strip()
        errors = {}
        if request.method == "POST":
            password = request.form.get("password", "")
            if not email:
                errors["email"] = "Введите электронную почту."
            if not password:
                errors["password"] = "Введите пароль."
            if not errors:
                key = "login:" + email.lower()
                wait = store.too_many(key)
                if wait:
                    errors["form"] = (f"Слишком много неудачных попыток входа. Подождите "
                                      f"{max(1, wait // 60)} мин. или восстановите пароль.")
                else:
                    user = store.check_password(email, password)
                    if user is None:
                        store.fail(key)
                        errors["form"] = "Неверная почта или пароль. Проверьте раскладку и Caps Lock."
                    else:
                        store.clear_attempts(key)
                        session.clear()
                        session["csrf"] = secrets.token_urlsafe(24)
                        login_user(SessionUser(store.new_session(user["id"]), user))
                        nxt = request.args.get("next", "")
                        if nxt.startswith("/") and not nxt.startswith("//"):
                            return redirect(nxt)
                        return redirect(url_for("workspace"))
        return render_template("login.html", email=email, errors=errors), (400 if errors else 200)

    @app.route("/register", methods=["GET", "POST"])
    def register():
        email = request.form.get("email", "").strip()
        errors = {}
        if request.method == "POST":
            pw, pw2 = request.form.get("password", ""), request.form.get("password2", "")
            if not EMAIL_RE.match(email):
                errors["email"] = "Введите почту в виде name@example.kz."
            problems = password_problems(pw)
            if problems:
                errors["password"] = "Пароль не подходит: " + ", ".join(problems) + "."
            elif pw != pw2:
                errors["password2"] = "Пароли не совпадают."
            if not errors:
                code = store.create_user(email, pw)
                if code is None:
                    errors["email"] = "Аккаунт с этой почтой уже есть. Войдите или восстановите пароль."
                else:
                    session["new_account"] = {"email": email, "code": code}
                    return redirect(url_for("registered"))
        return render_template("register.html", email=email, errors=errors), (400 if errors else 200)

    @app.get("/registered")
    def registered():
        info = session.pop("new_account", None)
        if not info:
            return redirect(url_for("login"))
        return render_template("registered.html", **info)

    @app.route("/recover", methods=["GET", "POST"])
    def recover():
        email = request.form.get("email", "").strip()
        errors = {}
        if request.method == "POST":
            code = request.form.get("code", "")
            pw, pw2 = request.form.get("password", ""), request.form.get("password2", "")
            key = "recover:" + email.lower()
            if not email or not code:
                errors["form"] = "Введите почту и код восстановления."
            elif password_problems(pw):
                errors["password"] = "Пароль не подходит: " + ", ".join(password_problems(pw)) + "."
            elif pw != pw2:
                errors["password2"] = "Пароли не совпадают."
            elif store.too_many(key):
                errors["form"] = "Слишком много попыток. Подождите 15 минут."
            else:
                new_code = store.recover(email, code, pw)
                if new_code is None:
                    store.fail(key)
                    errors["form"] = "Почта или код восстановления не подходят."
                else:
                    store.clear_attempts(key)
                    store.clear_attempts("login:" + email.lower())
                    return render_template("recovered.html", email=email, code=new_code)
        return render_template("recover.html", email=email, errors=errors), (400 if errors else 200)

    @app.post("/logout")
    def logout():
        if current_user.is_authenticated:
            store.end_session(current_user.id)
            store.clear_user_tmp(current_user.uid)
            logout_user()
        session.clear()
        flash("Вы вышли из аккаунта.")
        return redirect(url_for("login"))

    @app.route("/account", methods=["GET", "POST"])
    @login_required
    def account():
        errors, done = {}, False
        if request.method == "POST":
            cur, pw, pw2 = (request.form.get(k, "") for k in ("current", "password", "password2"))
            if not store.verify_user_password(current_user.uid, cur):
                errors["current"] = "Текущий пароль неверный."
            elif password_problems(pw):
                errors["password"] = "Пароль не подходит: " + ", ".join(password_problems(pw)) + "."
            elif pw != pw2:
                errors["password2"] = "Пароли не совпадают."
            else:
                store.set_password(current_user.uid, pw)
                store.end_other_sessions(current_user.uid, current_user.id)
                done = True
        return render_template("account.html", errors=errors, done=done), (400 if errors else 200)

    # ------------------------------------------------------------ рабочий экран
    def pending_dir():
        p = session.get("pending")
        if not p:
            return None
        path = os.path.join(store.user_tmp(current_user.uid), p["id"])
        return path if os.path.isdir(path) else None

    def drop_pending(side=None):
        p = session.get("pending")
        if not p:
            return
        path = os.path.join(store.tmp_dir, str(current_user.uid), p["id"])
        if side is None:
            shutil.rmtree(path, ignore_errors=True)
            session.pop("pending", None)
            return
        try:
            os.remove(os.path.join(path, f"{side}.xlsx"))
        except OSError:
            pass
        p.pop(side, None)
        p.get("sheets", {}).pop(side, None)
        session["pending"] = p

    def default_form():
        today = date.today()
        return {"from": today.replace(day=1).isoformat(), "to": today.isoformat(),
                "stmt_from": "", "stmt_to": "", "advanced": False}

    @app.get("/app")
    @login_required
    def workspace():
        form = session.get("form") or default_form()
        pend = session.get("pending") if pending_dir() else None
        if not pend:
            session.pop("pending", None)
        return render_template("workspace.html", form=form, pending=pend or {}, error=None,
                               runs=store.list_runs(current_user.uid))

    @app.post("/app/clear")
    @login_required
    def clear_form():
        drop_pending()
        session.pop("form", None)
        return redirect(url_for("workspace"))

    @app.post("/app/run")
    @login_required
    def run():
        store.clean_tmp()
        form = {k: request.form.get(k, "") for k in ("from", "to", "stmt_from", "stmt_to")}
        form["advanced"] = bool(form["stmt_from"] or form["stmt_to"])
        session["form"] = form
        p = session.get("pending")
        if not p or not pending_dir():
            p = {"id": secrets.token_urlsafe(12), "sheets": {}}
        p.setdefault("sheets", {})
        work = os.path.join(store.user_tmp(current_user.uid), p["id"])
        os.makedirs(work, exist_ok=True)

        def fail(message, hint="", reselect=(), sheet_choice=None):
            for side in reselect:
                drop_pending(side)
            pend = session.get("pending") or {}
            return render_template("workspace.html", form=form, pending=pend,
                                   error={"message": message, "hint": hint,
                                          "reselect": [SIDES[s] for s in reselect],
                                          "sheet_choice": sheet_choice},
                                   runs=store.list_runs(current_user.uid)), 400

        # файлы: новый выбор заменяет прежний, отсутствующий берётся из ожидающих
        for side in SIDES:
            f = request.files.get(side)
            if f and f.filename:
                name = os.path.basename(f.filename)
                if not name.lower().endswith(".xlsx"):
                    session["pending"] = p
                    return fail(f"Файл «{name}» в поле «{SIDES[side]}» — не Excel .xlsx.",
                                "Откройте выгрузку в Excel и сохраните как «Книга Excel (.xlsx)», затем выберите "
                                "её снова. Файлы .xls, .csv и .pdf не поддерживаются.", reselect=(side,))
                f.save(os.path.join(work, f"{side}.xlsx"))
                p[side] = name
                p["sheets"].pop(side, None)
            sheet = request.form.get(f"{side}_sheet")
            if sheet:
                p["sheets"][side] = sheet
        session["pending"] = p
        missing = [s for s in SIDES if not p.get(s)]
        if missing:
            return fail("Не выбран файл: " + ", ".join(f"«{SIDES[s]}»" for s in missing) + ".",
                        "Выберите выгрузку в формате .xlsx и нажмите «Сверить».")
        try:
            st_from, st_to = date.fromisoformat(form["from"]), date.fromisoformat(form["to"])
        except ValueError:
            return fail("Укажите даты начала и конца сверки.", "Выберите обе даты в календаре.")
        try:
            stmt_from = date.fromisoformat(form["stmt_from"]) if form["stmt_from"] else None
            stmt_to = date.fromisoformat(form["stmt_to"]) if form["stmt_to"] else None
        except ValueError:
            return fail("Даты банковской выписки указаны неверно.", "Исправьте их или очистите поля.")

        out_fd, out_path = tempfile.mkstemp(suffix=".xlsx", dir=work)
        os.close(out_fd)
        try:
            res = engine.run_files(os.path.join(work, "kaspi.xlsx"), os.path.join(work, "onec.xlsx"),
                                   st_from, st_to, kaspi_sheet=p["sheets"].get("kaspi"),
                                   onec_sheet=p["sheets"].get("onec"), stmt_from=stmt_from, stmt_to=stmt_to,
                                   out=out_path)
            result = engine.result_to_dict(res)
            run_id = store.save_run(current_user.uid, p["kaspi"], p["onec"], result, out_path)
        except engine.InputError as e:
            try:
                os.remove(out_path)
            except OSError:
                pass
            return explain_error(e, fail)
        except Exception:
            app.logger.exception("Сверка завершилась с внутренней ошибкой")
            drop_pending()
            return fail("Сверка не удалась из-за внутренней ошибки программы.",
                        "Выберите оба файла заново и повторите. Если ошибка повторяется, сообщите разработчику.",
                        reselect=())
        drop_pending()                    # временные копии выгрузок больше не нужны
        app.logger.info("Сверка выполнена: строк %s", len(result["items"]))
        return redirect(url_for("run_view", run_id=run_id))

    def explain_error(e, fail):
        side = SRC_SIDE.get(e.src)
        label = f"«{SIDES[side]}»" if side else ""
        if e.kind == "corrupt":
            return fail(f"Файл {label} не открывается как Excel.",
                        "Возможно, он повреждён или это другой формат. Откройте его в Excel, сохраните как .xlsx "
                        "и выберите снова.", reselect=(side,))
        if e.kind == "missing_columns":
            return fail(f"В файле {label} нет обязательных колонок: " + ", ".join(e.missing) + ".",
                        "Проверьте, что выбрана нужная выгрузка и лист. Названия колонок должны совпадать с "
                        "демонстрационным файлом.", reselect=(side,))
        if e.kind == "dup_columns":
            return fail(f"В файле {label} повторяются колонки: " + ", ".join(e.missing) + ".",
                        "Оставьте по одной колонке с каждым названием, сохраните и выберите файл снова.",
                        reselect=(side,))
        if e.kind in ("multi_sheet", "no_sheet"):
            return fail(f"В файле {label} несколько листов. Выберите лист с данными и нажмите «Сверить».",
                        "Файлы сохранены, выбирать их заново не нужно.",
                        sheet_choice={"side": side, "label": SIDES[side], "sheets": e.sheets})
        if e.kind == "empty_sheet":
            return fail(f"Выбранный лист в файле {label} пуст.", "Выберите другой лист или другой файл.",
                        reselect=(side,))
        if e.kind == "missing_file":
            return fail(f"Файл {label} не найден.", "Выберите его заново.", reselect=(side,))
        if e.kind == "period":
            return fail("Дата начала сверки позже даты конца.", "Исправьте период — файлы выбирать заново не нужно.")
        if e.kind == "statement_period":
            return fail("Начало банковской выписки позже её конца.",
                        "Исправьте даты в «Дополнительных настройках» или очистите их.")
        drop_pending()
        return fail(str(e), "Выберите файлы заново и повторите.")

    # ------------------------------------------------------------ результат
    def own_run(run_id):
        run = store.get_run(run_id, current_user.uid)
        if run is None:
            abort(404)
        return run

    @app.get("/runs/<run_id>")
    @login_required
    def run_view(run_id):
        run = own_run(run_id)
        return render_template("results.html", demo=False, run=run, **results_context(run["result"]))

    @app.get("/runs/<run_id>/report.xlsx")
    @login_required
    def run_report(run_id):
        run = own_run(run_id)
        if not os.path.isfile(run["report_path"]):
            abort(404)
        period = run["result"]["period"]
        name = f"сверка_Kaspi_1С_{fmt_date(period[0])}-{fmt_date(period[1])}.xlsx"
        return send_file(run["report_path"], as_attachment=True, download_name=name)

    # ------------------------------------------------------------ закрытие приложения
    @app.post("/shutdown")
    def shutdown():
        stop = app.config["SHUTDOWN"]
        if stop is None:
            abort(404)
        if current_user.is_authenticated:
            store.clear_user_tmp(current_user.uid)
        stop()
        return render_template("message.html", title="Приложение закрыто",
                               text="Окно браузера можно закрыть. Чтобы снова открыть сверку, запустите "
                                    "приложение двойным щелчком.")

    return app
