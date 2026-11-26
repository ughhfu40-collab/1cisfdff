"""Локальное хранилище: SQLite с аккаунтами, сессиями, попытками входа и результатами сверок."""
import json
import os
import secrets
import shutil
import sqlite3
import time
from contextlib import contextmanager

from argon2 import PasswordHasher
from argon2.exceptions import InvalidHashError, VerificationError, VerifyMismatchError

ph = PasswordHasher()

SCHEMA = """
CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    email TEXT NOT NULL UNIQUE COLLATE NOCASE,
    pw_hash TEXT NOT NULL,
    recovery_hash TEXT NOT NULL,
    created REAL NOT NULL
);
CREATE TABLE IF NOT EXISTS sessions (
    token TEXT PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    created REAL NOT NULL
);
CREATE TABLE IF NOT EXISTS attempts (
    key TEXT NOT NULL,
    ts REAL NOT NULL
);
CREATE INDEX IF NOT EXISTS attempts_key ON attempts(key);
CREATE TABLE IF NOT EXISTS runs (
    id TEXT PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    created REAL NOT NULL,
    kaspi_name TEXT NOT NULL,
    onec_name TEXT NOT NULL,
    result TEXT NOT NULL,
    report_path TEXT NOT NULL
);
"""

MAX_ATTEMPTS = 5
WINDOW = 15 * 60
RECOVERY_ALPHABET = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"


class Store:
    def __init__(self, data_dir):
        self.data_dir = data_dir
        self.reports_dir = os.path.join(data_dir, "reports")
        self.tmp_dir = os.path.join(data_dir, "tmp")
        os.makedirs(self.reports_dir, exist_ok=True)
        os.makedirs(self.tmp_dir, exist_ok=True)
        self.path = os.path.join(data_dir, "app.sqlite3")
        with self.db() as c:
            c.executescript(SCHEMA)

    @contextmanager
    def db(self):
        conn = sqlite3.connect(self.path, timeout=10)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        try:
            yield conn
            conn.commit()
        finally:
            conn.close()

    # ------------------------------------------------------------ аккаунты
    @staticmethod
    def new_recovery_code():
        raw = "".join(secrets.choice(RECOVERY_ALPHABET) for _ in range(16))
        return "-".join(raw[i:i + 4] for i in range(0, 16, 4))

    @staticmethod
    def norm_code(code):
        return "".join(ch for ch in (code or "").upper() if ch.isalnum())

    def create_user(self, email, password):
        """Возвращает одноразовый код восстановления или None, если почта занята."""
        code = self.new_recovery_code()
        try:
            with self.db() as c:
                c.execute("INSERT INTO users (email, pw_hash, recovery_hash, created) VALUES (?,?,?,?)",
                          (email, ph.hash(password), ph.hash(self.norm_code(code)), time.time()))
        except sqlite3.IntegrityError:
            return None
        return code

    def user_by_email(self, email):
        with self.db() as c:
            return c.execute("SELECT * FROM users WHERE email = ?", (email,)).fetchone()

    def user_by_id(self, uid):
        with self.db() as c:
            return c.execute("SELECT * FROM users WHERE id = ?", (uid,)).fetchone()

    @staticmethod
    def _verify(hash_, value):
        try:
            return ph.verify(hash_, value)
        except (VerifyMismatchError, VerificationError, InvalidHashError):
            return False

    def check_password(self, email, password):
        user = self.user_by_email(email)
        if user is None:
            ph.hash(password)  # выравниваем время ответа для несуществующей почты
            return None
        if not self._verify(user["pw_hash"], password):
            return None
        if ph.check_needs_rehash(user["pw_hash"]):
            self.set_password(user["id"], password)
        return user

    def verify_user_password(self, uid, password):
        user = self.user_by_id(uid)
        return bool(user) and self._verify(user["pw_hash"], password)

    def set_password(self, uid, password):
        with self.db() as c:
            c.execute("UPDATE users SET pw_hash = ? WHERE id = ?", (ph.hash(password), uid))

    def recover(self, email, code, new_password):
        """Проверяет одноразовый код, ставит новый пароль, гасит все сессии. Возвращает новый код."""
        user = self.user_by_email(email)
        if user is None or not self._verify(user["recovery_hash"], self.norm_code(code)):
            return None
        new_code = self.new_recovery_code()
        with self.db() as c:
            c.execute("UPDATE users SET pw_hash = ?, recovery_hash = ? WHERE id = ?",
                      (ph.hash(new_password), ph.hash(self.norm_code(new_code)), user["id"]))
            c.execute("DELETE FROM sessions WHERE user_id = ?", (user["id"],))
        return new_code

    # ------------------------------------------------------------ сессии
    def new_session(self, uid):
        token = secrets.token_urlsafe(32)
        with self.db() as c:
            c.execute("INSERT INTO sessions (token, user_id, created) VALUES (?,?,?)", (token, uid, time.time()))
        return token

    def session_user(self, token):
        with self.db() as c:
            return c.execute("SELECT u.* FROM sessions s JOIN users u ON u.id = s.user_id WHERE s.token = ?",
                             (token,)).fetchone()

    def end_session(self, token):
        with self.db() as c:
            c.execute("DELETE FROM sessions WHERE token = ?", (token,))

    def end_other_sessions(self, uid, keep_token):
        with self.db() as c:
            c.execute("DELETE FROM sessions WHERE user_id = ? AND token != ?", (uid, keep_token))

    # ------------------------------------------------------------ ограничение попыток
    def too_many(self, key):
        """Сколько секунд ждать, если попыток слишком много; 0 — можно пробовать."""
        now = time.time()
        with self.db() as c:
            c.execute("DELETE FROM attempts WHERE ts < ?", (now - WINDOW,))
            rows = c.execute("SELECT ts FROM attempts WHERE key = ? ORDER BY ts", (key,)).fetchall()
        if len(rows) >= MAX_ATTEMPTS:
            return int(rows[0]["ts"] + WINDOW - now) + 1
        return 0

    def fail(self, key):
        with self.db() as c:
            c.execute("INSERT INTO attempts (key, ts) VALUES (?,?)", (key, time.time()))

    def clear_attempts(self, key):
        with self.db() as c:
            c.execute("DELETE FROM attempts WHERE key = ?", (key,))

    # ------------------------------------------------------------ сверки
    def save_run(self, uid, kaspi_name, onec_name, result, report_src):
        run_id = secrets.token_urlsafe(16)
        user_dir = os.path.join(self.reports_dir, str(uid))
        os.makedirs(user_dir, exist_ok=True)
        report_path = os.path.join(user_dir, f"{run_id}.xlsx")
        shutil.move(report_src, report_path)
        with self.db() as c:
            c.execute("INSERT INTO runs (id, user_id, created, kaspi_name, onec_name, result, report_path) "
                      "VALUES (?,?,?,?,?,?,?)",
                      (run_id, uid, time.time(), kaspi_name, onec_name, json.dumps(result, ensure_ascii=False),
                       report_path))
        return run_id

    def get_run(self, run_id, uid):
        """Результат только владельца; чужой или несуществующий — None."""
        with self.db() as c:
            row = c.execute("SELECT * FROM runs WHERE id = ? AND user_id = ?", (run_id, uid)).fetchone()
        if row is None:
            return None
        run = dict(row)
        run["result"] = json.loads(run["result"])
        return run

    def list_runs(self, uid, limit=10):
        with self.db() as c:
            return c.execute("SELECT id, created, kaspi_name, onec_name FROM runs WHERE user_id = ? "
                             "ORDER BY created DESC LIMIT ?", (uid, limit)).fetchall()

    # ------------------------------------------------------------ временные файлы
    def user_tmp(self, uid):
        path = os.path.join(self.tmp_dir, str(uid))
        os.makedirs(path, exist_ok=True)
        return path

    def clear_user_tmp(self, uid):
        shutil.rmtree(os.path.join(self.tmp_dir, str(uid)), ignore_errors=True)

    def clean_tmp(self, max_age=30 * 60):
        """Удаляет брошенные временные файлы (при старте и периодически)."""
        now = time.time()
        for root, dirs, files in os.walk(self.tmp_dir, topdown=False):
            for f in files:
                p = os.path.join(root, f)
                try:
                    if now - os.path.getmtime(p) > max_age:
                        os.remove(p)
                except OSError:
                    pass
            for dname in dirs:
                p = os.path.join(root, dname)
                try:
                    os.rmdir(p)
                except OSError:
                    pass
