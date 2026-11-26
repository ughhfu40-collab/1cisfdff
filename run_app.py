"""Запуск локального веб-приложения сверки: поднимает сервер на 127.0.0.1 и открывает браузер.

Если приложение уже запущено, просто открывает его вкладку. Если порт занят другой
программой, берёт следующий свободный. Закрыть — кнопкой «Закрыть приложение» в браузере
или закрыв окно, из которого приложение запущено.
"""
import argparse
import atexit
import json
import os
import signal
import socket
import sys
import threading
import urllib.request
import webbrowser

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)

from werkzeug.serving import make_server  # noqa: E402

from webapp import APP_MARKER, create_app  # noqa: E402

HOST = "127.0.0.1"
FIRST_PORT = 8765


def running_instance(lock_path):
    """Порт уже работающего экземпляра или None."""
    try:
        with open(lock_path, encoding="utf-8") as f:
            port = json.load(f)["port"]
        with urllib.request.urlopen(f"http://{HOST}:{port}/health", timeout=1.5) as r:
            if json.load(r).get("app") == APP_MARKER:
                return port
    except Exception:
        pass
    return None


def free_port(start):
    for port in range(start, start + 50):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind((HOST, port))
                return port
            except OSError:
                continue
    raise SystemExit("Не найден свободный порт для приложения.")


def main(argv=None):
    ap = argparse.ArgumentParser(description="Локальное приложение «Сверка Kaspi и 1С»")
    ap.add_argument("--port", type=int, default=FIRST_PORT)
    ap.add_argument("--no-browser", action="store_true", help="не открывать браузер (для проверки)")
    ap.add_argument("--data-dir", default=os.environ.get("RECON_DATA_DIR") or os.path.join(ROOT, "data"))
    a = ap.parse_args(argv)

    os.makedirs(a.data_dir, exist_ok=True)
    lock_path = os.path.join(a.data_dir, "app.lock")
    port = running_instance(lock_path)
    if port:
        url = f"http://{HOST}:{port}/"
        print(f"Приложение уже работает: {url}")
        if not a.no_browser:
            webbrowser.open(url)
        return 0

    app = create_app(a.data_dir)
    port = free_port(a.port)
    server = make_server(HOST, port, app, threaded=True)
    app.config["SHUTDOWN"] = lambda: threading.Thread(target=server.shutdown, daemon=True).start()

    with open(lock_path, "w", encoding="utf-8") as f:
        json.dump({"port": port, "pid": os.getpid()}, f)

    def cleanup():
        try:
            with open(lock_path, encoding="utf-8") as f:
                if json.load(f).get("pid") == os.getpid():
                    os.remove(lock_path)
        except (OSError, ValueError):
            pass
        app.store.clean_tmp(max_age=0)
    atexit.register(cleanup)

    # Закрытие окна терминала (SIGHUP) или завершение процесса — аккуратный выход с уборкой.
    def stop_on_signal(signum, frame):
        raise SystemExit(0)
    for name in ("SIGHUP", "SIGTERM"):
        if hasattr(signal, name):
            signal.signal(getattr(signal, name), stop_on_signal)

    url = f"http://{HOST}:{port}/"
    print("=" * 60)
    print(" Сверка Kaspi и 1С работает на этом компьютере.")
    print(f" Адрес: {url}")
    print(" Не закрывайте это окно, пока пользуетесь приложением.")
    print(" Чтобы закрыть приложение: кнопка «Закрыть приложение»")
    print(" внизу страницы или просто закройте это окно.")
    print("=" * 60, flush=True)
    if not a.no_browser:
        threading.Timer(0.8, webbrowser.open, args=(url,)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    print("Приложение закрыто.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
