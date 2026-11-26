#!/bin/bash
# Двойной щелчок в Finder запускает приложение и открывает его в браузере.
cd "$(dirname "$0")" || exit 1

say_error() {
  echo ""
  echo "$1"
  osascript -e "display dialog \"$1\" buttons {\"OK\"} default button 1 with title \"Сверка Kaspi и 1С\"" >/dev/null 2>&1
}

if ! command -v python3 >/dev/null 2>&1 || ! python3 -c 'import sys; sys.exit(sys.version_info < (3, 10))' 2>/dev/null; then
  say_error "Нужен Python 3.10 или новее. Установите его по инструкции из файла УСТАНОВКА.md и запустите приложение снова."
  exit 1
fi

if [ ! -x .venv/bin/python ] || [ requirements-web.txt -nt .venv/.installed ]; then
  echo "Первый запуск: устанавливаем компоненты приложения (нужен интернет, 1–2 минуты)…"
  python3 -m venv .venv && .venv/bin/python -m pip install --disable-pip-version-check -q -r requirements-web.txt \
    && touch .venv/.installed
  if [ $? -ne 0 ]; then
    say_error "Не удалось установить компоненты. Проверьте подключение к интернету и запустите приложение снова."
    exit 1
  fi
fi

exec .venv/bin/python run_app.py "$@"
