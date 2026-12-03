# Зависимости

Обычный запуск: `run.ps1` на Windows или `sh run.sh` на macOS/Linux. Первый запуск сам готовит зависимости; `--setup` только проверяет окружение и выводит версии. Пользовательский `runtime.json` не требуется.

- uv 0.13.12: официальный архив GitHub, версия и SHA-256 записаны в `bootstrap/`. Загружается в `.tools/uv-0.13.12`.
- Python 3.12: отдельная управляемая сборка через uv, в `.tools/python`. Системный Python не требуется.
- python-docx 1.2.0: устанавливается в изолированную среду.
- pypandoc-binary 1.17: устанавливает Pandoc вместе с Python-обёрткой в изолированную среду. Проверенная Windows-сборка содержит Pandoc 3.9.
- Microsoft Word: необязателен; используется только на Windows для обновления полей, расчёта страниц и экспорта PDF.

Прямые Python-зависимости закреплены в `requirements.txt`; их транзитивные зависимости разрешает uv. Кэш хранится в `.cache/uv`. Архивы uv проверяются по закреплённым контрольным суммам; Python-пакеты загружаются uv из PyPI с проверкой хешей, предоставляемых индексом. Это не полный lock-файл всех транзитивных зависимостей.

Официальные источники:

- uv: https://docs.astral.sh/uv/ и https://github.com/astral-sh/uv/releases/tag/0.13.12
- Управляемый Python: https://docs.astral.sh/uv/guides/install-python/
- PyPandoc Binary: https://pypi.org/project/pypandoc-binary/1.17/
- python-docx: https://pypi.org/project/python-docx/1.2.0/
- Ручная установка Pandoc: https://pandoc.org/installing.html

При прямом запуске `scripts/convert.py` можно использовать отдельный Pandoc: `--pandoc PATH` или переменную `PANDOC`. Без них конвертер сначала ищет бинарник в pypandoc-binary, затем в PATH. Поставляемая ранее папка `assets/pandoc/` больше не участвует в поиске и исключена из Git.

Лицензии собственного кода и сторонних инструментов разделены: см. `LICENSE` и `THIRD_PARTY_NOTICES.md` в корне. Бинарники и локальные настройки не входят в публикуемые исходники.
