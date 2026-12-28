Подготовка демо-проекта «Твоё кафе» для Python-хостинга (Layero / Vercel)

В проекте Flask-приложение находится в api/index.py, объект приложения называется app.
В папке api/ лежат обезличенные демонстрационные таблицы Excel (август–декабрь 2026).

Команда запуска веб-сервера:
  gunicorn api.index:app --bind 0.0.0.0:$PORT

Настройки деплоя на Layero:
- Тип проекта / Runtime: Python (python_web, не Static site)
- Build / Install command: pip install -r requirements.txt
- Start command: gunicorn api.index:app --bind 0.0.0.0:$PORT
- Корневая папка проекта: папка, где лежат index.html, layero.json и requirements.txt

Проверка после деплоя:
  /api/day-data?day=auto
Ожидается JSON с данными демо-кафе, а не HTML.

Примечания:
- layero.json задаёт runtime python_web и запускает Flask через Gunicorn на порту $PORT.
- vercel.json оставлен для совместимости с Vercel.
- Все финансовые показатели и комментарии в Excel-файлах вымышленные (демо-режим).
