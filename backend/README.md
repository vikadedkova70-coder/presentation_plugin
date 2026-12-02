# Slidoteka Export API (backend)

FastAPI-сервис: принимает `.pptx` из плагина PowerPoint, проверяет и дедуплицирует его по
отпечатку содержимого (также сохраняет исходный SHA-256), загружает в Google Drive и ведёт журнал
и версии в SQLite.

## Быстрый старт (локально)
```bash
python3.12 -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements-dev.txt
cp .env.example .env          # DRIVE_STUB=true — Google не нужен
uvicorn app.main:app --reload --port 8000
pytest -q
```
Swagger: http://localhost:8000/docs

## API
| Метод | Путь | Описание |
|---|---|---|
| GET | `/health` | проверка живости |
| POST | `/api/exports` | multipart: `title`*, `description`, `tags` (через запятую), `file`* (.pptx) |
| POST | `/api/exports/batch` | multipart: повторяющиеся `files`, общие `description` и `tags`; до 10 файлов и `MAX_UPLOAD_MB` суммарно |
| GET | `/api/exports?limit=100&offset=0&status=success` | страница журнала; требует `X-Admin-Token` |
| POST | `/api/exports/sync-drive` | импорт существующих `.pptx` из `GOOGLE_DRIVE_FOLDER_ID` в SQLite; требует `X-Admin-Token` |
| POST | `/api/exports/{id}/versions` | загрузить следующую версию; требует `X-Admin-Token` |
| GET | `/api/exports/{id}/versions` | список версий; требует `X-Admin-Token` |
| POST | `/api/exports/{id}/versions/{version_id}/activate` | переключить активную версию без перезаписи Drive; требует `X-Admin-Token` |
| POST | `/api/exports/{id}/retry` | повторить failed-загрузку с тем же отпечатком; требует `X-Admin-Token` |

Административные маршруты выключены с `503`, если не задан `ADMIN_TOKEN`. Токен нельзя помещать
в клиентский плагин. Папки и permissions API не предоставляются: используется серверная папка
`GOOGLE_DRIVE_FOLDER_ID`, пока не согласована безопасная пользовательская авторизация.

При `DRIVE_STUB=false` и заданном `GOOGLE_DRIVE_FOLDER_ID` сервер при каждом старте индексирует
`.pptx` непосредственно в этой папке перед приёмом запросов. При первом запуске скачивает ещё не
проиндексированные файлы, добавляет их метаданные в SQLite и дополняет прежние записи новым
отпечатком. При совпадении Drive ID и контрольной суммы повторное скачивание не требуется.
Для импорта файлов, добавленных во время работы сервера, администратор может вызвать
`POST /api/exports/sync-drive` с `X-Admin-Token`.

Ответ `201` одиночной загрузки содержит `id`, `presentation_id`, `version_number`, `is_active`,
`title`, `status`, `sha256`, `drive_file_id` и `drive_url`. Batch отвечает `201` при полном успехе
или `207` с результатом каждого файла при частичных ошибках/дубликатах.

| Код | Причина |
|---|---|
| 400 | пустой файл / не похож на PowerPoint |
| 409 | дубликат по отпечатку частей PPTX или SHA-256; в `detail.drive_url` ссылка на существующий файл |
| 413 | файл больше `MAX_UPLOAD_MB` |
| 415 | не `.pptx` или неверный MIME |
| 422 | не заполнено название |
| 502 | ошибка Google Drive |

Полный контракт и примеры: `../docs/api-contract.md`; OpenAPI доступен в `/docs` и `/openapi.json`.

## Google Drive
1. Google Cloud → проект → включить Drive API → Service Account → JSON-ключ.
2. Создать **Общий диск**, добавить email сервисного аккаунта с ролью «Диспетчер контента».
3. `GOOGLE_DRIVE_FOLDER_ID` — ID папки из URL; `DRIVE_STUB=false`.
4. На хостинге: весь JSON в переменную `GOOGLE_SERVICE_ACCOUNT_JSON`.

## Деплой (Docker)
```bash
docker build -t slidoteka-api . && docker run -p 8000:8000 --env-file .env slidoteka-api
```
На хостингах с эфемерным диском SQLite обнуляется при перезапуске — подключите постоянный том к `DB_PATH`.
В `docker-compose.yml` этого репозитория база находится в `/data/slidoteka.db` внутри контейнера,
постоянное хранилище — `backend/data` на VPS. Не удаляйте эту папку при обновлении или пересоздании
сервера; перед миграцией сохраните резервную копию.

### Проверка и импорт на VPS

После деплоя проверьте итог автоматического импорта и количество записей прямо в SQLite:

```bash
cd /opt/slidoteka/backend
docker compose ps
docker compose logs --tail=100 api
docker compose exec -T api python -c "import sqlite3; c=sqlite3.connect('file:/data/slidoteka.db?mode=ro', uri=True); print(c.execute('SELECT status, COUNT(*) FROM exports GROUP BY status').fetchall())"
ls -l data/slidoteka.db
```

Чтобы проверить сохранение после перезапуска, выполните ту же SQL-команду до и после
`docker compose restart api`; строки и количества должны совпасть. Перезапуск кратковременно
прервёт API.

Для повторной синхронизации без перезапуска задайте токен в текущей SSH-сессии и вызовите
защищённый маршрут с доменом из `.env`:

```bash
read -rsp 'ADMIN_TOKEN: ' ADMIN_TOKEN; echo
curl -fsS -X POST -H "X-Admin-Token: ${ADMIN_TOKEN}" https://<DOMAIN>/api/exports/sync-drive
unset ADMIN_TOKEN
```

Ответ содержит `imported`, `duplicates` и `failed`. Список презентаций доступен в Swagger
`https://<DOMAIN>/docs` через `GET /api/exports` с фильтром `status=success` и заголовком
`X-Admin-Token`. При первом старте API будет готов после сканирования папки. Если Google Drive
не отдаёт список файлов, Compose повторит запуск. Ошибки отдельных файлов видны в логах API.

## Деплой на VPS (Docker Compose + Caddy, HTTPS автоматически)
```bash
git clone <repo> /opt/slidoteka && cd /opt/slidoteka/backend
cp .env.example .env && nano .env     # DOMAIN, CORS_ORIGINS=https://<DOMAIN>, ADMIN_TOKEN, DRIVE_STUB...
docker compose up -d --build
curl https://<DOMAIN>/health
```
Файлы плагина (папка `dist` после `npm run build`) копируются в `addin-dist/`.
Обновление: `git pull && docker compose up -d --build`. Логи: `docker compose logs -f api`.
