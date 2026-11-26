# Slidoteka Export API (backend)

FastAPI-сервис: принимает `.pptx` из плагина PowerPoint, проверяет, считает SHA-256,
загружает в Google Drive (замена API Слайдотеки), пишет журнал в SQLite.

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
| POST | `/api/exports/batch` | пакетная загрузка (до 10 файлов, суммарно до лимита загрузки) |
| POST | `/api/exports/{id}/retry` | повтор неудачной загрузки с повторно приложенным файлом |
| POST | `/api/exports/{id}/versions` | загрузить новую версию презентации |
| GET | `/api/exports/{id}/versions` | история версий |
| POST | `/api/exports/{id}/restore/{version_id}` | выбрать активную версию |
| GET | `/api/exports?limit=100&offset=0` | журнал с пагинацией и фильтром по статусу |
| GET | `/api/drive/folders` | список доступных папок Google Drive |
| GET/POST/DELETE | `/api/exports/{id}/permissions` | просмотр и управление доступом |

Ответ `201`: `{"id","title","status","sha256","drive_file_id","drive_url"}`

Настройте `ADMIN_TOKEN`: для журнала, версий, папок и API управления доступом требуется
`X-Admin-Token`, а без токена эти административные API выключены. Не помещайте административный токен в публичный фронтенд. Версии сохраняются
отдельными файлами Google Drive; восстановление переключает активную ссылку, не меняя содержимое
уже загруженных файлов. Полный контракт — в `../docs/api-contract.md`.

| Код | Причина |
|---|---|
| 400 | пустой файл / не похож на PowerPoint |
| 409 | дубликат презентации; в `detail.drive_url` ссылка на существующий файл |
| 413 | файл больше `MAX_UPLOAD_MB` |
| 415 | не `.pptx` или неверный MIME |
| 422 | не заполнено название |
| 502 | ошибка Google Drive |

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

## Деплой на VPS (Docker Compose + Caddy, HTTPS автоматически)
```bash
git clone <repo> /opt/slidoteka && cd /opt/slidoteka/backend
cp .env.example .env && nano .env     # DOMAIN, CORS_ORIGINS=https://<DOMAIN>, ADMIN_TOKEN, DRIVE_STUB...
docker compose up -d --build
curl https://<DOMAIN>/health
```
Файлы плагина (папка `dist` после `npm run build`) копируются в `addin-dist/`.
Обновление: `git pull && docker compose up -d --build`. Логи: `docker compose logs -f api`.


## Защита от дубликатов
Одна и та же презентация, экспортированная из PowerPoint дважды, даёт **разные байты** файла
(PowerPoint пересобирает архив: меняются `docProps/*`, время записей ZIP, сжатие, порядок частей).
Поэтому дубликат определяется по **отпечатку содержимого** (`app/dedup.py`): хэш имён и распакованных
данных частей архива без служебных (`docProps/*`, `ppt/revisionInfo.xml`).
Исправленная презентация (изменился хотя бы один слайд) получает другой отпечаток и сохраняется как новая запись.
Если дубликаты всё же проходят: `python scripts/compare_pptx.py первый.pptx второй.pptx`.

## Docker
| Где | Команда |
|---|---|
| Свой компьютер (https://localhost) | `docker compose -f docker-compose.local.yml up -d --build` |
| Сервер (свой домен, HTTPS) | `docker compose up -d --build` |

Перед запуском: `cp .env.example .env` и заполнить. Подробная инструкция по деплою в `docs/deploy.md`.
