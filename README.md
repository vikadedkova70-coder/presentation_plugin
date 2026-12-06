# Запуск проекта «Слайдотека» на локальном ноутбуке

Репозиторий: https://github.com/vikadedkova70-coder/presentation_plugin

> **Статус проекта (по коду репозитория):**
> - Backend — есть в репозитории (`backend/`), запускается локально по инструкции ниже.
> - Плагин PowerPoint — **в репозитории исходников нет** (папка `backend/addin-dist/` пустая,
>   только `.gitkeep`). Плагин существует и работает **только локально** у автора,
>   в продакшен не задеплоен. Поэтому инструкция по запуску плагина ниже — общая
>   для Office Add-in, точные команды зависят от исходников, которых в репо пока нет.

---

## 1. Что есть в репозитории (проверено)

```
backend/
  app/main.py            # FastAPI: POST /api/exports, GET /api/exports, GET /health
  app/config.py, db.py, drive.py
  scripts/get_refresh_token.py   # OAuth для Google Drive
  scripts/check_drive.py         # проверка связи с Drive
  tests/test_exports.py
  .env.example, Dockerfile, docker-compose.yml, Caddyfile
  addin-dist/            # ПУСТАЯ — сюда кладутся собранные файлы плагина
docs/api-contract.md     # контракт API
.github/workflows/ci.yml
```

## 2. Запуск backend'а на ноутбуке (проверено по backend/README.md)

Требования: **Python 3.12**.

```bash
git clone https://github.com/vikadedkova70-coder/presentation_plugin.git
cd presentation_plugin/backend

# виртуальное окружение
python3.12 -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate

# зависимости
pip install -r requirements-dev.txt

# DRIVE_STUB=true включает локальное хранилище. Для входа задайте AUTH_* по docs/deploy.md.
cp .env.example .env

# запуск
uvicorn app.main:app --reload --port 8000
```

Проверка:

```bash
curl http://localhost:8000/health
# {"status":"ok"}
```

Swagger UI: http://localhost:8000/docs

Тесты:

```bash
pytest -q
```

### Что при этом работает

- `POST /api/exports` — принимает `.pptx` (multipart: `title`, `description`, `tags`, `file`),
  проверяет, что файл — валидный PowerPoint (ZIP с `ppt/presentation.xml`),
  считает SHA-256, отсекает дубликаты (код 409), пишет в SQLite.
- В режиме `DRIVE_STUB=true` Google Drive не вызывается, в ответе —
  фейковая ссылка `https://example.com/stub/...`.
- Лимит размера: `MAX_UPLOAD_MB=100` (по умолчанию).

### Подключение настоящего Google Drive (необязательно)

**Вариант A — OAuth (обычный Gmail):**

```bash
python scripts/get_refresh_token.py
```

Скрипт выдаёт `GOOGLE_OAUTH_CLIENT_ID`, `GOOGLE_OAUTH_CLIENT_SECRET`,
`GOOGLE_OAUTH_REFRESH_TOKEN` — впишите их в `.env`, поставьте `DRIVE_STUB=false`.

**Вариант B — сервисный аккаунт (нужен Google Workspace):**

1. Google Cloud → проект → включить Drive API → Service Account → JSON-ключ.
2. Создать **Общий диск**, добавить email сервисного аккаунта с ролью «Диспетчер контента».
3. В `.env`:
   ```
   GOOGLE_SERVICE_ACCOUNT_FILE=./secrets/sa.json
   GOOGLE_DRIVE_FOLDER_ID=<ID папки из URL>
   DRIVE_STUB=false
   ```

Проверка связи: `python scripts/check_drive.py`.

## 3. Плагин PowerPoint — текущий статус

**Исходников плагина в репозитории нет.** Известно только:

- Плагин собирается в папку `dist` (`npm run build`), а готовые файлы
  копируются в `backend/addin-dist/` — оттуда их раздаёт сервер
  (упомянуто в backend/README.md в разделе деплоя).
- Плагин работает **только локально** (подключён к `http://localhost:8000`),
  на сервер не задеплоен — поэтому в `docs/api-contract.md` адрес сервера
  указан как «локально: `http://localhost:8000`», а «на сервере: будет добавлен после деплоя».

### Как запустить плагин локально (общий порядок для Office Add-in)

Точных команд из репозитория нет, стандартный цикл такой:

```bash
# в папке с исходниками плагина (у автора, не в репо)
npm install
npm run build
# скопировать dist/* в backend/addin-dist/
```

Установка в PowerPoint (Windows):

1. Положить XML-манифест плагина в сетевую папку.
2. PowerPoint → **Файл → Параметры → Центр управления безопасностью →
   Параметры центра управления безопасностью → Доверенные каталоги надстроек** → добавить папку.
3. Перезапустить PowerPoint → **Вставка → Надстройки → Мои надстройки**.

Манифест должен указывать на локальный адрес сервера плагина
(например `https://localhost:3000/taskpane.html`), а в коде плагина —
адрес backend'а `http://localhost:8000`.

## 4. API, которое использует плагин (проверено по docs/api-contract.md и коду)

| Метод | Путь | Описание |
|---|---|---|
| GET | `/health` | `{"status":"ok"}` |
| POST | `/api/exports` | multipart: `title`* (1–255), `description` (до 2000), `tags` (через запятую, ≤20), `file`* (.pptx, ≤100 МБ) |
| GET | `/api/exports?limit=100` | журнал для роли `admin` |
| GET | `/api/library` | библиотека для участников и администраторов |
| GET | `/api/library/{presentation_id}/file` | скачать активную версию через сессию пользователя |

Успех — 201: `{"id","title","status","sha256","drive_file_id","drive_url"}`

| Код | Причина |
|---|---|
| 400 | пустой файл / не похож на PowerPoint |
| 409 | дубликат по SHA-256; ссылка в `detail.drive_url` |
| 413 | больше `MAX_UPLOAD_MB` |
| 415 | не `.pptx` или неверный MIME |
| 422 | не заполнено название |
| 502 | ошибка Google Drive |

## 5. Деплой на сервер (когда понадобится)

```bash
git clone <repo> /opt/slidoteka && cd /opt/slidoteka/backend
cp .env.example .env && nano .env   # DOMAIN, CORS_ORIGINS, AUTH_*, DRIVE_STUB...
docker compose up -d --build
curl https://<DOMAIN>/health
```

Обновление: `git pull && docker compose up -d --build`.
Логи: `docker compose logs -f api`.

> На хостингах с эфемерным диском SQLite обнуляется — подключите постоянный том к `DB_PATH`.

# Slidoteka — установка и использование надстройки PowerPoint

## 1. Скачивание файла надстройки

Для установки потребуется файл `manifest.xml`.

1. Откройте страницу:

   https://slidoteka.duckdns.org/manifest.xml

2. Сохраните файл на компьютер (ПКМ в любом месте и скачать).
3. Убедитесь, что имя файла — `manifest.xml`, а не `manifest.xml.txt`.

## 2. Создание общей папки

1. Создайте на компьютере папку:

   `C:\Slidoteka` (или в другом удобном месте)

2. Переместите скачанный `manifest.xml` в эту папку.

   В результате структура должна выглядеть так:

   ```text
   C:\Slidoteka\
       manifest.xml
   ```

3. Нажмите правой кнопкой мыши на папку `Slidoteka`.
4. Выберите **Свойства → Доступ → Расширенная настройка**.
5. Включите пункт **Открыть общий доступ к этой папке**.
6. Установите имя общей папки `Slidoteka`.
7. В разделе разрешений предоставьте пользователям, которым нужен доступ, право чтения.
8. Сохраните изменения.

## 3. Получение сетевого адреса папки

1. Откройте командную строку Windows (CMD).
2. Выполните команду:

   ```cmd
   hostname
   ```

3. Запомните имя компьютера, которое появится в результате.

Например, если команда вернула `DESKTOP-ABC123`, сетевой адрес общей папки будет:

```text
\\DESKTOP-ABC123\Slidoteka
```

Проверить доступность папки можно, открыв этот адрес в Проводнике Windows.

**Важно:** PowerPoint должен иметь доступ к общей папке по этому сетевому адресу.

## 4. Добавление общей папки в PowerPoint

1. Запустите Microsoft PowerPoint.
2. Откройте меню **Файл → Параметры**.
3. Перейдите в раздел **Центр управления безопасностью**.
4. Нажмите **Параметры центра управления безопасностью**.
5. Откройте раздел **Доверенные каталоги надстроек** (Trusted Add-in Catalogs).
6. В поле адреса каталога укажите сетевой путь:

   ```text
   \\DESKTOP-ABC123\Slidoteka
   ```

   Вместо `DESKTOP-ABC123` укажите имя своего компьютера.

7. Нажмите **Добавить каталог**.
8. Включите параметр **Показывать в меню (Show in Menu)**.
9. Подтвердите изменения кнопкой **ОК**.
10. Полностью закройте PowerPoint и запустите его заново.

## 5. Установка надстройки

После перезапуска PowerPoint:

1. Откройте любую презентацию.
2. Перейдите на вкладку **Главная**.
3. Выберите **Надстройки - Другие надстройки**.
4. Откройте вкладку **Общая папка (Shared Folder)**.
5. Найдите Slidoteka.
6. Нажмите **Добавить**.

После этого надстройка должна появиться в PowerPoint.

## 6. Использование Slidoteka

1. Откройте презентацию в PowerPoint.
2. Запустите надстройку Slidoteka.
3. Дождитесь загрузки панели надстройки.
4. Выберите необходимую операцию экспорта.
5. Дождитесь завершения загрузки презентации.

## 7. Проверка результата

После успешного экспорта:

1. Откройте Google Drive аккаунта, подключённого к серверу Slidoteka.
2. Найдите загруженную презентацию.
3. Убедитесь, что файл открывается и содержит нужные слайды.

**Обратите внимание:** в текущей конфигурации все презентации загружаются в Google Drive владельца сервиса, а не в личный Google Drive каждого пользователя.

Загруженные файлы не становятся общедоступными автоматически. Доступ к ним можно предоставить отдельно через Google Drive.

## 8. Возможные проблемы

### Не отображается вкладка «Общая папка»

Проверьте:

- правильно ли указан сетевой путь;
- доступна ли общая папка через Проводник Windows;
- включён ли параметр «Показывать в меню»;
- перезапущен ли PowerPoint после добавления каталога.

### Надстройка не отображается в списке

Проверьте:

- находится ли `manifest.xml` непосредственно в общей папке;
- не изменилось ли имя файла;
- есть ли у пользователя права чтения;
- доступен ли файл по сетевому адресу.

### Не открывается панель Slidoteka

Проверьте подключение к интернету и доступность страниц:

- https://slidoteka.duckdns.org/manifest.xml
- https://slidoteka.duckdns.org/taskpane.html
- https://slidoteka.duckdns.org/health

Если проблема сохраняется, обратитесь к администратору сервиса.

---

## Ссылки

- **Манифест надстройки:** https://slidoteka.duckdns.org/manifest.xml
- **Сервер Slidoteka:** https://slidoteka.duckdns.org
- **Проверка состояния сервера:** https://slidoteka.duckdns.org/health


