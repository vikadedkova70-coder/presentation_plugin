# Docker: локальный запуск и деплой

## Локальный запуск

Установите Docker Desktop и запустите PowerShell в папке репозитория:

```powershell
cd backend
Copy-Item .env.example .env
```

Для локальной разработки в `.env` оставьте `DRIVE_STUB=true`. Настройте административный токен:

```powershell
python -c "import secrets; print(secrets.token_hex(32))"
```

Скопируйте результат в `ADMIN_TOKEN` в `backend/.env`; не используйте его в публичном плагине.
Запустите локальный HTTPS:

```powershell
docker compose -f docker-compose.local.yml up -d --build
docker compose -f docker-compose.local.yml cp caddy:/data/caddy/pki/authorities/local/root.crt caddy-root.crt
```

Откройте PowerShell от имени администратора, перейдите в `backend` и добавьте локальный
сертификат в доверенные:

```powershell
certutil -addstore -f "ROOT" caddy-root.crt
```

Проверка API: `https://localhost/health`. Остановка:
`docker compose -f docker-compose.local.yml down`.

## Подготовка сервера

Понадобится VPS с Docker Engine и Docker Compose plugin, домен и доступ к DNS. Создайте DNS A-запись
домена на IP сервера и разрешите входящий трафик на порты TCP 80 и 443. Caddy запросит и обновит
HTTPS-сертификат автоматически.

Получите репозиторий на сервере и перейдите в папку backend:

```bash
git clone <URL_репозитория> /opt/slidoteka
cd /opt/slidoteka/backend
cp .env.example .env
```

Заполните `backend/.env`:

```dotenv
DOMAIN=slides.example.com
CORS_ORIGINS=https://slides.example.com
DRIVE_STUB=false
GOOGLE_DRIVE_FOLDER_ID=<ID_папки_по_умолчанию>
GOOGLE_MAKE_PUBLIC=false
ADMIN_TOKEN=<случайный_секретный_токен>
ADDIN_DIR=./addin-dist-prod
```

Сгенерируйте `ADMIN_TOKEN` на сервере командой `openssl rand -hex 32`. Не публикуйте его и не
передавайте в клиентский код. Если токен не настроен, административные API выключены.

Настройте один серверный Google Drive credential одним из поддерживаемых способов:

- Google OAuth: заполните `GOOGLE_OAUTH_CLIENT_ID`, `GOOGLE_OAUTH_CLIENT_SECRET` и
  `GOOGLE_OAUTH_REFRESH_TOKEN`;
- Service Account: для Google Workspace Shared Drive задайте
  `GOOGLE_SERVICE_ACCOUNT_JSON` (JSON одной строкой) и предоставьте service account доступ к
  целевой папке/общему диску.

Проверьте, что в `.env` больше не задан `DRIVE_STUB=true`. Не добавляйте реальные ключи и токены в
репозиторий. Это подключение является общей серверной учётной записью, а не OAuth-аккаунтом каждого
пользователя.

## Сборка и запуск

Соберите плагин для домена из PowerShell на компьютере разработчика:

```powershell
cd SlideLibrary_Plugin
$env:ADDIN_BASE_URL = "https://slides.example.com"
npm run build
```

Скопируйте содержимое `SlideLibrary_Plugin/dist` в `/opt/slidoteka/backend/addin-dist-prod/` на
сервере (например, через `scp`). Затем в SSH-сессии:

```bash
cd /opt/slidoteka/backend
mkdir -p addin-dist-prod data
docker compose up -d --build
docker compose ps
curl https://slides.example.com/health
docker compose logs --tail=100 api caddy
```

Compose сохраняет базу SQLite в `backend/data`. Проверьте HTTPS и загрузку в Google Drive до выдачи
манифеста `https://slides.example.com/manifest.xml` пользователям.

После пуша в `main` workflow пересоздаёт API с тем же каталогом `backend/data`. При старте
сервер читает `.pptx` из `GOOGLE_DRIVE_FOLDER_ID`, добавляет недостающие записи в базу и
обновляет отпечатки уже известных презентаций. Первый запуск может занять время на загрузку
файлов. Проверьте, что `/health` отвечает `200`, а в `docker compose logs --tail=100 api`
появилась строка `Google Drive index: total=… imported=… duplicates=… failed=…`. Чтобы увидеть
записи после импорта, откройте Swagger `/docs` и выполните `GET /api/exports` с `status=success`
и `X-Admin-Token`. [Команды для просмотра SQLite и сценарий демонстрации](../backend/README.md#проверка-и-импорт-на-vps)

## Обновление и резервная копия

После того как изменения закоммичены и отправлены в репозиторий, на сервере:

```bash
cd /opt/slidoteka
git pull
cd backend
docker compose up -d --build
```

Перед обновлением скопируйте `backend/data/slidoteka.db` в защищённое хранилище. Никогда не
публикуйте резервную копию базы, `.env`, Google credentials или административный токен. Для
просмотра логов используйте `docker compose logs -f api`; контейнеры можно остановить командой
`docker compose down` (volume с данными при этом сохраняется).
