# Docker: локальный запуск и деплой

## Локальный запуск

Установите Docker Desktop и запустите PowerShell в папке репозитория:

```powershell
cd backend
Copy-Item .env.example .env
```

Для локальной разработки оставьте `DRIVE_STUB=true`. Загруженные тестовые PPTX хранятся рядом
с SQLite в каталоге `stub-files`. Для проверки Google-входа зарегистрируйте также локальный
redirect URI `https://localhost/api/auth/google/callback` и укажите его в `AUTH_REDIRECT_URI`.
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

**Переход со старой панели.** В новой версии по умолчанию действует `AUTH_MODE=google`.
Старая панель без кнопки входа получит `401` при загрузке. Если бэкенд выкатывается первым,
до пуша добавьте в существующий `/opt/slidoteka/backend/.env` строку `AUTH_MODE=legacy`.
Этот временный режим сохраняет прежний анонимный экспорт и административный `X-Admin-Token`.
API библиотеки и Google-входа включаются при переключении в `google`.
Переключайте режим после того, как фронтендер подключит панель к этим маршрутам.
На существующем VPS редактируйте текущий `.env`, сохраняя настройки Google Drive.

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
AUTH_MODE=google
AUTH_GOOGLE_CLIENT_ID=<client_id_для_входа>
AUTH_GOOGLE_CLIENT_SECRET=<client_secret_для_входа>
AUTH_REDIRECT_URI=https://slides.example.com/api/auth/google/callback
AUTH_ADMIN_EMAILS=admin@gmail.com
AUTH_OPEN_REGISTRATION=true
ADDIN_DIR=./addin-dist-prod
```

В Google Cloud Console настройте Google Auth Platform (Branding и Audience), создайте OAuth client типа
**Web application** для входа пользователей. В **Authorized redirect URIs** добавьте точное значение
`AUTH_REDIRECT_URI` со своим доменом. Для текущего VPS это
`https://slidoteka.duckdns.org/api/auth/google/callback`, если домен панели прежний.
Выберите аудиторию **External**, если проверяющие могут использовать личные аккаунты. Вход
запрашивает только области `openid email`. Для этих областей Google предусматривает исключение
из списка Test users в режиме Testing. [Настройка аудитории Google](https://support.google.com/cloud/answer/15549945)

Укажите точные адреса Gmail или Google Workspace в `AUTH_ADMIN_EMAILS` через запятую.
`AUTH_OPEN_REGISTRATION=true` позволяет любому человеку с подтверждённым Google-аккаунтом
самостоятельно войти в основную библиотеку как участник. При `false` действуют списки
`AUTH_ADMIN_EMAILS` и `AUTH_MEMBER_EMAILS`. После изменения настроек примените их командой
`docker compose up -d api`. Сервер проверяет права для каждого запроса со своей сессией.
Срок сессии 8 часов. SQLite хранит идентификатор Google, email, срок и SHA-256 случайного токена.
Перед включением закрытой библиотеки проверьте права на папку Drive и ранее опубликованные файлы.
Серверной учётной записи Drive нужны права переносить файлы в корзину, в том числе для старых
импортированных презентаций. [Права на перемещение в корзину Drive](https://developers.google.com/workspace/drive/api/guides/delete#trash)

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
появилась строка `Google Drive index: total=… imported=… duplicates=… failed=… unavailable=…`.
Для проверки режима Google без входа запрос `curl -i https://slides.example.com/api/library`
должен вернуть `401`. После подключения фронтенда войдите участником в настольном PowerPoint,
загрузите и откройте тестовую
презентацию. Проверьте под вторым аккаунтом, что презентация видна и её нельзя удалить. Под первым
аккаунтом удалите тестовую презентацию и убедитесь, что она появилась в корзине Drive и исчезла из
каталога. Администратор может проверить запись об удалении через `GET /api/exports`.
[Команды для просмотра SQLite](../backend/README.md#проверка-и-импорт-на-vps)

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
