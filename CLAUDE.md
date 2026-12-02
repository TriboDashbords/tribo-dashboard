# ТРІБО · Дашборд продажів — правила для Claude

## Як це працює
- Google Таблиця «Трібо Дані» (акаунт tribodashbords@gmail.com) — сховище даних. Її Apps Script містить ЛИШЕ `loader/Code.gs`
  (вставлено вручну один раз). Він при кожному виклику бере код звідси: `dist/server.js` і `dist/index.html`
  з гілки `main` через raw.githubusercontent.com (кеш 2 хв). Тобто **push у main = зміна на робочому дашборді за ~2–5 хв**.
- Одна адреса веб-застосунку (Execute as: Me, Access: Anyone):
  - GET → сторінка дашборду (вхід за кодом із пошти, `src/server/Auth.js`; дозволені адреси — аркуш `_users`);
  - GET `?health=1` → перевірка; POST → прийом JSON з 1С (`src/server/Ingest.js`, токен у Script Properties `TOKEN`).
- Сторінка викликає сервер лише через `google.script.run.api(name, args)`; список дій — `PUBLIC_API`/`PRIVATE_API` у `src/server/Api.js`.
  Нова серверна функція для сторінки = новий запис у `PRIVATE_API` (заглушку в loader міняти не треба).
- Службова задача: власник натискає `run` у редакторі → виконується `RUN_TASK` з `Api.js`. Змінюй її під потрібну разову дію.
- Заглушки в loader: doGet, doPost, api, processInbox (тригер кожні 15 хв), setup, showToken, run, onOpen. Нових додати не можна без участі користувача.
- Зміни в `loader/` або в манифесті (`loader/appsscript.json`, нові OAuth-скоупи) потребують ручної вставки користувачем + нової версії розгортання. Уникай.

## Дані й автоматика
- Набори: `sales` (звіт «Продажи»), `planfact` + `planfact_clients` (звіт «Собівартість»/план-факт, вкладка «Собівартість» — лише факт).
- Завантаження: (1) папка Drive `Inbox`; (2) пошта власника — листи з .xlsx від адрес з аркуша `_senders` (GmailImport.js, мітки tribo-done/tribo-error);
  (3) POST JSON з 1С. Усе — через `ingestPayload_` (replace_period, організація порівнюється без лапок — `orgKey_`).
- У Claude можуть бути підключені Google Drive/Sheets (акаунт tribodashbords): ними можна читати `_log`, `_control`, `_datasets` для перевірок
  і дописувати адреси в `_senders`/`_users` (паролі — лише якщо користувач сам попросив). Великі бінарні файли через конектор не завантажуються.
- Внизу сторінки — «версія …» (час збірки), щоб перевірити, що в браузері вже нова версія.

## Робочий процес
1. Редагуй `src/server/*.js` і `src/web/index.html`.
2. `node build.js && node tests/run.js` — усі перевірки мають пройти (імітація Apps Script у tests/run.js).
3. Коміть і src, і dist; push у `main`.

## Обмеження
- Репозиторій ПУБЛІЧНИЙ: жодних реальних даних продажів, сум, назв клієнтів, токенів, пошт користувачів. Тестові дані — вигадані (`TestData.js`).
- Apps Script V8, без npm-бібліотек; ліміт 6 хв на виклик; CacheService ≤100 КБ на значення (є chunk-хелпери).
- `safeDeleteRows_` замість `deleteRows`, коли можна видалити всі рядки даних; перед записом за межі аркуша — `insertRowsAfter`.
- Інтерфейс — українською, mobile-first. Суми в тис. грн, 1 знак, роздільник тисяч.
- Специфікація v1 і ТЗ для 1С — у документах користувача (claude.ai); формат JSON — розділ 4/5.1 (див. `src/server/Config.js`).

## Сторінка на GitHub Pages (з 02.12.2026)
- Основна адреса дашборду — https://tribodashbords.github.io/tribo-dashboard/ (`docs/index.html`, збирається `node build.js` з тієї ж `src/web/index.html`).
- Там сторінка звертається до Apps Script через `fetch` POST `{api, args}` (text/plain) на адресу /exec; `doPost` передає такі запити в `webApi_` → `api()`.
- Причина: у пісочниці Apps Script (googleusercontent) localStorage на телефонах губився, і вхід «злітав». На github.io адреса постійна — токен зберігається 90 днів.
- Стара адреса /exec без параметрів показує посилання на нову; `/exec?app=1` — резервна стара сторінка (google.script.run).
