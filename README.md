# Монрінет — GitHub + Telegram webhook

## Структура
- `index.html` — сайт для GitHub Pages (без перейменування).
- `telegram-worker/src.js` — Telegram webhook Cloudflare Worker.
- `telegram-worker/wrangler.toml` — конфігурація Worker.
- `apps-script/Бонус API.gs` — **копія для ручного оновлення** у Google Apps Script. Не запускайте `clasp push` на робочому проєкті, доки не синхронізовано весь Apps Script: це може видалити `Код.gs`.

## Налаштування
1. Зробіть резервну копію GitHub-репозиторію та Apps Script. Порівняйте `index.html` з чинною версією у GitHub перед заміною.
2. Скопіюйте ці файли у репозиторій `monrinet/Monrinet`, зберігши структуру.
3. GitHub Pages: Settings → Pages → Deploy from branch → `main` → `/ (root)`. Після commit сайт оновиться автоматично. Не переносіть сайт на Cloudflare Pages, якщо хочете зберегти поточну адресу GitHub Pages.
4. Cloudflare → Workers & Pages → Create → Import a repository → `monrinet/Monrinet`. Для Worker оберіть root directory `telegram-worker`, Worker name `monrinet-telegram`, deploy command `npx wrangler deploy` (за потреби встановіть Wrangler у налаштуваннях збірки). Альтернатива — створити Worker і під'єднати репозиторій у Settings → Builds. Автопублікація відбуватиметься після push до `main`.
5. У Cloudflare Worker → Settings → Variables and Secrets додайте секрети `TELEGRAM_WEBHOOK_SECRET`, `GAS_WEBHOOK_SECRET` (однакове сильне випадкове значення) та `GAS_WEBAPP_URL` (URL розгорнутого Apps Script `/exec`). Ніколи не додавайте їх до GitHub.
6. В Apps Script **лише** замініть вміст `Бонус API.gs` файлом з `apps-script/`; `Код.gs` не чіпайте. Перевірте налаштування й опублікуйте **нову версію існуючого** deployment, зберігаючи `/exec` URL.
7. Apps Script → Project Settings → Script Properties: `MONRI_TG_WEBHOOK_URL` = URL Worker, `MONRI_TG_WEBHOOK_SECRET` = той самий секрет. Збережіть наявні Telegram-параметри.
8. Запустіть `monriEnableWebhook` в Apps Script після налаштування, а потім протестуйте повідомлення у групі. За потреби поверніть опитування функцією `monriRestorePolling`.

## Важливо
- **Автоматично розгортаються лише сайт і Worker**. Apps Script навмисно оновлюється вручну: у проєкті є `Код.gs`, який не можна втратити.
- Webhook не гарантує реакцію строго за 5 секунд.
- Зміни у GitHub не потрапляють у репозиторій автоматично з цього архіву: завантажте файли й зробіть commit.
- Worker перевіряє заголовок Telegram; GAS перевіряє секрет. Не розміщуйте секрети у frontend.
