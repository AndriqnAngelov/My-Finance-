# My Finance

PWA за лични приходи и разходи. Входът е чрез Microsoft identity platform (MSAL) и данните се съхраняват като JSON файл в OneDrive.

## Microsoft Entra настройка
- Application (client) ID: `c363af76-ef0f-4d7a-a293-d2d30c1a899f`
- Supported account types: организационни акаунти (organizations).
- Microsoft Graph delegated permissions: `User.Read` and `Files.ReadWrite`.
- Authentication platform: Single-page application (SPA).
- Redirect URI трябва да е точният GitHub Pages адрес, например `https://USERNAME.github.io/My-Finance/`.
- Няма client secret. OAuth flow е MSAL authorization code + PKCE.

## Данни
Записите се пазят в `My Folder/My_Finance/my-finance-data.json` в OneDrive. Папката `My Folder/My_Finance` трябва вече да съществува. Приложението не използва Supabase.

## Локална разработка
`npm install` и `npm run dev`. При нужда задайте `VITE_MICROSOFT_CLIENT_ID` в локален `.env`.

## GitHub Pages
Проектът използва Vite base path `/My-Finance/` при GitHub Actions. Добавете workflow за build/deploy или използвайте GitHub Pages Actions.
