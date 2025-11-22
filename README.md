# Telegram Pricing Check Bot

Telegram bot that reads receipt photos using Google Cloud Vision OCR and appends parsed data (date, merchant, total) to an Excel file.

## Features
- Accepts receipt photos sent to the bot
- Uses Google Cloud Vision OCR to recognize text
- Extracts date, merchant (first line), and total amount using heuristics
- Appends the data to a configurable Excel file (XLSX)

## Requirements
- Node.js 18+
- A Telegram bot token from @BotFather
- A Google Cloud project with Vision API enabled and a service account JSON key

## Setup

1) Clone the repository

```powershell
git clone https://github.com/CredoRevolution/telegram-pricing-check-bot.git
cd telegram-pricing-check-bot
```

2) Install dependencies

```powershell
npm install
```

3) Configure environment variables

- Copy .env.example to .env and fill values:

```
TELEGRAM_BOT_TOKEN=123456:ABC...
GOOGLE_APPLICATION_CREDENTIALS=C:\\path\\to\\your\\vision-key.json
```

- Alternatively set variables in your shell before running:

```powershell
$env:TELEGRAM_BOT_TOKEN = "123456:ABC..."
$env:GOOGLE_APPLICATION_CREDENTIALS = "C:\\path\\to\\vision-key.json"
```

4) Run the bot

```powershell
npm start
```

When the bot starts, open your Telegram and talk to your bot.

## Usage

- /start — Shows help
- /setexcel <path> — Set path to your Excel file to append rows, for example:
  - `/setexcel ./expenses.xlsx`
- /getexcel — Shows current Excel file path
- Send a photo of a receipt — Bot OCRs it and appends a row to your Excel

Excel file will contain columns: Дата, Магазин, Сумма, Сырой текст.

## Google Cloud Vision

- Enable Vision API in Google Cloud Console
- Create a service account and download the JSON key
- Provide its path via GOOGLE_APPLICATION_CREDENTIALS environment variable

## Deploy / Run as a service

- You can run on a server (Windows or Linux). Make sure the environment variables are set and the process is kept alive (pm2, systemd, NSSM, etc.).

## Commit hygiene

- Secrets must not be committed. .gitignore excludes .env and credential files
- node_modules, logs, Excel outputs are ignored as well

## Push this project to your GitHub repo

If this folder is not already a git repo or has a different remote, run these commands in PowerShell from the project root:

```powershell
git init
git add .
git commit -m "Initial commit: Telegram Pricing Check Bot"

git branch -M main
git remote add origin https://github.com/CredoRevolution/telegram-pricing-check-bot.git
git push -u origin main
```

If the remote already exists but points elsewhere, update it:

```powershell
git remote set-url origin https://github.com/CredoRevolution/telegram-pricing-check-bot.git
git push -u origin main
```

Make sure you have access rights to the GitHub repo and are authenticated (Git Credential Manager, PAT, or SSH).

## Troubleshooting

- Missing token: Ensure TELEGRAM_BOT_TOKEN is set
- Missing Google credentials: Ensure GOOGLE_APPLICATION_CREDENTIALS points to a valid JSON key file
- Vision API errors: Confirm the API is enabled and the service account has permissions
- Excel writing errors: Verify the path you provide in /setexcel is writable
