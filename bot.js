// bot.js
// =========================
// Телеграм-бот для чтения чеков и записи в Excel
// =========================

// npm i node-telegram-bot-api @google-cloud/vision exceljs axios

// Загружаем переменные окружения из .env, если файл существует
try { require('dotenv').config(); } catch (e) {}

const TelegramBot = require('node-telegram-bot-api');
const vision = require('@google-cloud/vision');
const ExcelJS = require('exceljs');
const axios = require('axios');
const fs = require('fs');
const path = require('path');

// ========== НАСТРОЙКИ ==========

// токен бота из BotFather
const TELEGRAM_TOKEN = process.env.TELEGRAM_BOT_TOKEN || 'PUT_YOUR_TELEGRAM_TOKEN_HERE';

// путь к файлу конфигурации (где будет храниться ссылка/путь к Excel)
const CONFIG_FILE = path.join(__dirname, 'config.json');

// Google Cloud Vision использует GOOGLE_APPLICATION_CREDENTIALS
// укажи путь к JSON-ключу: export GOOGLE_APPLICATION_CREDENTIALS="/path/key.json"
if (!process.env.GOOGLE_APPLICATION_CREDENTIALS) {
    console.warn('[Предупреждение] Переменная окружения GOOGLE_APPLICATION_CREDENTIALS не установлена.\n' +
        'Vision API попытается использовать учетные данные по умолчанию (ADC).\n' +
        'Если возникнут ошибки аутентификации, укажи путь к JSON ключу в .env или в переменной окружения.');
}
const visionClient = new vision.ImageAnnotatorClient();

// ========== УТИЛИТЫ ДЛЯ КОНФИГА ==========

function loadConfig() {
    try {
        if (!fs.existsSync(CONFIG_FILE)) {
            return {};
        }
        const raw = fs.readFileSync(CONFIG_FILE, 'utf8');
        return JSON.parse(raw);
    } catch (e) {
        console.error('Ошибка чтения config.json:', e);
        return {};
    }
}

function saveConfig(config) {
    try {
        fs.writeFileSync(CONFIG_FILE, JSON.stringify(config, null, 2), 'utf8');
    } catch (e) {
        console.error('Ошибка записи config.json:', e);
    }
}

// ========== РАБОТА С EXCEL ==========

async function appendToExcel(excelPath, data) {
    // data = { date, merchant, total, rawText }

    const workbook = new ExcelJS.Workbook();
    let worksheet;

    if (fs.existsSync(excelPath)) {
        await workbook.xlsx.readFile(excelPath);
        worksheet = workbook.getWorksheet('Expenses') || workbook.worksheets[0];
    } else {
        worksheet = workbook.addWorksheet('Expenses');
        worksheet.addRow(['Дата', 'Магазин', 'Сумма', 'Сырой текст']); // заголовки
    }

    worksheet.addRow([
        data.date || '',
        data.merchant || '',
        data.total != null ? data.total : '',
        data.rawText || '',
    ]);

    await workbook.xlsx.writeFile(excelPath);
}

// ========== ПАРСИНГ ТЕКСТА ЧЕКА ==========

function extractReceiptData(text) {
    const lines = text
        .split(/\r?\n/)
        .map(l => l.trim())
        .filter(Boolean);

    let merchant = lines[0] || '';

    // Поиск даты (dd.mm.yyyy, dd/mm/yyyy и т.п.)
    const dateRegex =
        /(\b\d{1,2}[./-]\d{1,2}[./-]\d{2,4}\b)/;
    let dateMatch = text.match(dateRegex);
    let date = dateMatch ? dateMatch[1] : '';

    // Поиск строки с итого / суммой
    let total = null;
    const totalRegex =
        /(итого|итог|к оплате|сумма|total)[^0-9]*([\d\s]+[.,]\d{2})/i;

    for (const line of lines) {
        const m = line.match(totalRegex);
        if (m && m[2]) {
            const numStr = m[2].replace(/\s/g, '').replace(',', '.');
            const parsed = parseFloat(numStr);
            if (!isNaN(parsed)) {
                total = parsed;
                break;
            }
        }
    }

    // fallback: самая большая "похожая на цену" цифра
    if (total == null) {
        let max = null;
        const numberRegex = /([\d\s]+[.,]\d{2})/g;
        let m;
        while ((m = numberRegex.exec(text)) !== null) {
            const numStr = m[1].replace(/\s/g, '').replace(',', '.');
            const parsed = parseFloat(numStr);
            if (!isNaN(parsed)) {
                if (max == null || parsed > max) {
                    max = parsed;
                }
            }
        }
        total = max;
    }

    return { merchant, date, total, rawText: text };
}

// ========== СКАЧИВАНИЕ ФАЙЛА ИЗ TELEGRAM ==========

async function downloadTelegramFile(filePath) {
    const url = `https://api.telegram.org/file/bot${TELEGRAM_TOKEN}/${filePath}`;

    const response = await axios.get(url, { responseType: 'arraybuffer' });
    return Buffer.from(response.data);
}

// ========== РАБОТА С GOOGLE CLOUD VISION ==========

async function recognizeTextFromImageBuffer(buffer) {
    const [result] = await visionClient.textDetection(buffer);
    const detections = result.textAnnotations;
    if (!detections || detections.length === 0) {
        return '';
    }
    return detections[0].description || '';
}

// ========== НАЧАЛО: ИНИЦИАЛИЗАЦИЯ БОТА ==========

if (!TELEGRAM_TOKEN || TELEGRAM_TOKEN === 'PUT_YOUR_TELEGRAM_TOKEN_HERE') {
    console.error('Укажи TELEGRAM_BOT_TOKEN через переменную окружения или в коде.');
    process.exit(1);
}

const bot = new TelegramBot(TELEGRAM_TOKEN, { polling: true });

// ========== КОМАНДЫ ==========

// /start
bot.onText(/\/start/, (msg) => {
    const chatId = msg.chat.id;
    bot.sendMessage(
        chatId,
        [
            'Привет! Я бот для чтения чеков 🧾',
            '',
            '1️⃣ Сначала задай Excel-файл для записи:',
            '/setexcel ПУТЬ_К_ФАЙЛУ.xlsx',
            '',
            'Например:',
            '`/setexcel ./expenses.xlsx`',
            '',
            '2️⃣ Потом просто пришли мне фото чека — я распознаю сумму, дату и магазин и допишу строку в файл.',
        ].join('\n'),
        { parse_mode: 'Markdown' }
    );
});

// /setexcel <path>
bot.onText(/\/setexcel(?:\s+(.+))?/, (msg, match) => {
    const chatId = msg.chat.id;
    const excelPath = match[1] && match[1].trim();

    if (!excelPath) {
        bot.sendMessage(
            chatId,
            'Использование:\n`/setexcel ./expenses.xlsx`',
            { parse_mode: 'Markdown' }
        );
        return;
    }

    const config = loadConfig();
    config.excelPath = excelPath;
    saveConfig(config);

    bot.sendMessage(
        chatId,
        `Ок! Буду записывать данные в файл:\n\`${excelPath}\``,
        { parse_mode: 'Markdown' }
    );
});

// /getexcel
bot.onText(/\/getexcel/, (msg) => {
    const chatId = msg.chat.id;
    const config = loadConfig();

    if (!config.excelPath) {
        bot.sendMessage(chatId, 'Excel файл ещё не настроен. Используй команду /setexcel');
        return;
    }

    bot.sendMessage(
        chatId,
        `Текущий Excel-файл:\n\`${config.excelPath}\``,
        { parse_mode: 'Markdown' }
    );
});

// ========== ОБРАБОТКА ФОТО ==========

bot.on('photo', async (msg) => {
    const chatId = msg.chat.id;
    const config = loadConfig();

    if (!config.excelPath) {
        bot.sendMessage(chatId, 'Сначала задай Excel-файл через /setexcel');
        return;
    }

    const photos = msg.photo;
    if (!photos || photos.length === 0) {
        bot.sendMessage(chatId, 'Не вижу фото 🤔 Попробуй ещё раз.');
        return;
    }

    // Берём самое большое по размеру фото
    const fileId = photos[photos.length - 1].file_id;

    try {
        bot.sendMessage(chatId, 'Обрабатываю чек... ⏳');

        const file = await bot.getFile(fileId);
        const buffer = await downloadTelegramFile(file.file_path);

        const text = await recognizeTextFromImageBuffer(buffer);

        if (!text.trim()) {
            bot.sendMessage(chatId, 'Не удалось распознать текст на чеке 😔 Попробуй сделать более чёткое фото.');
            return;
        }

        const receiptData = extractReceiptData(text);
        await appendToExcel(config.excelPath, receiptData);

        let reply = 'Готово! Я записал строку в Excel:\n';
        reply += `Магазин: *${receiptData.merchant || '—'}*\n`;
        reply += `Дата: *${receiptData.date || '—'}*\n`;
        reply += `Сумма: *${receiptData.total != null ? receiptData.total : '—'}*`;

        bot.sendMessage(chatId, reply, { parse_mode: 'Markdown' });
    } catch (err) {
        console.error('Ошибка при обработке фото:', err);
        bot.sendMessage(
            chatId,
            'Произошла ошибка при обработке чека. Проверь настройки и попробуй ещё раз.'
        );
    }
});

// На всякий случай обработка других типов сообщений
bot.on('message', (msg) => {
    if (!msg.photo && !/^\/(start|setexcel|getexcel)/.test(msg.text || '')) {
        bot.sendMessage(
            msg.chat.id,
            'Пришли мне фото чека, или используй команды:\n/start\n/setexcel\n/getexcel'
        );
    }
});
