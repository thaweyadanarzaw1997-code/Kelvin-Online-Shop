const express = require('express');
const bodyParser = require('body-parser');
const axios = require('axios');
const crypto = require('crypto');
const { google } = require('googleapis');
const multer = require('multer');
const cloudinary = require('cloudinary').v2;
const XLSX = require('xlsx');
const fs = require('fs');
const cors = require('cors');

const app = express();
app.use(cors());
app.use(bodyParser.json({ limit: '50mb' }));
app.use(bodyParser.urlencoded({ extended: true, limit: '50mb' }));

const upload = multer({ dest: '/tmp/' });

const TELEGRAM_BOT_TOKEN = process.env.TELEGRAM_BOT_TOKEN;
const ADMIN_CHAT_ID = process.env.ADMIN_CHAT_ID;
const GOOGLE_SHEET_ID = process.env.GOOGLE_SHEET_ID;

cloudinary.config({
  cloud_name: process.env.CLOUDINARY_CLOUD_NAME,
  api_key: process.env.CLOUDINARY_API_KEY,
  api_secret: process.env.CLOUDINARY_API_SECRET
});

// Google Sheets Authentication
let auth;
try {
  let privateKey = process.env.GOOGLE_PRIVATE_KEY || '';
  if (privateKey.includes('\\n')) {
    privateKey = privateKey.replace(/\\n/g, '\n');
  }

  if (process.env.GOOGLE_CLIENT_EMAIL && privateKey) {
    auth = new google.auth.GoogleAuth({
      credentials: {
        client_email: process.env.GOOGLE_CLIENT_EMAIL,
        private_key: privateKey,
      },
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    console.log("Google Auth initialized successfully for:", process.env.GOOGLE_CLIENT_EMAIL);
  }
} catch (e) {
  console.error("Google Auth Initialization Error:", e.message);
}

const sheets = google.sheets({ version: 'v4', auth });
const adminStates = {};

// =========================================================
// Security Helpers (Random English Order ID + Anti-Abuse)
// =========================================================
const trackRateLimitMap = new Map();

function isRateLimited(ip, maxRequests = 15, windowMs = 60 * 1000) {
  const now = Date.now();
  const entry = trackRateLimitMap.get(ip) || { count: 0, startTime: now };
  if (now - entry.startTime > windowMs) {
    trackRateLimitMap.set(ip, { count: 1, startTime: now });
    return false;
  }
  entry.count += 1;
  trackRateLimitMap.set(ip, entry);
  return entry.count > maxRequests;
}

function generateRandomOrderId(existingIds = new Set()) {
  // I နှင့် O ကိုဖယ်ထားသဖြင့် 1/0 နှင့် မမှားနိုင်ပါ (24^6 = 191M+ combinations/day)
  const letters = 'ABCDEFGHJKLMNPQRSTUVWXYZ';
  const todayStr = new Date().toISOString().split('T')[0].replace(/-/g, '');

  for (let attempt = 0; attempt < 25; attempt++) {
    const bytes = crypto.randomBytes(6);
    let randomPart = '';
    for (let i = 0; i < 6; i++) {
      randomPart += letters[bytes[i] % letters.length];
    }
    const candidate = `ORD-${todayStr}-${randomPart}`;
    if (!existingIds.has(candidate.toLowerCase())) {
      return candidate;
    }
  }
  // Fallback 8-char random English letters
  const bytes = crypto.randomBytes(8);
  let fallbackPart = '';
  for (let i = 0; i < 8; i++) fallbackPart += letters[bytes[i] % letters.length];
  return `ORD-${todayStr}-${fallbackPart}`;
}

function maskName(name) {
  const str = String(name || '').trim();
  if (!str) return 'Customer';
  if (str.length <= 2) return str[0] + '*';
  return str.slice(0, 2) + '***' + str.slice(-1);
}

function maskPhone(phone) {
  const str = String(phone || '').trim();
  if (str.length <= 4) return '****';
  return str.slice(0, 3) + '****' + str.slice(-3);
}

app.get('/', (req, res) => {
  res.send('Kelvin Online Shop Backend API is running!');
});

// 1. Get Items API
app.get('/api/items', async (req, res) => {
  try {
    if (!auth) {
      return res.status(500).json({ status: 'error', message: 'Google Auth is not initialized.' });
    }

    const response = await sheets.spreadsheets.values.get({
      spreadsheetId: GOOGLE_SHEET_ID,
      range: 'Sheet1!A:L',
    });

    const rows = response.data.values;
    if (!rows || rows.length < 2) {
      return res.json({ status: 'success', items: [], sysDate: new Date().toISOString().split('T')[0] });
    }

    let items = [];
    for (let i = 1; i < rows.length; i++) {
      let r = rows[i];
      items.push({
        productId: r[0] || '',
        productName: r[1] || '',
        imageUrl: r[2] || '',
        price3ml: Number(r[3]) || 0,
        price5ml: Number(r[4]) || 0,
        price10ml: Number(r[5]) || 0,
        price30ml: Number(r[6]) || 0,
        price100ml: Number(r[7]) || 0,
        category: r[8] || 'All',
        type: r[9] || '',
        description: r[10] || '',
        status: r[11] || 'Active'
      });
    }

    res.json({ status: 'success', items, sysDate: new Date().toISOString().split('T')[0] });
  } catch (err) {
    console.error("Error fetching items:", err.message);
    res.status(500).json({ status: 'error', message: err.toString() });
  }
});

// 2. Customer Order API (Sheet2!A:M Structure Preserved + Random English Order ID)
app.post('/api/order', async (req, res) => {
  try {
    const data = req.body;
    let photoUrl = "";

    if (data.photoBase64) {
      const uploadResponse = await cloudinary.uploader.upload(`data:image/jpeg;base64,${data.photoBase64}`, {
        folder: 'fragrance_vouchers'
      });
      photoUrl = uploadResponse.secure_url;
    }

    const items = typeof data.items === 'string' ? JSON.parse(data.items) : data.items;

    // Fetch existing Order IDs (Col K) to guarantee 100% uniqueness
    const sheetData = await sheets.spreadsheets.values.get({
      spreadsheetId: GOOGLE_SHEET_ID,
      range: 'Sheet2!K:K',
    });

    const existingIds = new Set(
      (sheetData.data.values || [])
        .map(r => (r[0] || '').toString().trim().toLowerCase())
        .filter(Boolean)
    );

    const orderId = generateRandomOrderId(existingIds);
    const totalAmount = items.reduce((sum, i) => sum + (Number(i.price) * Number(i.quantity)), 0);

    // Exact Sheet2!A:M column order
    let rowValues = [
      data.date,                                               // A: Date
      data.customer,                                           // B: Customer
      data.phone,                                              // C: Phone
      data.viber || '',                                        // D: Viber
      data.address,                                            // E: Address
      items.map(i => `${i.name} (x${i.quantity})`).join(', '), // F: ItemName
      totalAmount,                                             // G: Price (Total)
      "Pending",                                               // H: Status
      photoUrl,                                                // I: Photo URL
      data.paymentMethod,                                      // J: Payment Method
      orderId,                                                 // K: Order ID (Random English)
      "",                                                      // L: Way Bill
      "Pending"                                                // M: Status
    ];

    await sheets.spreadsheets.values.append({
      spreadsheetId: GOOGLE_SHEET_ID,
      range: 'Sheet2!A:M',
      valueInputOption: 'USER_ENTERED',
      requestBody: { values: [rowValues] }
    });

    const deliActionNote = data.paymentMethod === 'Cash on Delivery'
      ? `\n⚠️ *COD:* ဖုန်းဆက်ပြီး Deli ခ ကြိုလွှဲခိုင်းရန်`
      : `\n🛵 *Delivery:* Customer ဘက်မှ သီးသန့်ရှင်းမည်`;

    const caption = `✨ *FRAGRANCE BY KELVIN* ✨\n` +
                    `━━━━━━━━━━━━━━━━━━━\n` +
                    `🛒 *New Order Received*\n\n` +
                    `🆔 Order ID: \`${orderId}\`\n` +
                    `👤 Name: ${data.customer}\n` +
                    `📞 Phone: ${data.phone}\n` +
                    `📍 Address: ${data.address}\n` +
                    `🛍 Items: ${rowValues[5]}\n` +
                    `💰 Payment: ${data.paymentMethod}\n` +
                    `💵 Total: ${totalAmount.toLocaleString()} Ks` +
                    `${deliActionNote}`;

    const inlineKeyboard = {
      inline_keyboard: [
        [
          { text: "➕ Add WayBill", callback_data: `add_wb_${orderId}` },
          { text: "❌ Cancel", callback_data: `cancel_${orderId}` }
        ]
      ]
    };

    if (photoUrl) {
      await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendPhoto`, {
        chat_id: ADMIN_CHAT_ID, photo: photoUrl, caption: caption, parse_mode: 'Markdown', reply_markup: inlineKeyboard
      });
    } else {
      await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`, {
        chat_id: ADMIN_CHAT_ID, text: caption, parse_mode: 'Markdown', reply_markup: inlineKeyboard
      });
    }

    res.json({ result: 'success', orderId });
  } catch (err) {
    console.error("Order Error:", err.message);
    res.status(500).json({ result: 'error', message: err.toString() });
  }
});

// 3. Public Order Tracking API (Exact Random Order ID Only + Rate Limit + PII Masking)
app.get('/api/order-status', async (req, res) => {
  try {
    const clientIp = (req.headers['x-forwarded-for'] || req.socket.remoteAddress || 'unknown').toString().split(',')[0].trim();
    if (isRateLimited(clientIp, 15, 60 * 1000)) {
      return res.status(429).json({
        result: 'error',
        message: 'တောင်းဆိုမှု အကြိမ်ရေ များနေပါသည်။ ၁ မိနစ်ခန့် စောင့်ပြီး ထပ်မံစစ်ဆေးပါ။'
      });
    }

    const orderIdQuery = (req.query.orderId || req.query.q || '').toString().trim();
    if (!orderIdQuery || orderIdQuery.length < 10) {
      return res.status(400).json({
        result: 'error',
        message: 'Order ID အပြည့်အစုံ မှန်ကန်စွာ ရိုက်ထည့်ပါ (ဥပမာ: ORD-20261212-KXMWRP)'
      });
    }

    const sheetRes = await sheets.spreadsheets.values.get({
      spreadsheetId: GOOGLE_SHEET_ID,
      range: 'Sheet2!A:M',
    });

    const rows = sheetRes.data.values || [];
    let foundRow = null;

    for (let i = rows.length - 1; i >= 1; i--) {
      const cellOrderId = (rows[i][10] || '').toString().trim();
      if (cellOrderId && cellOrderId.toLowerCase() === orderIdQuery.toLowerCase()) {
        foundRow = rows[i];
        break;
      }
    }

    if (!foundRow) {
      return res.json({ result: 'not_found', order: null });
    }

    // Col H is primary Status; fallback to Col M if H is empty
    const currentStatus = (foundRow[7] || foundRow[12] || 'Pending').toString().trim();

    return res.json({
      result: 'success',
      order: {
        orderId: foundRow[10] || '',
        date: foundRow[0] || '',
        customer: maskName(foundRow[1]),
        phone: maskPhone(foundRow[2]),
        items: foundRow[5] || '',
        total: Number(foundRow[6] || 0),
        paymentMethod: foundRow[9] || '',
        status: currentStatus,
        waybill: (foundRow[11] || '').toString().trim()
      }
    });
  } catch (err) {
    console.error("Order Status Error:", err.message);
    return res.status(500).json({ result: 'error', message: 'Failed to fetch order status.' });
  }
});

// 4. Telegram Webhook
app.post('/api/telegram-webhook', upload.single('document'), async (req, res) => {
  try {
    const update = req.body;

    if (update.callback_query) {
      const cb = update.callback_query;
      const chatId = cb.message.chat.id;
      const messageId = cb.message.message_id;
      const data = cb.data;

      if (data.startsWith('add_wb_')) {
        const orderId = data.replace('add_wb_', '');
        adminStates[chatId] = { action: 'waiting_waybill', orderId };
        await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`, {
          chat_id: chatId, text: `✍️ ကျေးဇူးပြု၍ Order ID (${orderId}) အတွက် WayBill နံပါတ်ကို ရိုက်ထည့်ပေးပါ:`
        });
      } else if (data.startsWith('cancel_')) {
        const orderId = data.replace('cancel_', '');
        await updateOrderStatus(orderId, 'Cancelled');
        await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`, {
          chat_id: chatId, text: `❌ Order ID (${orderId}) အား Cancel လုပ်လိုက်ပါပြီ။`
        });
        try {
          await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/editMessageReplyMarkup`, {
            chat_id: chatId, message_id: messageId, reply_markup: { inline_keyboard: [] }
          });
        } catch (e) {}
      }
      await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/answerCallbackQuery`, { callback_query_id: cb.id });
    }

    if (update.message) {
      const msg = update.message;
      const chatId = msg.chat.id;
      const textMsg = (msg.text || '').trim();

      if (textMsg === '/pending') {
        await sendOrdersListByStatus(chatId, 'Pending', true);
      }
      else if (textMsg === '/inprogress') {
        await sendOrdersListByStatus(chatId, 'In Progress', false);
      }
      else if (textMsg === '/finish') {
        await sendReportExcel(chatId, 'Finish');
      }
      else if (textMsg.toUpperCase().startsWith('/ORD-') || textMsg.toUpperCase().startsWith('ORD-')) {
        const lookupOrderId = textMsg.replace(/^\//, '');
        await sendVoucherCardByOrderId(chatId, lookupOrderId);
      }
      else if (adminStates[chatId] && adminStates[chatId].action === 'waiting_waybill') {
        const waybillNo = textMsg;
        const orderId = adminStates[chatId].orderId;
        delete adminStates[chatId];

        await updateOrderWaybillAndStatus(orderId, waybillNo, 'In Progress');
        await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`, {
          chat_id: chatId, text: `✅ Order ID (${orderId}) တွင် WayBill (${waybillNo}) ထည့်သွင်းပြီး Status ကို 'In Progress' သို့ ပြောင်းလိုက်ပါပြီ။`
        });
      }
      else if (msg.document) {
        const fileId = msg.document.file_id;
        const fileRes = await axios.get(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/getFile?file_id=${fileId}`);
        const filePath = fileRes.data.result.file_path;
        const downloadUrl = `https://api.telegram.org/file/bot${TELEGRAM_BOT_TOKEN}/${filePath}`;

        const excelResponse = await axios({ method: 'GET', url: downloadUrl, responseType: 'arraybuffer' });
        const tmpFilePath = `/tmp/${Date.now()}.xlsx`;
        fs.writeFileSync(tmpFilePath, excelResponse.data);

        const workbook = XLSX.readFile(tmpFilePath);
        const sheetName = workbook.SheetNames[0];
        const excelRows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1 });

        await processExcelUpload(excelRows, chatId);
        fs.unlinkSync(tmpFilePath);
      }
    }
    res.sendStatus(200);
  } catch (err) {
    console.error("Webhook Error:", err);
    res.sendStatus(500);
  }
});

// Sync BOTH Col H and Col M so Cancelled / Finish orders never stay out-of-sync
async function updateOrderStatus(orderId, status) {
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: GOOGLE_SHEET_ID, range: 'Sheet2!A:M' });
  const rows = res.data.values;
  if (!rows) return;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][10] && rows[i][10].toString().trim().toLowerCase() === orderId.toLowerCase()) {
      const rowIndex = i + 1;
      await sheets.spreadsheets.values.batchUpdate({
        spreadsheetId: GOOGLE_SHEET_ID,
        requestBody: {
          valueInputOption: 'USER_ENTERED',
          data: [
            { range: `Sheet2!H${rowIndex}`, values: [[status]] },
            { range: `Sheet2!M${rowIndex}`, values: [[status]] }
          ]
        }
      });
      break;
    }
  }
}

async function updateOrderWaybillAndStatus(orderId, waybill, status) {
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: GOOGLE_SHEET_ID, range: 'Sheet2!A:M' });
  const rows = res.data.values;
  if (!rows) return;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][10] && rows[i][10].toString().trim().toLowerCase() === orderId.toLowerCase()) {
      const rowIndex = i + 1;
      await sheets.spreadsheets.values.update({
        spreadsheetId: GOOGLE_SHEET_ID,
        range: `Sheet2!H${rowIndex}:M${rowIndex}`,
        valueInputOption: 'USER_ENTERED',
        requestBody: { values: [[status, rows[i][8] || '', rows[i][9] || '', rows[i][10], waybill, status]] }
      });
      break;
    }
  }
}

async function sendVoucherCardByOrderId(chatId, orderId) {
  try {
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: GOOGLE_SHEET_ID, range: 'Sheet2!A:M' });
    const rows = res.data.values || [];

    let foundRow = null;
    for (let r of rows.slice(1)) {
      if (r[10] && r[10].toString().trim().toLowerCase() === orderId.toLowerCase()) {
        foundRow = r;
        break;
      }
    }

    if (!foundRow) {
      await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`, {
        chat_id: chatId, text: `❌ Order ID (${orderId}) ကို ရှာမတွေ့ပါ။ နံပါတ်မှန်ကန်မှု ရှိမရှိ စစ်ဆေးပါ။`
      });
      return;
    }

    const actualOrderId = foundRow[10];
    const date = foundRow[0] || 'N/A';
    const customer = foundRow[1] || 'N/A';
    const phone = foundRow[2] || 'N/A';
    const address = foundRow[4] || 'N/A';
    const items = foundRow[5] || 'N/A';
    const total = Number(foundRow[6] || 0).toLocaleString() + ' Ks';
    const status = foundRow[7] || 'N/A';
    const photoUrl = foundRow[8] || '';
    const payment = foundRow[9] || 'N/A';
    const waybill = foundRow[11] || 'None';

    const voucherText = `✨ *FRAGRANCE BY KELVIN* ✨\n` +
                        `━━━━━━━━━━━━━━━━━━━\n` +
                        `📄 *OFFICIAL ORDER VOUCHER*\n\n` +
                        `🆔 Order ID: \`${actualOrderId}\`\n` +
                        `📅 Date: ${date}\n` +
                        `👤 Name: ${customer}\n` +
                        `📞 Phone: ${phone}\n` +
                        `📍 Address: ${address}\n\n` +
                        `🛍 *Items:* \n${items}\n\n` +
                        `💰 Payment: ${payment}\n` +
                        `💵 Total: ${total}\n` +
                        `📦 Status: ${status}\n` +
                        `🚚 Waybill: ${waybill}\n` +
                        `━━━━━━━━━━━━━━━━━━━\n` +
                        `_Thank you for shopping with us!_`;

    let keyboardRows = [];
    if (status === 'Pending') {
      keyboardRows.push([
        { text: "➕ Add WayBill", callback_data: `add_wb_${actualOrderId}` },
        { text: "❌ Cancel", callback_data: `cancel_${actualOrderId}` }
      ]);
    } else if (status === 'In Progress') {
      keyboardRows.push([
        { text: "❌ Cancel", callback_data: `cancel_${actualOrderId}` }
      ]);
    }

    const replyMarkup = keyboardRows.length > 0 ? { inline_keyboard: keyboardRows } : undefined;

    if (photoUrl && photoUrl.startsWith('http')) {
      await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendPhoto`, {
        chat_id: chatId, photo: photoUrl, caption: voucherText, parse_mode: 'Markdown', reply_markup: replyMarkup
      });
    } else {
      await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`, {
        chat_id: chatId, text: voucherText, parse_mode: 'Markdown', reply_markup: replyMarkup
      });
    }
  } catch (err) {
    console.error("Voucher Error:", err);
    await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`, {
      chat_id: chatId, text: `⚠️ Error: ${err.message}`
    });
  }
}

async function sendOrdersListByStatus(chatId, statusFilter, showAddWbButton) {
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: GOOGLE_SHEET_ID, range: 'Sheet2!A:M' });
  const rows = (res.data.values || []).slice(1);

  // Col H is primary status (prevents Cancelled orders from appearing)
  let filtered = rows.filter(r => (r[7] || '').toString().trim() === statusFilter);

  if (filtered.length === 0) {
    await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`, {
      chat_id: chatId, text: `📭 ${statusFilter} Orders များ မရှိသေးပါ။`
    });
    return;
  }

  for (let r of filtered) {
    const orderId = r[10] || 'N/A';
    const customer = r[1] || 'N/A';
    const phone = r[2] || 'N/A';
    const address = r[4] || 'N/A';
    const items = r[5] || 'N/A';
    const total = r[6] || 0;
    const payment = r[9] || 'N/A';

    const text = `✨ *FRAGRANCE BY KELVIN* ✨\n\n` +
                 `📦 *${statusFilter} Order*\n\n` +
                 `🆔 Order ID: \`${orderId}\`\n` +
                 `👤 Name: ${customer}\n` +
                 `📞 Phone: ${phone}\n` +
                 `📍 Address: ${address}\n` +
                 `🛍 Items: ${items}\n` +
                 `💰 Payment: ${payment}\n` +
                 `💵 Total: ${Number(total).toLocaleString()} Ks`;

    let keyboardRows = [];
    if (showAddWbButton) {
      keyboardRows.push([
        { text: "➕ Add WayBill", callback_data: `add_wb_${orderId}` },
        { text: "❌ Cancel", callback_data: `cancel_${orderId}` }
      ]);
    } else {
      keyboardRows.push([
        { text: "❌ Cancel", callback_data: `cancel_${orderId}` }
      ]);
    }

    await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`, {
      chat_id: chatId, text: text, parse_mode: 'Markdown', reply_markup: { inline_keyboard: keyboardRows }
    });
  }
}

async function processExcelUpload(excelRows, chatId) {
  const sheet3Res = await sheets.spreadsheets.values.get({ spreadsheetId: GOOGLE_SHEET_ID, range: 'Sheet3!A:Z' });
  const sheet3Values = sheet3Res.data.values || [];
  const sheet2Res = await sheets.spreadsheets.values.get({ spreadsheetId: GOOGLE_SHEET_ID, range: 'Sheet2!A:M' });
  const sheet2Rows = sheet2Res.data.values || [];

  const existingWaybillsSheet3 = new Set();
  for (let r of sheet3Values.slice(1)) {
    for (let cell of r) {
      if (cell) existingWaybillsSheet3.add(cell.toString().trim());
    }
  }

  let newRowsCount = 0;
  let updatedOrdersCount = 0;

  for (let i = 1; i < excelRows.length; i++) {
    const row = excelRows[i];
    if (!row || row.length === 0) continue;

    let waybill = '';
    for (let idx of [4, 3, 2, 1, 0]) {
      if (row[idx] && row[idx].toString().trim() !== '') {
        waybill = row[idx].toString().trim();
        break;
      }
    }
    if (!waybill) continue;

    if (!existingWaybillsSheet3.has(waybill)) {
      await sheets.spreadsheets.values.append({
        spreadsheetId: GOOGLE_SHEET_ID, range: 'Sheet3!A:O',
        valueInputOption: 'USER_ENTERED', requestBody: { values: [row] }
      });
      existingWaybillsSheet3.add(waybill);
      newRowsCount++;
    }

    for (let j = 1; j < sheet2Rows.length; j++) {
      const s2Row = sheet2Rows[j];
      const s2OrderId = (s2Row[10] || '').toString().trim();
      const s2Waybill = (s2Row[11] || '').toString().trim();

      let matchFound = false;
      if (s2Waybill && s2Waybill.toLowerCase() === waybill.toLowerCase()) {
        matchFound = true;
      } else {
        for (let cell of row) {
          if (cell && s2OrderId && cell.toString().trim().toLowerCase() === s2OrderId.toLowerCase()) {
            matchFound = true;
            break;
          }
        }
      }

      if (matchFound) {
        const rowIndex = j + 1;
        await sheets.spreadsheets.values.batchUpdate({
          spreadsheetId: GOOGLE_SHEET_ID,
          requestBody: {
            valueInputOption: 'USER_ENTERED',
            data: [
              { range: `Sheet2!H${rowIndex}`, values: [["Finish"]] },
              { range: `Sheet2!M${rowIndex}`, values: [["Finish"]] }
            ]
          }
        });
        updatedOrdersCount++;
      }
    }
  }

  await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`, {
    chat_id: chatId,
    text: `📊 Excel Upload အောင်မြင်ပါသည်။\n- Sheet 3 သို့ အသစ်ထည့်သွင်းမှု: ${newRowsCount} ခု\n- Finish သို့ ပြောင်းလဲပြီးစီးမှု: ${updatedOrdersCount} ခု`
  });
}

async function sendReportExcel(chatId, statusFilter) {
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: GOOGLE_SHEET_ID, range: 'Sheet2!A:M' });
  const rows = (res.data.values || []).slice(1);

  let filtered = rows.filter(r => (r[7] || '').toString().trim() === statusFilter);
  let wbData = [["Date", "Customer", "Phone", "Address", "Items", "Total", "Status", "Payment", "OrderID", "Waybill"]];
  filtered.forEach(r => {
    wbData.push([r[0] || '', r[1] || '', r[2] || '', r[4] || '', r[5] || '', r[6] || 0, r[7] || '', r[9] || '', r[10] || '', r[11] || '']);
  });

  const ws = XLSX.utils.aoa_to_sheet(wbData);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, `${statusFilter} Orders`);

  const filePath = `/tmp/${statusFilter}_Report.xlsx`;
  XLSX.writeFile(wb, filePath);

  const formData = new (require('form-data'))();
  formData.append('chat_id', chatId);
  formData.append('document', fs.createReadStream(filePath), { filename: `${statusFilter}_Report.xlsx` });
  formData.append('caption', `📋 Report for Status: *${statusFilter}*`);

  await axios.post(`https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendDocument`, formData, {
    headers: formData.getHeaders()
  });

  fs.unlinkSync(filePath);
}

if (!process.env.VERCEL) {
  const PORT = process.env.PORT || 3000;
  app.listen(PORT, () => console.log(`Server running on port ${PORT}`));
}

module.exports = app;
