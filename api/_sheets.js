const { google } = require('googleapis');

const MONTH_ALIASES = [
  ['jan', 'january'],
  ['feb', 'february'],
  ['mar', 'march'],
  ['apr', 'april', 'apirl'],
  ['may'],
  ['jun', 'june'],
  ['jul', 'july'],
  ['aug', 'august'],
  ['sep', 'sept', 'september'],
  ['oct', 'october'],
  ['nov', 'november'],
  ['dec', 'december']
];

const YGN_SUBGROUPS = new Set(['1ST', '2ND', '3RD', '4TH', '5TH', '6TH', '7TH', '8TH', 'PNSR', '']);

function getAuthClient() {
  const email = process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL;
  let privateKey = process.env.GOOGLE_PRIVATE_KEY;

  if (!email || !privateKey) {
    throw new Error('Missing GOOGLE_SERVICE_ACCOUNT_EMAIL or GOOGLE_PRIVATE_KEY env variables.');
  }

  // Handle escaped newlines and accidental surrounding quotes in Vercel Env
  privateKey = privateKey.replace(/^"|"$/g, '').replace(/\\n/g, '\n');

  return new google.auth.JWT({
    email,
    key: privateKey,
    scopes: ['https://www.googleapis.com/auth/spreadsheets']
  });
}

function getSheetsApi() {
  const auth = getAuthClient();
  return google.sheets({ version: 'v4', auth });
}

function colToLetter(colIdx) {
  let letter = '';
  let n = colIdx + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    n = Math.floor((n - 1) / 26);
  }
  return letter;
}

function serialToIsoDate(serial) {
  const base = Date.UTC(1899, 11, 30);
  const dt = new Date(base + Math.round(serial) * 86400000);
  const y = dt.getUTCFullYear();
  const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
  const d = String(dt.getUTCDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

function parseHeaderDate(raw) {
  if (raw === null || raw === undefined || raw === '') return null;

  if (typeof raw === 'number' && raw > 40000 && raw < 65000) {
    return serialToIsoDate(raw);
  }

  const str = String(raw).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;

  // Fallback for formatted date strings (e.g., "22-Dec-2026" or "12/22/2026")
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    const y = parsed.getFullYear();
    const m = String(parsed.getMonth() + 1).padStart(2, '0');
    const d = String(parsed.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  return null;
}

function parseCashValue(raw) {
  // Empty cell => Not yet submitted (null)
  if (raw === null || raw === undefined || String(raw).trim() === '') {
    return null;
  }
  // Numeric 0 => Submitted as 0
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : null;
  }

  let s = String(raw).trim().replace(/,/g, '').replace(/\s+/g, '');
  // Handle typos like "13.062.700" (multiple dots used as thousand separators)
  const dotCount = (s.match(/\./g) || []).length;
  if (dotCount > 1) {
    s = s.replace(/\./g, '');
  }
  const num = Number(s);
  return Number.isFinite(num) ? num : null;
}

function getMyanmarTodayIso() {
  const now = new Date();
  const mmt = new Date(now.getTime() + 6.5 * 60 * 60 * 1000);
  const y = mmt.getUTCFullYear();
  const m = String(mmt.getUTCMonth() + 1).padStart(2, '0');
  const d = String(mmt.getUTCDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

async function resolveSheetName(sheetsApi, spreadsheetId, dateStr, requestedSheet) {
  const meta = await sheetsApi.spreadsheets.get({
    spreadsheetId,
    fields: 'sheets.properties.title'
  });

  const titles = (meta.data.sheets || []).map((s) => s.properties.title);
  if (requestedSheet && titles.includes(requestedSheet)) {
    return { sheetName: requestedSheet, allSheets: titles };
  }

  const [yearStr, monthStr] = dateStr.split('-');
  const monthIdx = parseInt(monthStr, 10) - 1;
  const yy = yearStr.slice(-2);
  const aliases = MONTH_ALIASES[monthIdx] || [];

  // Match sheet names like Dec26, Dec-26, June26, April25, Dec 26, Dec2026
  const matched = titles.find((title) => {
    const clean = title.toLowerCase().replace(/[^a-z0-9]/g, '');
    return aliases.some((m) => clean === `${m}${yy}` || clean === `${m}${yearStr}`);
  });

  if (!matched) {
    throw new Error(`No sheet tab found for date ${dateStr}. Available recent tabs: ${titles.slice(0, 10).join(', ')}`);
  }

  return { sheetName: matched, allSheets: titles };
}

async function loadDailyData(dateStr, requestedSheet) {
  const spreadsheetId = process.env.GOOGLE_SHEET_ID;
  if (!spreadsheetId) throw new Error('Missing GOOGLE_SHEET_ID env variable.');

  const targetDate = dateStr || getMyanmarTodayIso();
  const sheetsApi = getSheetsApi();
  const { sheetName, allSheets } = await resolveSheetName(sheetsApi, spreadsheetId, targetDate, requestedSheet);

  // Read A1:EA80 in one fast API call
  const range = `'${sheetName}'!A1:EA80`;
  const resp = await sheetsApi.spreadsheets.values.get({
    spreadsheetId,
    range,
    valueRenderOption: 'UNFORMATTED_VALUE'
  });

  const rows = resp.data.values || [];
  if (rows.length < 3) {
    throw new Error(`Sheet "${sheetName}" appears empty or invalid.`);
  }

  // 1. Detect all date columns in Row 1
  const row1 = rows[0] || [];
  const availableDates = [];
  let dateColIndex = -1;

  for (let c = 4; c < row1.length; c++) {
    const iso = parseHeaderDate(row1[c]);
    if (iso) {
      availableDates.push({ date: iso, colIndex: c, colLetter: colToLetter(c) });
      if (iso === targetDate) {
        dateColIndex = c;
      }
    }
  }

  if (dateColIndex === -1) {
    throw new Error(`Date ${targetDate} was not found in Row 1 of sheet "${sheetName}".`);
  }

  // 2. Parse branches from Row 3 down to "Total" row
  const branches = [];
  for (let r = 2; r < rows.length; r++) {
    const row = rows[r] || [];
    const colA = String(row[0] || '').trim();
    const colB = String(row[1] || '').trim();
    const colC = String(row[2] || '').trim();
    const colD = String(row[3] || '').trim();

    if (colD.toLowerCase() === 'total') break;
    if (!colD) continue; // Skip blank divider row (e.g. Row 55)

    const isClosed = colA.toLowerCase() === 'close';
    const isBilling = /^billing/i.test(colD);

    // Normalize YGN branches where Col C is blank or route group (1st, 2nd, 3rd, 4th, 8th, PNSR)
    let city = colC;
    let subGroup = '';
    if (!isBilling && YGN_SUBGROUPS.has(colC.toUpperCase())) {
      subGroup = colC;
      city = 'YGN';
    } else if (!city) {
      city = 'OTHER';
    }

    const slot0 = parseCashValue(row[dateColIndex]);
    const slot1 = parseCashValue(row[dateColIndex + 1]);
    const slot2 = parseCashValue(row[dateColIndex + 2]);

    branches.push({
      rowNumber: r + 1, // 1-based Google Sheet row
      showroom: colD,
      city: city.trim(),
      rawCity: colC,
      subGroup,
      bankCar: colB.toLowerCase() === 'yes',
      note: colA,
      isClosed,
      isBilling,
      slots: [slot0, slot1, slot2] // [10:30 AM, 2:30 PM, 5:00 PM]
    });
  }

  return {
    sheetName,
    date: targetDate,
    dateColIndex,
    slotColumns: [
      colToLetter(dateColIndex),
      colToLetter(dateColIndex + 1),
      colToLetter(dateColIndex + 2)
    ],
    availableDates: availableDates.map((d) => d.date),
    allSheets,
    branches
  };
}

async function updateCashCell({ date, slotIndex, showroom, amount, sheet }) {
  const spreadsheetId = process.env.GOOGLE_SHEET_ID;
  if (!spreadsheetId) throw new Error('Missing GOOGLE_SHEET_ID env variable.');

  const slot = Number(slotIndex);
  if (![0, 1, 2].includes(slot)) {
    throw new Error('Invalid slotIndex. Must be 0 (10:30 AM), 1 (2:30 PM), or 2 (5:00 PM).');
  }

  const numericAmount = Number(amount);
  if (!Number.isFinite(numericAmount) || numericAmount < 0) {
    throw new Error('Invalid cash amount. Must be a non-negative number.');
  }

  const data = await loadDailyData(date, sheet);
  const targetShowroom = String(showroom || '').trim().toLowerCase();
  const branch = data.branches.find((b) => b.showroom.toLowerCase() === targetShowroom);

  if (!branch) {
    throw new Error(`Showroom "${showroom}" not found in sheet "${data.sheetName}".`);
  }

  const colLetter = colToLetter(data.dateColIndex + slot);
  const cellA1 = `'${data.sheetName}'!${colLetter}${branch.rowNumber}`;
  const previousValue = branch.slots[slot];

  const sheetsApi = getSheetsApi();
  await sheetsApi.spreadsheets.values.update({
    spreadsheetId,
    range: cellA1,
    valueInputOption: 'USER_ENTERED',
    requestBody: {
      values: [[numericAmount]]
    }
  });

  return {
    success: true,
    sheetName: data.sheetName,
    date: data.date,
    showroom: branch.showroom,
    city: branch.city,
    slotIndex: slot,
    cell: `${colLetter}${branch.rowNumber}`,
    previousValue,
    newValue: numericAmount
  };
}

function setCors(res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, X-API-Key');
}

function checkApiKey(req) {
  const configuredKey = process.env.PORTAL_API_KEY;
  if (!configuredKey) return true; // Optional security key
  return req.headers['x-api-key'] === configuredKey;
}

module.exports = {
  loadDailyData,
  updateCashCell,
  setCors,
  checkApiKey
};
