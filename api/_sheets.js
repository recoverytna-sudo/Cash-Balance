const { google } = require('googleapis');

const MONTH_SHORT_NAMES = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

const MONTH_ALIASES = [
  ['january', 'jan'],
  ['february', 'feb'],
  ['march', 'mar'],
  ['april', 'apirl', 'apr'],
  ['may'],
  ['june', 'jun'],
  ['july', 'jul'],
  ['august', 'aug'],
  ['september', 'sept', 'sep'],
  ['october', 'oct'],
  ['november', 'nov'],
  ['december', 'dec']
];

const YGN_SUBGROUPS = new Set(['1ST', '2ND', '3RD', '4TH', '5TH', '6TH', '7TH', '8TH', 'PNSR', '']);

// 10:30 AM, 2:30 PM, 5:00 PM as Excel/Google Sheets time fractions
const SLOT_TIME_VALUES = [10.5 / 24, 14.5 / 24, 17 / 24];

function getAuthClient() {
  const email = process.env.GOOGLE_SERVICE_ACCOUNT_EMAIL;
  let privateKey = process.env.GOOGLE_PRIVATE_KEY;

  if (!email || !privateKey) {
    throw new Error('Missing GOOGLE_SERVICE_ACCOUNT_EMAIL or GOOGLE_PRIVATE_KEY env variables.');
  }

  privateKey = privateKey.replace(/^"|"$/g, '').replace(/\\n/g, '\n');

  return new google.auth.JWT({
    email,
    key: privateKey,
    scopes: ['https://www.googleapis.com/auth/spreadsheets']
  });
}

function getSheetsApi() {
  return google.sheets({ version: 'v4', auth: getAuthClient() });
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

function isoDateToSerial(isoDate) {
  const [y, m, d] = isoDate.split('-').map(Number);
  const utc = Date.UTC(y, m - 1, d);
  const base = Date.UTC(1899, 11, 30);
  return Math.round((utc - base) / 86400000);
}

function parseHeaderDate(raw) {
  if (raw === null || raw === undefined || raw === '') return null;

  if (typeof raw === 'number' && raw > 40000 && raw < 65000) {
    return serialToIsoDate(raw);
  }

  const str = String(raw).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;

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
  if (raw === null || raw === undefined || String(raw).trim() === '') {
    return null;
  }
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : null;
  }

  let s = String(raw).trim().replace(/,/g, '').replace(/\s+/g, '');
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

function parseSheetMonthYear(title) {
  const clean = String(title || '').toLowerCase().replace(/[^a-z0-9]/g, '');
  for (let mIdx = 0; mIdx < MONTH_ALIASES.length; mIdx++) {
    for (const alias of MONTH_ALIASES[mIdx]) {
      const match = clean.match(new RegExp(`^${alias}(\\d{2}|\\d{4})$`));
      if (match) {
        let yr = parseInt(match[1], 10);
        if (yr < 100) yr += 2000;
        return { year: yr, month: mIdx + 1 };
      }
    }
  }
  return null;
}

function findLatestTemplateSheet(sheetsMeta) {
  const monthlySheets = sheetsMeta
    .map((s) => ({
      sheetId: s.properties.sheetId,
      title: s.properties.title,
      columnCount: s.properties.gridProperties?.columnCount || 130,
      parsed: parseSheetMonthYear(s.properties.title)
    }))
    .filter((s) => s.parsed !== null)
    .sort((a, b) => (b.parsed.year * 12 + b.parsed.month) - (a.parsed.year * 12 + a.parsed.month));

  if (monthlySheets.length > 0) {
    return monthlySheets[0];
  }

  // Fallback to first tab if no monthly-named tab exists
  const first = sheetsMeta[0];
  if (!first) throw new Error('Spreadsheet has no sheets to use as a template.');
  return {
    sheetId: first.properties.sheetId,
    title: first.properties.title,
    columnCount: first.properties.gridProperties?.columnCount || 130
  };
}

async function autoCreateMonthlySheet(sheetsApi, spreadsheetId, dateStr, sheetsMeta) {
  const [yearStr, monthStr] = dateStr.split('-');
  const year = parseInt(yearStr, 10);
  const month = parseInt(monthStr, 10);

  // Guard against accidental typos in date picker (e.g. year 0002 or 2099)
  const currentYear = parseInt(getMyanmarTodayIso().slice(0, 4), 10);
  if (!year || !month || month < 1 || month > 12 || year < 2022 || year > currentYear + 3) {
    throw new Error(`Invalid date "${dateStr}" for auto-creating a monthly sheet.`);
  }

  const newSheetName = `${MONTH_SHORT_NAMES[month - 1]}${String(year).slice(-2)}`; // e.g., Jan27
  const template = findLatestTemplateSheet(sheetsMeta);

  // 1. Find the exact "Total" row in the template sheet so we preserve formulas and bottom notes
  const colDResp = await sheetsApi.spreadsheets.values.get({
    spreadsheetId,
    range: `'${template.title}'!D1:D150`,
    valueRenderOption: 'UNFORMATTED_VALUE'
  });
  const colDRows = colDResp.data.values || [];
  let totalRowNum = -1;
  for (let i = 2; i < colDRows.length; i++) {
    if (String(colDRows[i]?.[0] || '').trim().toLowerCase() === 'total') {
      totalRowNum = i + 1; // 1-based row number
      break;
    }
  }
  const lastDataRow = totalRowNum > 3 ? totalRowNum - 1 : 67;

  // 2. Duplicate the latest monthly sheet at Tab Index 0
  let newSheetId;
  let newColCount = template.columnCount;
  try {
    const dupResp = await sheetsApi.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: [
          {
            duplicateSheet: {
              sourceSheetId: template.sheetId,
              insertSheetIndex: 0,
              newSheetName
            }
          }
        ]
      }
    });
    const props = dupResp.data.replies[0].duplicateSheet.properties;
    newSheetId = props.sheetId;
    newColCount = props.gridProperties?.columnCount || newColCount;
  } catch (err) {
    // Handle race condition if another user created the sheet at the exact same second
    if (/already exists/i.test(err.message || '')) {
      return { sheetName: newSheetName, autoCreated: false };
    }
    throw err;
  }

  // 3. Configure grid size, Row 1 merged date headers, and date/time number formats
  const daysInMonth = new Date(Date.UTC(year, month, 0)).getUTCDate(); // 28, 29, 30, or 31
  const requiredCols = 4 + 31 * 4; // 128 cols (up to DX)
  const formatRequests = [];

  if (newColCount < requiredCols) {
    formatRequests.push({
      appendDimension: {
        sheetId: newSheetId,
        dimension: 'COLUMNS',
        length: requiredCols - newColCount
      }
    });
  }

  // Reset Row 1 merges across E1:DW1
  formatRequests.push({
    unmergeCells: {
      range: {
        sheetId: newSheetId,
        startRowIndex: 0,
        endRowIndex: 1,
        startColumnIndex: 4,
        endColumnIndex: 127
      }
    }
  });

  // Merge 3 columns for each day of the new month (E1:G1, I1:K1, ...)
  for (let day = 1; day <= daysInMonth; day++) {
    const startCol = 4 + (day - 1) * 4;
    formatRequests.push({
      mergeCells: {
        range: {
          sheetId: newSheetId,
          startRowIndex: 0,
          endRowIndex: 1,
          startColumnIndex: startCol,
          endColumnIndex: startCol + 3
        },
        mergeType: 'MERGE_ALL'
      }
    });
  }

  // Ensure Row 1 date format (e.g., 1-Jan) & Row 2 time format (10:30 AM)
  formatRequests.push(
    {
      repeatCell: {
        range: {
          sheetId: newSheetId,
          startRowIndex: 0,
          endRowIndex: 1,
          startColumnIndex: 4,
          endColumnIndex: 127
        },
        cell: {
          userEnteredFormat: {
            numberFormat: { type: 'DATE', pattern: 'd-mmm' }
          }
        },
        fields: 'userEnteredFormat.numberFormat'
      }
    },
    {
      repeatCell: {
        range: {
          sheetId: newSheetId,
          startRowIndex: 1,
          endRowIndex: 2,
          startColumnIndex: 4,
          endColumnIndex: 127
        },
        cell: {
          userEnteredFormat: {
            numberFormat: { type: 'TIME', pattern: 'h:mm am/pm' }
          }
        },
        fields: 'userEnteredFormat.numberFormat'
      }
    }
  );

  await sheetsApi.spreadsheets.batchUpdate({
    spreadsheetId,
    requestBody: { requests: formatRequests }
  });

  // 4. Clear old cash balances, old dates, old times, and old Total row cells
  const clearRanges = [
    `'${newSheetName}'!E1:DW2`,
    `'${newSheetName}'!E3:DW${lastDataRow}`
  ];
  if (totalRowNum > 0) {
    clearRanges.push(`'${newSheetName}'!E${totalRowNum}:DW${totalRowNum}`);
  }
  await sheetsApi.spreadsheets.values.batchClear({
    spreadsheetId,
    requestBody: { ranges: clearRanges }
  });

  // 5. Populate new month's Row 1 dates, Row 2 times, and Total row SUM formulas
  const totalWidth = daysInMonth * 4 - 1;
  const row1Values = new Array(totalWidth).fill('');
  const row2Values = new Array(totalWidth).fill('');
  const totalRowValues = new Array(totalWidth).fill('');

  for (let day = 1; day <= daysInMonth; day++) {
    const offset = (day - 1) * 4;
    const iso = `${yearStr}-${monthStr}-${String(day).padStart(2, '0')}`;
    row1Values[offset] = isoDateToSerial(iso);

    row2Values[offset] = SLOT_TIME_VALUES[0];
    row2Values[offset + 1] = SLOT_TIME_VALUES[1];
    row2Values[offset + 2] = SLOT_TIME_VALUES[2];

    if (totalRowNum > 0) {
      const c0 = colToLetter(4 + offset);
      const c1 = colToLetter(4 + offset + 1);
      const c2 = colToLetter(4 + offset + 2);
      totalRowValues[offset] = `=SUM(${c0}3:${c0}${lastDataRow})`;
      totalRowValues[offset + 1] = `=SUM(${c1}3:${c1}${lastDataRow})`;
      totalRowValues[offset + 2] = `=SUM(${c2}3:${c2}${lastDataRow})`;
    }
  }

  const endColLetter = colToLetter(4 + totalWidth - 1);
  const updateData = [
    { range: `'${newSheetName}'!E1:${endColLetter}1`, values: [row1Values] },
    { range: `'${newSheetName}'!E2:${endColLetter}2`, values: [row2Values] }
  ];
  if (totalRowNum > 0) {
    updateData.push({
      range: `'${newSheetName}'!E${totalRowNum}:${endColLetter}${totalRowNum}`,
      values: [totalRowValues]
    });
  }

  await sheetsApi.spreadsheets.values.batchUpdate({
    spreadsheetId,
    requestBody: {
      valueInputOption: 'USER_ENTERED',
      data: updateData
    }
  });

  return { sheetName: newSheetName, autoCreated: true, templateUsed: template.title };
}

async function resolveOrCreateSheet(sheetsApi, spreadsheetId, dateStr, requestedSheet) {
  const meta = await sheetsApi.spreadsheets.get({
    spreadsheetId,
    fields: 'sheets.properties(sheetId,title,gridProperties)'
  });

  const sheetsMeta = meta.data.sheets || [];
  const titles = sheetsMeta.map((s) => s.properties.title);

  if (requestedSheet && titles.includes(requestedSheet)) {
    return { sheetName: requestedSheet, allSheets: titles, autoCreated: false };
  }

  const [yearStr, monthStr] = dateStr.split('-');
  const targetYear = parseInt(yearStr, 10);
  const targetMonth = parseInt(monthStr, 10);

  const matched = sheetsMeta.find((s) => {
    const parsed = parseSheetMonthYear(s.properties.title);
    return parsed && parsed.year === targetYear && parsed.month === targetMonth;
  });

  if (matched) {
    return { sheetName: matched.properties.title, allSheets: titles, autoCreated: false };
  }

  // Not found -> Auto-create the monthly sheet!
  const created = await autoCreateMonthlySheet(sheetsApi, spreadsheetId, dateStr, sheetsMeta);
  const updatedTitles = titles.includes(created.sheetName) ? titles : [created.sheetName, ...titles];

  return {
    sheetName: created.sheetName,
    allSheets: updatedTitles,
    autoCreated: created.autoCreated,
    templateUsed: created.templateUsed
  };
}

async function loadDailyData(dateStr, requestedSheet) {
  const spreadsheetId = process.env.GOOGLE_SHEET_ID;
  if (!spreadsheetId) throw new Error('Missing GOOGLE_SHEET_ID env variable.');

  const targetDate = dateStr || getMyanmarTodayIso();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(targetDate)) {
    throw new Error('Invalid date format. Expected YYYY-MM-DD.');
  }

  const sheetsApi = getSheetsApi();
  const { sheetName, allSheets, autoCreated, templateUsed } = await resolveOrCreateSheet(
    sheetsApi,
    spreadsheetId,
    targetDate,
    requestedSheet
  );

  // Read A1:EA100 in one API call
  const range = `'${sheetName}'!A1:EA100`;
  const resp = await sheetsApi.spreadsheets.values.get({
    spreadsheetId,
    range,
    valueRenderOption: 'UNFORMATTED_VALUE'
  });

  const rows = resp.data.values || [];
  if (rows.length < 3) {
    throw new Error(`Sheet "${sheetName}" appears empty or invalid.`);
  }

  // 1. Detect date columns in Row 1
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
    if (!colD) continue;

    const isClosed = colA.toLowerCase() === 'close';
    const isBilling = /^billing/i.test(colD);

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
      rowNumber: r + 1,
      showroom: colD,
      city: city.trim(),
      rawCity: colC,
      subGroup,
      bankCar: colB.toLowerCase() === 'yes',
      note: colA,
      isClosed,
      isBilling,
      slots: [slot0, slot1, slot2]
    });
  }

  return {
    sheetName,
    autoCreated,
    templateUsed: templateUsed || null,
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
    autoCreated: data.autoCreated,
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
  if (!configuredKey) return true;
  return req.headers['x-api-key'] === configuredKey;
}

module.exports = {
  loadDailyData,
  updateCashCell,
  setCors,
  checkApiKey
};
