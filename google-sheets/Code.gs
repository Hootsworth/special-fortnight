/**
 * Dollar Journal — Google Sheets extension (USD to INR by date)
 *
 * Custom functions:
 *   =USDINR_RATE(date, [rule], [source])
 *   =USDINR_RATE_DATE(date, [rule], [source])
 *   =USDINR_CONVERT(usd, date, [rule], [source], [ownRate])
 *
 * Rules:   "same" (date received, default) | "prev" (last day of previous month)
 * Sources: "fbil" (FBIL reference rate, default) | "blended" (blended central bank rate)
 */

const DJ_API_BASE = 'https://api.frankfurter.dev/v2/rates';
const DJ_CACHE_TTL_SECONDS = 21600; // 6 hours (CacheService maximum)
const DJ_LEDGER_NAME = 'Dollar Journal';
const DJ_HEADER_ROW = 4;
const DJ_FIRST_DATA_ROW = 5;
const DJ_MEM_CACHE = {};

/* -------------------------------------------------------------------------- */
/*  Menu & Sidebar                                                            */
/* -------------------------------------------------------------------------- */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Dollar Journal')
    .addItem('Open sidebar', 'showSidebar')
    .addSeparator()
    .addItem('Insert ledger template', 'insertLedgerTemplate')
    .addItem('Fill missing rates (static)', 'menuFillMissingRates')
    .addItem('Refresh all rates (static)', 'menuRefreshAllRates')
    .addItem('Use live formulas in F:G', 'menuUseLiveFormulas')
    .addToUi();
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Dollar Journal');
  SpreadsheetApp.getUi().showSidebar(html);
}

/* -------------------------------------------------------------------------- */
/*  Custom Functions                                                          */
/* -------------------------------------------------------------------------- */

/**
 * Returns the INR per USD exchange rate on or before the target date.
 *
 * @param {Date|string|Range} date Date received (single cell or range).
 * @param {string=} rule "same" (default) or "prev" (last day of previous month).
 * @param {string=} source "fbil" (default) or "blended".
 * @return {number|Array<Array<number|string>>} INR per 1 USD rate.
 * @customfunction
 */
function USDINR_RATE(date, rule, source) {
  return djMapDates_(date, rule, source, function (hit) {
    return hit.rate;
  });
}

/**
 * Returns the published rate date (YYYY-MM-DD) used for the lookup.
 *
 * @param {Date|string|Range} date Date received (single cell or range).
 * @param {string=} rule "same" (default) or "prev" (last day of previous month).
 * @param {string=} source "fbil" (default) or "blended".
 * @return {string|Array<Array<string>>} Published rate date as YYYY-MM-DD.
 * @customfunction
 */
function USDINR_RATE_DATE(date, rule, source) {
  return djMapDates_(date, rule, source, function (hit) {
    return hit.date;
  });
}

/**
 * Converts a USD amount to INR using the rate for the date (or an override rate).
 *
 * @param {number|Range} usd Amount in USD (single cell or range).
 * @param {Date|string|Range} date Date received (single cell or range).
 * @param {string=} rule "same" (default) or "prev" (last day of previous month).
 * @param {string=} source "fbil" (default) or "blended".
 * @param {number|Range=} ownRate Optional manual rate override (e.g. SBI TT buying rate).
 * @return {number|string|Array<Array<number|string>>} Value in INR.
 * @customfunction
 */
function USDINR_CONVERT(usd, date, rule, source, ownRate) {
  if (Array.isArray(usd) || Array.isArray(date) || Array.isArray(ownRate)) {
    const usdGrid = djToGrid_(usd);
    const dateGrid = djToGrid_(date);
    const ownGrid = djToGrid_(ownRate);
    const ruleGrid = djToGrid_(rule);
    const srcGrid = djToGrid_(source);
    const rows = Math.max(usdGrid.length, dateGrid.length);
    const out = [];
    for (let r = 0; r < rows; r++) {
      const cols = Math.max(
        djRowLen_(usdGrid, r),
        djRowLen_(dateGrid, r)
      );
      const rowOut = [];
      for (let c = 0; c < cols; c++) {
        const u = djPick_(usdGrid, r, c);
        const d = djPick_(dateGrid, r, c);
        const rl = djPick_(ruleGrid, r, c);
        const sr = djPick_(srcGrid, r, c);
        const ow = djPick_(ownGrid, r, c);
        rowOut.push(djConvertOne_(u, d, rl, sr, ow));
      }
      out.push(rowOut);
    }
    return out;
  }
  return djConvertOne_(usd, date, rule, source, ownRate);
}

/* -------------------------------------------------------------------------- */
/*  Ledger Template & Accounting Actions                                      */
/* -------------------------------------------------------------------------- */

/**
 * Creates (or activates and formats if missing headers) the Dollar Journal ledger sheet.
 * @return {string} Name of the active ledger sheet.
 */
function insertLedgerTemplate() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(DJ_LEDGER_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(DJ_LEDGER_NAME);
  }
  sheet.activate();

  // Only lay down layout if sheet is blank or Row 4 is empty
  if (sheet.getLastRow() > 0 && String(sheet.getRange(DJ_HEADER_ROW, 1).getValue()).trim() === 'Date received') {
    return sheet.getName();
  }

  sheet.clear();
  sheet.setHiddenGridlines(false);

  // Summary rows (1–2)
  sheet.getRange('A1:B1').merge().setValue('Dollar journal')
    .setFontFamily('Georgia').setFontSize(18).setFontWeight('bold')
    .setVerticalAlignment('bottom');
  sheet.getRange('A2:B2').merge()
    .setValue('For tax filing, enter SBI TT buying rate in "Your own rate" (col H).')
    .setFontFamily('Georgia').setFontSize(9).setFontStyle('italic')
    .setFontColor('#555555').setVerticalAlignment('top').setWrap(true);

  const summaryLabels = [
    ['C1', 'Total USD'],
    ['F1', 'Avg ₹ / $'],
    ['H1', 'Missing rate'],
    ['J1', 'Total INR']
  ];
  summaryLabels.forEach(function (pair) {
    sheet.getRange(pair[0]).setValue(pair[1])
      .setFontFamily('Georgia').setFontSize(9).setFontStyle('italic')
      .setFontColor('#555555').setHorizontalAlignment('right').setVerticalAlignment('bottom');
  });

  sheet.getRange('C2').setFormula('=SUM(C5:C)').setNumberFormat('$#,##0.00');
  sheet.getRange('F2')
    .setFormula('=IF(SUMIFS(C5:C,I5:I,">0")>0,SUMIFS(J5:J,I5:I,">0")/SUMIFS(C5:C,I5:I,">0"),"")')
    .setNumberFormat('0.0000');
  sheet.getRange('H2').setFormula('=COUNTIFS(A5:A,"<>",C5:C,">0",I5:I,"")').setNumberFormat('0');
  sheet.getRange('J2').setFormula('=SUM(J5:J)').setNumberFormat('₹#,##0.00');

  ['C2', 'F2', 'H2', 'J2'].forEach(function (a1) {
    sheet.getRange(a1).setFontFamily('Georgia').setFontSize(13).setFontWeight('bold')
      .setHorizontalAlignment('right').setVerticalAlignment('top');
  });

  sheet.getRange('A2:J2').setBorder(
    null, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.DOUBLE
  );

  // Header row (4)
  const headers = [
    'Date received', 'Note', 'USD', 'Rate rule', 'Rate source',
    'Rate date', '₹ per $', 'Your own rate', 'Rate used', 'INR'
  ];
  sheet.getRange(DJ_HEADER_ROW, 1, 1, headers.length).setValues([headers])
    .setFontFamily('Georgia').setFontSize(10).setFontStyle('italic')
    .setFontColor('#555555').setBackground('#ffffff')
    .setBorder(null, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID);

  sheet.getRange(DJ_HEADER_ROW, 1, 1, 2).setHorizontalAlignment('left');
  sheet.getRange(DJ_HEADER_ROW, 3, 1, 8).setHorizontalAlignment('right');

  // Pre-format 200 entry rows
  const rowCount = 200;
  sheet.getRange(DJ_FIRST_DATA_ROW, 1, rowCount, 10)
    .setFontFamily('Georgia').setFontSize(10);
  sheet.getRange(DJ_FIRST_DATA_ROW, 1, rowCount, 1).setNumberFormat('yyyy-mm-dd').setHorizontalAlignment('left');
  sheet.getRange(DJ_FIRST_DATA_ROW, 2, rowCount, 1).setHorizontalAlignment('left');
  sheet.getRange(DJ_FIRST_DATA_ROW, 3, rowCount, 1).setNumberFormat('$#,##0.00').setHorizontalAlignment('right');
  sheet.getRange(DJ_FIRST_DATA_ROW, 4, rowCount, 2).setHorizontalAlignment('right');
  sheet.getRange(DJ_FIRST_DATA_ROW, 6, rowCount, 1).setNumberFormat('yyyy-mm-dd').setHorizontalAlignment('right');
  sheet.getRange(DJ_FIRST_DATA_ROW, 7, rowCount, 3).setNumberFormat('0.0000').setHorizontalAlignment('right');
  sheet.getRange(DJ_FIRST_DATA_ROW, 10, rowCount, 1).setNumberFormat('₹#,##0.00').setHorizontalAlignment('right');

  // Dropdown validations for rule & source
  const ruleVal = SpreadsheetApp.newDataValidation()
    .requireValueInList(['same', 'prev'], true).setAllowInvalid(false).build();
  const srcVal = SpreadsheetApp.newDataValidation()
    .requireValueInList(['fbil', 'blended'], true).setAllowInvalid(false).build();
  sheet.getRange(DJ_FIRST_DATA_ROW, 4, rowCount, 1).setDataValidation(ruleVal);
  sheet.getRange(DJ_FIRST_DATA_ROW, 5, rowCount, 1).setDataValidation(srcVal);

  // Derived accounting formulas for cols I (Rate used) and J (INR)
  const ijFormulas = [];
  for (let i = 0; i < rowCount; i++) {
    const r = DJ_FIRST_DATA_ROW + i;
    ijFormulas.push([
      '=IF(H' + r + '>0,H' + r + ',IF(ISNUMBER(G' + r + '),G' + r + ',""))',
      '=IF(AND(ISNUMBER(C' + r + '),ISNUMBER(I' + r + ')),C' + r + '*I' + r + ',"")'
    ]);
  }
  sheet.getRange(DJ_FIRST_DATA_ROW, 9, rowCount, 2).setFormulas(ijFormulas);

  // Column widths & frozen rows
  const widths = [118, 170, 110, 88, 92, 105, 92, 108, 92, 130];
  widths.forEach(function (w, idx) {
    sheet.setColumnWidth(idx + 1, w);
  });
  sheet.setRowHeight(1, 28);
  sheet.setRowHeight(2, 26);
  sheet.setRowHeight(3, 12);
  sheet.setRowHeight(4, 28);
  sheet.setFrozenRows(DJ_HEADER_ROW);

  return sheet.getName();
}

/**
 * Adds one or more entries to the Dollar Journal ledger sheet.
 * Each entry: { date: 'YYYY-MM-DD', usd: number, note?: string, rule?: 'same'|'prev', source?: 'fbil'|'blended', ownRate?: number|'' }
 * mode: 'static' (fetches and locks numeric values) | 'formula' (writes =USDINR_RATE formulas)
 */
function addEntries(entries, mode) {
  if (!entries || !entries.length) {
    return { added: 0, errors: [] };
  }
  const sheetName = insertLedgerTemplate();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const writeMode = mode === 'formula' ? 'formula' : 'static';

  const nextRow = djNextEmptyRow_(sheet);
  const rowsAE = [];
  const rowsFG = [];
  const rowsH = [];
  const rowsIJ = [];
  const errors = [];

  for (let i = 0; i < entries.length; i++) {
    const e = entries[i];
    const r = nextRow + i;
    const dateStr = djNormalizeDate_(e.date);
    const usd = Number(e.usd);
    if (!dateStr || !(usd > 0)) {
      errors.push('Row ' + (i + 1) + ': invalid date or USD amount.');
      continue;
    }
    const rule = djNormalizeRule_(e.rule);
    const src = djNormalizeSource_(e.source);
    const own = e.ownRate !== '' && e.ownRate !== null && e.ownRate !== undefined && Number(e.ownRate) > 0
      ? Number(e.ownRate)
      : '';

    rowsAE.push([dateStr, String(e.note || ''), usd, rule, src || 'blended']);
    rowsH.push([own]);
    rowsIJ.push([
      '=IF(H' + r + '>0,H' + r + ',IF(ISNUMBER(G' + r + '),G' + r + ',""))',
      '=IF(AND(ISNUMBER(C' + r + '),ISNUMBER(I' + r + ')),C' + r + '*I' + r + ',"")'
    ]);

    if (writeMode === 'formula') {
      rowsFG.push([
        '=IF(A' + r + '="","",USDINR_RATE_DATE(A' + r + ',D' + r + ',E' + r + '))',
        '=IF(A' + r + '="","",USDINR_RATE(A' + r + ',D' + r + ',E' + r + '))'
      ]);
    } else {
      try {
        const hit = djFetchForEntry_(dateStr, rule, src);
        rowsFG.push([hit.date, hit.rate]);
      } catch (err) {
        rowsFG.push(['', '']);
        errors.push(dateStr + ': ' + err.message);
      }
    }
  }

  if (rowsAE.length) {
    sheet.getRange(nextRow, 1, rowsAE.length, 5).setValues(rowsAE);
    if (writeMode === 'formula') {
      sheet.getRange(nextRow, 6, rowsFG.length, 2).setFormulas(rowsFG);
    } else {
      sheet.getRange(nextRow, 6, rowsFG.length, 2).setValues(rowsFG);
    }
    sheet.getRange(nextRow, 8, rowsH.length, 1).setValues(rowsH);
    sheet.getRange(nextRow, 9, rowsIJ.length, 2).setFormulas(rowsIJ);

    // Ensure formatting on added rows (even past row 204)
    sheet.getRange(nextRow, 1, rowsAE.length, 1).setNumberFormat('yyyy-mm-dd');
    sheet.getRange(nextRow, 3, rowsAE.length, 1).setNumberFormat('$#,##0.00');
    sheet.getRange(nextRow, 6, rowsAE.length, 1).setNumberFormat('yyyy-mm-dd');
    sheet.getRange(nextRow, 7, rowsAE.length, 3).setNumberFormat('0.0000');
    sheet.getRange(nextRow, 10, rowsAE.length, 1).setNumberFormat('₹#,##0.00');
  }

  return { added: rowsAE.length, errors: errors, sheet: sheetName };
}

function menuFillMissingRates() {
  const res = refreshLedgerRates(false);
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Updated ' + res.updated + ' row(s)' + (res.errors.length ? ' (' + res.errors.length + ' error(s))' : '') + '.',
    'Dollar Journal',
    5
  );
}

function menuRefreshAllRates() {
  const res = refreshLedgerRates(true);
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Refreshed ' + res.updated + ' row(s)' + (res.errors.length ? ' (' + res.errors.length + ' error(s))' : '') + '.',
    'Dollar Journal',
    5
  );
}

function menuUseLiveFormulas() {
  const count = convertLedgerToFormulas();
  SpreadsheetApp.getActiveSpreadsheet().toast(
    'Converted ' + count + ' row(s) to live formulas.',
    'Dollar Journal',
    5
  );
}

/**
 * Fetches and locks static Rate date (col F) and ₹ per $ (col G) values on the ledger sheet.
 * @param {boolean} overwriteExisting True to refresh all rows; false to only fill blank/error cells.
 */
function refreshLedgerRates(overwriteExisting) {
  const sheet = djGetTargetSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < DJ_FIRST_DATA_ROW) {
    return { updated: 0, errors: [] };
  }
  const numRows = lastRow - DJ_FIRST_DATA_ROW + 1;
  const values = sheet.getRange(DJ_FIRST_DATA_ROW, 1, numRows, 7).getValues();
  const fgRange = sheet.getRange(DJ_FIRST_DATA_ROW, 6, numRows, 2);
  const fgOut = values.map(function (row) { return [row[5], row[6]]; });
  let updated = 0;
  const errors = [];

  for (let i = 0; i < numRows; i++) {
    const rawDate = values[i][0];
    if (rawDate === '' || rawDate === null) continue;

    const existingRate = values[i][6];
    const hasValidRate = typeof existingRate === 'number' && existingRate > 0;
    if (!overwriteExisting && hasValidRate && values[i][5] !== '') continue;

    try {
      const dateStr = djNormalizeDate_(rawDate);
      const rule = djNormalizeRule_(values[i][3]);
      const src = djNormalizeSource_(values[i][4]);
      const hit = djFetchForEntry_(dateStr, rule, src);
      fgOut[i] = [hit.date, hit.rate];
      updated++;
    } catch (err) {
      errors.push('Row ' + (DJ_FIRST_DATA_ROW + i) + ': ' + err.message);
    }
  }

  fgRange.setValues(fgOut);
  fgRange.offset(0, 0, numRows, 1).setNumberFormat('yyyy-mm-dd');
  fgRange.offset(0, 1, numRows, 1).setNumberFormat('0.0000');
  return { updated: updated, errors: errors };
}

/**
 * Replaces cols F:G on populated rows with live USDINR_RATE_DATE / USDINR_RATE formulas.
 */
function convertLedgerToFormulas() {
  const sheet = djGetTargetSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < DJ_FIRST_DATA_ROW) return 0;

  const numRows = lastRow - DJ_FIRST_DATA_ROW + 1;
  const dates = sheet.getRange(DJ_FIRST_DATA_ROW, 1, numRows, 1).getValues();
  const formulas = [];
  let count = 0;

  for (let i = 0; i < numRows; i++) {
    const r = DJ_FIRST_DATA_ROW + i;
    if (dates[i][0] !== '' && dates[i][0] !== null) {
      formulas.push([
        '=IF(A' + r + '="","",USDINR_RATE_DATE(A' + r + ',D' + r + ',E' + r + '))',
        '=IF(A' + r + '="","",USDINR_RATE(A' + r + ',D' + r + ',E' + r + '))'
      ]);
      count++;
    } else {
      formulas.push(['', '']);
    }
  }

  sheet.getRange(DJ_FIRST_DATA_ROW, 6, numRows, 2).setFormulas(formulas);
  return count;
}

/* -------------------------------------------------------------------------- */
/*  Internal Helpers                                                          */
/* -------------------------------------------------------------------------- */

function djMapDates_(dateInput, ruleInput, srcInput, pick) {
  if (Array.isArray(dateInput)) {
    const ruleGrid = djToGrid_(ruleInput);
    const srcGrid = djToGrid_(srcInput);
    return dateInput.map(function (row, r) {
      return row.map(function (cell, c) {
        if (cell === '' || cell === null || cell === undefined) return '';
        const rl = djPick_(ruleGrid, r, c);
        const sr = djPick_(srcGrid, r, c);
        return pick(djFetchForEntry_(cell, rl, sr));
      });
    });
  }
  if (dateInput === '' || dateInput === null || dateInput === undefined) return '';
  return pick(djFetchForEntry_(dateInput, ruleInput, srcInput));
}

function djConvertOne_(usd, date, rule, source, ownRate) {
  if (usd === '' || usd === null || usd === undefined) return '';
  if (date === '' || date === null || date === undefined) return '';
  const amount = Number(usd);
  if (!(amount > 0) && amount !== 0) {
    throw new Error('USD amount must be a number.');
  }
  if (ownRate !== '' && ownRate !== null && ownRate !== undefined) {
    const manual = Number(ownRate);
    if (manual > 0) return amount * manual;
  }
  const hit = djFetchForEntry_(date, rule, source);
  return amount * hit.rate;
}

function djFetchForEntry_(dateInput, ruleInput, srcInput) {
  const isoDate = djNormalizeDate_(dateInput);
  if (!isoDate) throw new Error('Invalid date. Use a date cell or YYYY-MM-DD.');
  const today = djTodayIso_();
  if (isoDate > today) throw new Error('Future date (' + isoDate + ') has no published rate yet.');

  const rule = djNormalizeRule_(ruleInput);
  const src = djNormalizeSource_(srcInput);
  const targetDay = djTargetDate_(isoDate, rule);
  return djFetchRate_(targetDay, src);
}

function djTargetDate_(isoDate, rule) {
  if (rule === 'same') return isoDate;
  const parts = isoDate.split('-').map(Number);
  return djDateToIsoUtc_(new Date(Date.UTC(parts[0], parts[1] - 1, 0)));
}

function djFetchRate_(day, src) {
  const cacheKey = 'usdinr_v1_' + day + '_' + (src || 'blended');
  if (DJ_MEM_CACHE[cacheKey]) return DJ_MEM_CACHE[cacheKey];

  const scriptCache = CacheService.getScriptCache();
  try {
    const cached = scriptCache.get(cacheKey);
    if (cached) {
      const parsed = JSON.parse(cached);
      DJ_MEM_CACHE[cacheKey] = parsed;
      return parsed;
    }
  } catch (e) {
    // Cache read errors should not block rate lookup
  }

  const p = day.split('-').map(Number);
  const fromDate = new Date(Date.UTC(p[0], p[1] - 1, p[2] - 14));
  const url = DJ_API_BASE + '?base=USD&quotes=INR&from=' + djDateToIsoUtc_(fromDate) + '&to=' + day + (src ? '&providers=' + encodeURIComponent(src) : '');

  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  const code = res.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error('Rate service error ' + code + '.');
  }

  const list = JSON.parse(res.getContentText());
  const hit = list
    .filter(function (x) { return x && x.quote === 'INR' && x.date <= day && typeof x.rate === 'number'; })
    .sort(function (a, b) { return a.date.localeCompare(b.date); })
    .pop();

  if (!hit) {
    throw new Error('No rate for ' + day + '. Try "blended" source.');
  }

  const result = { date: hit.date, rate: hit.rate };
  DJ_MEM_CACHE[cacheKey] = result;
  try {
    scriptCache.put(cacheKey, JSON.stringify(result), DJ_CACHE_TTL_SECONDS);
  } catch (e) {
    // Ignore cache write errors
  }
  return result;
}

function djNormalizeDate_(input) {
  if (input instanceof Date && !isNaN(input.getTime())) {
    return Utilities.formatDate(input, djSpreadsheetTimeZone_(), 'yyyy-MM-dd');
  }
  if (typeof input === 'number' && isFinite(input) && input > 0) {
    // Excel / Sheets serial date (1899-12-30 epoch)
    const utcMs = Math.round((Math.floor(input) - 25569) * 86400000);
    return djDateToIsoUtc_(new Date(utcMs));
  }
  const s = String(input || '').trim();
  const isoMatch = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T\s].*)?$/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    const check = new Date(Date.UTC(y, m - 1, d));
    if (check.getUTCFullYear() === y && check.getUTCMonth() === m - 1 && check.getUTCDate() === d) {
      return isoMatch[1] + '-' + isoMatch[2] + '-' + isoMatch[3];
    }
  }
  return '';
}

function djNormalizeRule_(input) {
  const s = String(input === null || input === undefined ? '' : input).trim().toLowerCase();
  if (!s || s === 'same' || s === 'date' || s === 'date received') return 'same';
  if (s === 'prev' || s === 'previous' || s === 'prev_month' || s === 'last day of the previous month') return 'prev';
  throw new Error('Rule must be "same" or "prev".');
}

function djNormalizeSource_(input) {
  const s = String(input === null || input === undefined ? '' : input).trim().toLowerCase();
  if (!s || s === 'fbil') return 'fbil';
  if (s === 'blended' || s === 'all' || s === 'central') return '';
  throw new Error('Source must be "fbil" or "blended".');
}

function djSpreadsheetTimeZone_() {
  try {
    return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  } catch (e) {
    return Session.getScriptTimeZone() || 'Asia/Kolkata';
  }
}

function djTodayIso_() {
  return Utilities.formatDate(new Date(), djSpreadsheetTimeZone_(), 'yyyy-MM-dd');
}

function djDateToIsoUtc_(d) {
  return d.toISOString().slice(0, 10);
}

function djToGrid_(val) {
  return Array.isArray(val) ? val : [[val]];
}

function djRowLen_(grid, r) {
  return grid[r] ? grid[r].length : (grid[0] ? grid[0].length : 1);
}

function djPick_(grid, r, c) {
  const row = grid.length === 1 ? grid[0] : (grid[r] || grid[0]);
  if (!row) return undefined;
  return row.length === 1 ? row[0] : row[c];
}

function djGetTargetSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const active = ss.getActiveSheet();
  if (String(active.getRange(DJ_HEADER_ROW, 1).getValue()).trim() === 'Date received') {
    return active;
  }
  const ledger = ss.getSheetByName(DJ_LEDGER_NAME);
  if (ledger) return ledger;
  throw new Error('Run "Insert ledger template" first.');
}

function djNextEmptyRow_(sheet) {
  const lastRow = Math.max(sheet.getLastRow(), DJ_HEADER_ROW);
  if (lastRow < DJ_FIRST_DATA_ROW) return DJ_FIRST_DATA_ROW;
  const colA = sheet.getRange(DJ_FIRST_DATA_ROW, 1, lastRow - DJ_HEADER_ROW, 1).getValues();
  for (let i = colA.length - 1; i >= 0; i--) {
    if (colA[i][0] !== '' && colA[i][0] !== null) {
      return DJ_FIRST_DATA_ROW + i + 1;
    }
  }
  return DJ_FIRST_DATA_ROW;
}
