(function () {
  'use strict';

  var LEDGER_NAME = 'Dollar Journal';
  var HEADER_ROW = 4;
  var FIRST_DATA_ROW = 5;
  var TEMPLATE_ROWS = 200;

  function fill2D(rows, cols, value) {
    var out = [];
    for (var r = 0; r < rows; r++) {
      var row = [];
      for (var c = 0; c < cols; c++) {
        row.push(value);
      }
      out.push(row);
    }
    return out;
  }

  function $(id) {
    return document.getElementById(id);
  }

  function setStatus(msg, isErr) {
    var el = $('status');
    el.textContent = msg;
    el.className = isErr ? 'status err' : 'status';
  }

  function setBusy(busy) {
    document.querySelectorAll('button').forEach(function (b) {
      b.disabled = busy;
    });
  }

  async function runAction(label, fn) {
    setBusy(true);
    setStatus(label || 'Working…');
    try {
      await fn();
    } catch (err) {
      setStatus(err && err.message ? err.message : String(err), true);
    } finally {
      setBusy(false);
    }
  }

  async function ensureLedgerSheet(context) {
    var sheets = context.workbook.worksheets;
    var sheet = sheets.getItemOrNullObject(LEDGER_NAME);
    await context.sync();

    if (sheet.isNullObject) {
      sheet = sheets.add(LEDGER_NAME);
    }
    sheet.activate();

    var headerCheck = sheet.getRange('A4');
    headerCheck.load('values');
    await context.sync();

    if (String(headerCheck.values[0][0] || '').trim() === 'Date received') {
      return sheet;
    }

    // Summary block (Rows 1–2)
    var titleRange = sheet.getRange('A1:B1');
    titleRange.merge();
    titleRange.values = [['Dollar journal', '']];
    titleRange.format.font.name = 'Georgia';
    titleRange.format.font.size = 18;
    titleRange.format.font.bold = true;
    titleRange.format.verticalAlignment = 'Bottom';

    var subRange = sheet.getRange('A2:B2');
    subRange.merge();
    subRange.values = [['For tax filing, enter SBI TT buying rate in "Your own rate" (col H).', '']];
    subRange.format.font.name = 'Georgia';
    subRange.format.font.size = 9;
    subRange.format.font.italic = true;
    subRange.format.font.color = '#555555';
    subRange.format.wrapText = true;
    subRange.format.verticalAlignment = 'Top';

    var labels = [
      ['C1', 'Total USD'],
      ['F1', 'Avg ₹ / $'],
      ['H1', 'Missing rate'],
      ['J1', 'Total INR']
    ];
    labels.forEach(function (pair) {
      var r = sheet.getRange(pair[0]);
      r.values = [[pair[1]]];
      r.format.font.name = 'Georgia';
      r.format.font.size = 9;
      r.format.font.italic = true;
      r.format.font.color = '#555555';
      r.format.horizontalAlignment = 'Right';
      r.format.verticalAlignment = 'Bottom';
    });

    var c2 = sheet.getRange('C2');
    c2.formulas = [['=SUM(C5:C1000)']];
    c2.numberFormat = [['$#,##0.00']];

    var f2 = sheet.getRange('F2');
    f2.formulas = [['=IF(SUMIFS(C5:C1000,I5:I1000,">0")>0,SUMIFS(J5:J1000,I5:I1000,">0")/SUMIFS(C5:C1000,I5:I1000,">0"),"")']];
    f2.numberFormat = [['0.0000']];

    var h2 = sheet.getRange('H2');
    h2.formulas = [['=COUNTIFS(A5:A1000,"<>",C5:C1000,">0",I5:I1000,"")']];
    h2.numberFormat = [['0']];

    var j2 = sheet.getRange('J2');
    j2.formulas = [['=SUM(J5:J1000)']];
    j2.numberFormat = [['"₹"#,##0.00']];

    ['C2', 'F2', 'H2', 'J2'].forEach(function (a1) {
      var r = sheet.getRange(a1);
      r.format.font.name = 'Georgia';
      r.format.font.size = 13;
      r.format.font.bold = true;
      r.format.horizontalAlignment = 'Right';
      r.format.verticalAlignment = 'Top';
    });

    sheet.getRange('A2:J2').format.borders.getItem('EdgeBottom').style = 'Double';

    // Header row (Row 4)
    var headers = [[
      'Date received', 'Note', 'USD', 'Rate rule', 'Rate source',
      'Rate date', '₹ per $', 'Your own rate', 'Rate used', 'INR'
    ]];
    var hdr = sheet.getRange('A4:J4');
    hdr.values = headers;
    hdr.format.font.name = 'Georgia';
    hdr.format.font.size = 10;
    hdr.format.font.italic = true;
    hdr.format.font.color = '#555555';
    hdr.format.borders.getItem('EdgeBottom').style = 'Continuous';
    sheet.getRange('A4:B4').format.horizontalAlignment = 'Left';
    sheet.getRange('C4:J4').format.horizontalAlignment = 'Right';

    // Body formatting & derived formulas (Rows 5–204)
    var endRow = FIRST_DATA_ROW + TEMPLATE_ROWS - 1;
    var body = sheet.getRange('A' + FIRST_DATA_ROW + ':J' + endRow);
    body.format.font.name = 'Georgia';
    body.format.font.size = 10;

    sheet.getRange('A' + FIRST_DATA_ROW + ':A' + endRow).numberFormat = fill2D(TEMPLATE_ROWS, 1, 'yyyy-mm-dd');
    sheet.getRange('A' + FIRST_DATA_ROW + ':B' + endRow).format.horizontalAlignment = 'Left';
    sheet.getRange('C' + FIRST_DATA_ROW + ':C' + endRow).numberFormat = fill2D(TEMPLATE_ROWS, 1, '$#,##0.00');
    sheet.getRange('C' + FIRST_DATA_ROW + ':J' + endRow).format.horizontalAlignment = 'Right';
    sheet.getRange('F' + FIRST_DATA_ROW + ':F' + endRow).numberFormat = fill2D(TEMPLATE_ROWS, 1, 'yyyy-mm-dd');
    sheet.getRange('G' + FIRST_DATA_ROW + ':I' + endRow).numberFormat = fill2D(TEMPLATE_ROWS, 3, '0.0000');
    sheet.getRange('J' + FIRST_DATA_ROW + ':J' + endRow).numberFormat = fill2D(TEMPLATE_ROWS, 1, '"₹"#,##0.00');

    var ijFormulas = [];
    for (var i = 0; i < TEMPLATE_ROWS; i++) {
      var r = FIRST_DATA_ROW + i;
      ijFormulas.push([
        '=IF(H' + r + '>0,H' + r + ',IF(ISNUMBER(G' + r + '),G' + r + ',""))',
        '=IF(AND(ISNUMBER(C' + r + '),ISNUMBER(I' + r + ')),C' + r + '*I' + r + ',"")'
      ]);
    }
    sheet.getRange('I' + FIRST_DATA_ROW + ':J' + endRow).formulas = ijFormulas;

    if (Office.context.requirements.isSetSupported('ExcelApi', '1.8')) {
      sheet.getRange('D' + FIRST_DATA_ROW + ':D' + endRow).dataValidation.rule = {
        list: { inCellDropDown: true, source: 'same,prev' }
      };
      sheet.getRange('E' + FIRST_DATA_ROW + ':E' + endRow).dataValidation.rule = {
        list: { inCellDropDown: true, source: 'fbil,blended' }
      };
    }

    var widths = [108, 150, 100, 82, 86, 100, 86, 102, 86, 120];
    widths.forEach(function (w, idx) {
      var col = String.fromCharCode(65 + idx);
      sheet.getRange(col + ':' + col).format.columnWidth = w;
    });
    sheet.getRange('1:1').format.rowHeight = 26;
    sheet.getRange('2:2').format.rowHeight = 24;
    sheet.getRange('3:3').format.rowHeight = 10;
    sheet.getRange('4:4').format.rowHeight = 24;

    if (Office.context.requirements.isSetSupported('ExcelApi', '1.7')) {
      sheet.freezePanes.freezeRows(HEADER_ROW);
    }

    await context.sync();
    return sheet;
  }

  async function getTargetSheet(context) {
    var active = context.workbook.worksheets.getActiveWorksheet();
    var hdr = active.getRange('A4');
    hdr.load('values');
    await context.sync();
    if (String(hdr.values[0][0] || '').trim() === 'Date received') {
      return active;
    }
    var ledger = context.workbook.worksheets.getItemOrNullObject(LEDGER_NAME);
    await context.sync();
    if (!ledger.isNullObject) {
      return ledger;
    }
    throw new Error('Click "Insert ledger template" first.');
  }

  async function findNextEmptyRow(context, sheet) {
    var used = sheet.getUsedRangeOrNullObject(true);
    used.load('rowCount,rowIndex');
    await context.sync();
    if (used.isNullObject) return FIRST_DATA_ROW;

    var maxRow = Math.max(FIRST_DATA_ROW, used.rowIndex + used.rowCount);
    var colA = sheet.getRange('A' + FIRST_DATA_ROW + ':A' + maxRow);
    colA.load('values');
    await context.sync();

    for (var i = colA.values.length - 1; i >= 0; i--) {
      if (colA.values[i][0] !== '' && colA.values[i][0] !== null) {
        return FIRST_DATA_ROW + i + 1;
      }
    }
    return FIRST_DATA_ROW;
  }

  async function addEntries(entries, mode) {
    var dj = window.DollarJournal;
    var writeMode = mode === 'formula' ? 'formula' : 'static';
    var errors = [];

    // Fetch static rates upfront before entering Excel.run
    var fetched = [];
    for (var i = 0; i < entries.length; i++) {
      var e = entries[i];
      if (writeMode === 'static') {
        try {
          var hit = await dj.fetchForEntry(e.date, e.rule, e.source);
          fetched.push({ hit: hit });
        } catch (err) {
          fetched.push({ hit: null });
          errors.push(e.date + ': ' + err.message);
        }
      } else {
        fetched.push({ hit: null });
      }
    }

    var addedCount = 0;
    await Excel.run(async function (context) {
      var sheet = await ensureLedgerSheet(context);
      var nextRow = await findNextEmptyRow(context, sheet);

      var rowsAE = [];
      var rowsFG = [];
      var rowsH = [];
      var rowsIJ = [];

      for (var j = 0; j < entries.length; j++) {
        var item = entries[j];
        var r = nextRow + j;
        var serial = dj.isoToExcelSerial(item.date);
        rowsAE.push([
          serial !== null ? serial : item.date,
          item.note || '',
          item.usd,
          item.rule,
          item.source
        ]);
        rowsH.push([item.ownRate || '']);
        rowsIJ.push([
          '=IF(H' + r + '>0,H' + r + ',IF(ISNUMBER(G' + r + '),G' + r + ',""))',
          '=IF(AND(ISNUMBER(C' + r + '),ISNUMBER(I' + r + ')),C' + r + '*I' + r + ',"")'
        ]);
        if (writeMode === 'formula') {
          rowsFG.push([
            '=IF(A' + r + '="","",DOLLARJOURNAL.RATE_DATE(A' + r + ',D' + r + ',E' + r + '))',
            '=IF(A' + r + '="","",DOLLARJOURNAL.RATE(A' + r + ',D' + r + ',E' + r + '))'
          ]);
        } else if (fetched[j].hit) {
          var rateSerial = dj.isoToExcelSerial(fetched[j].hit.date);
          rowsFG.push([rateSerial !== null ? rateSerial : fetched[j].hit.date, fetched[j].hit.rate]);
        } else {
          rowsFG.push(['', '']);
        }
      }

      var endRow = nextRow + entries.length - 1;
      sheet.getRange('A' + nextRow + ':E' + endRow).values = rowsAE;
      if (writeMode === 'formula') {
        sheet.getRange('F' + nextRow + ':G' + endRow).formulas = rowsFG;
      } else {
        sheet.getRange('F' + nextRow + ':G' + endRow).values = rowsFG;
      }
      sheet.getRange('H' + nextRow + ':H' + endRow).values = rowsH;
      sheet.getRange('I' + nextRow + ':J' + endRow).formulas = rowsIJ;

      var n = entries.length;
      sheet.getRange('A' + nextRow + ':A' + endRow).numberFormat = fill2D(n, 1, 'yyyy-mm-dd');
      sheet.getRange('C' + nextRow + ':C' + endRow).numberFormat = fill2D(n, 1, '$#,##0.00');
      sheet.getRange('F' + nextRow + ':F' + endRow).numberFormat = fill2D(n, 1, 'yyyy-mm-dd');
      sheet.getRange('G' + nextRow + ':I' + endRow).numberFormat = fill2D(n, 3, '0.0000');
      sheet.getRange('J' + nextRow + ':J' + endRow).numberFormat = fill2D(n, 1, '"₹"#,##0.00');

      addedCount = entries.length;
      await context.sync();
    });

    if (errors.length) {
      setStatus('Added ' + addedCount + ' entry(ies); ' + errors.join(' '), true);
    } else {
      setStatus('Added ' + addedCount + ' entry(ies).');
    }
  }

  async function refreshRates(overwriteExisting) {
    var dj = window.DollarJournal;
    var snapshot = [];
    var errors = [];
    var updated = 0;

    await Excel.run(async function (context) {
      var sheet = await getTargetSheet(context);
      var used = sheet.getUsedRangeOrNullObject(true);
      used.load('rowCount,rowIndex');
      await context.sync();
      if (used.isNullObject) return;

      var lastRow = used.rowIndex + used.rowCount;
      if (lastRow < FIRST_DATA_ROW) return;

      var range = sheet.getRange('A' + FIRST_DATA_ROW + ':G' + lastRow);
      range.load('values');
      await context.sync();
      snapshot = range.values;
    });

    if (!snapshot.length) {
      setStatus('No rows to update.');
      return;
    }

    var fgOut = [];
    for (var i = 0; i < snapshot.length; i++) {
      var row = snapshot[i];
      var rawDate = row[0];
      var existingDate = row[5];
      var existingRate = row[6];
      var hasRate = typeof existingRate === 'number' && existingRate > 0;

      if (rawDate === '' || rawDate === null || (!overwriteExisting && hasRate && existingDate !== '')) {
        fgOut.push([existingDate, existingRate]);
        continue;
      }

      try {
        var hit = await dj.fetchForEntry(rawDate, row[3], row[4]);
        var serial = dj.isoToExcelSerial(hit.date);
        fgOut.push([serial !== null ? serial : hit.date, hit.rate]);
        updated++;
      } catch (err) {
        fgOut.push([existingDate, existingRate]);
        errors.push('Row ' + (FIRST_DATA_ROW + i) + ': ' + err.message);
      }
    }

    await Excel.run(async function (context) {
      var sheet = await getTargetSheet(context);
      var endRow = FIRST_DATA_ROW + fgOut.length - 1;
      var target = sheet.getRange('F' + FIRST_DATA_ROW + ':G' + endRow);
      target.values = fgOut;
      var count = fgOut.length;
      sheet.getRange('F' + FIRST_DATA_ROW + ':F' + endRow).numberFormat = fill2D(count, 1, 'yyyy-mm-dd');
      sheet.getRange('G' + FIRST_DATA_ROW + ':G' + endRow).numberFormat = fill2D(count, 1, '0.0000');
      await context.sync();
    });

    setStatus(
      (overwriteExisting ? 'Refreshed ' : 'Updated ') + updated + ' row(s).' +
      (errors.length ? ' ' + errors.join(' ') : ''),
      errors.length > 0
    );
  }

  async function convertToFormulas() {
    var count = 0;
    await Excel.run(async function (context) {
      var sheet = await getTargetSheet(context);
      var used = sheet.getUsedRangeOrNullObject(true);
      used.load('rowCount,rowIndex');
      await context.sync();
      if (used.isNullObject) return;

      var lastRow = used.rowIndex + used.rowCount;
      if (lastRow < FIRST_DATA_ROW) return;

      var colA = sheet.getRange('A' + FIRST_DATA_ROW + ':A' + lastRow);
      colA.load('values');
      await context.sync();

      var formulas = [];
      for (var i = 0; i < colA.values.length; i++) {
        var r = FIRST_DATA_ROW + i;
        if (colA.values[i][0] !== '' && colA.values[i][0] !== null) {
          formulas.push([
            '=IF(A' + r + '="","",DOLLARJOURNAL.RATE_DATE(A' + r + ',D' + r + ',E' + r + '))',
            '=IF(A' + r + '="","",DOLLARJOURNAL.RATE(A' + r + ',D' + r + ',E' + r + '))'
          ]);
          count++;
        } else {
          formulas.push(['', '']);
        }
      }

      sheet.getRange('F' + FIRST_DATA_ROW + ':G' + lastRow).formulas = formulas;
      await context.sync();
    });

    setStatus('Converted ' + count + ' row(s) to live formulas.');
  }

  function wireUI() {
    $('d').max = window.DollarJournal.todayIso();

    $('tpl').onclick = function () {
      runAction('Preparing ledger…', async function () {
        await Excel.run(async function (context) {
          await ensureLedgerSheet(context);
        });
        setStatus('Ready on sheet “' + LEDGER_NAME + '”.');
      });
    };

    $('add').onsubmit = function (e) {
      e.preventDefault();
      var entry = {
        date: $('d').value,
        usd: Number($('a').value),
        note: $('n').value.trim(),
        rule: $('rule').value,
        source: $('src').value,
        ownRate: $('own').value ? Number($('own').value) : ''
      };
      runAction('Adding entry…', async function () {
        await addEntries([entry], $('mode').value);
        $('a').value = '';
        $('n').value = '';
        $('own').value = '';
      });
    };

    $('addBulk').onclick = function () {
      var dj = window.DollarJournal;
      var maxDate = $('d').max;
      var lines = $('bulk').value.split('\n').filter(function (l) { return l.trim(); });
      var entries = [];
      var bad = [];

      lines.forEach(function (line) {
        var parts = line.split(/[,\t]/).map(function (s) { return s.trim(); });
        var isoDate = dj.normalizeDate(parts[0]);
        var amt = Number(parts[1]);
        var note = parts.slice(2).join(', ');
        if (isoDate && isoDate <= maxDate && amt > 0) {
          entries.push({
            date: isoDate,
            usd: amt,
            note: note,
            rule: $('rule').value,
            source: $('src').value,
            ownRate: ''
          });
        } else {
          bad.push(line);
        }
      });

      if (!entries.length) {
        setStatus('Lines need a past YYYY-MM-DD date and an amount without commas.', true);
        return;
      }

      runAction('Adding ' + entries.length + ' entries…', async function () {
        await addEntries(entries, $('mode').value);
        $('bulk').value = bad.join('\n');
        if (bad.length) {
          setStatus('Added ' + entries.length + ' entry(ies); ' + bad.length + ' invalid line(s) kept above.', true);
        }
      });
    };

    $('fillMissing').onclick = function () {
      runAction('Filling missing rates…', function () { return refreshRates(false); });
    };

    $('refreshAll').onclick = function () {
      runAction('Refreshing all rates…', function () { return refreshRates(true); });
    };

    $('toFormula').onclick = function () {
      runAction('Switching to live formulas…', convertToFormulas);
    };
  }

  Office.onReady(function (info) {
    if (window.DollarJournal) {
      window.DollarJournal.registerCustomFunctions();
    }
    if (info.host === Office.HostType.Excel) {
      wireUI();
    } else {
      setStatus('Open this pane inside Microsoft Excel.', true);
    }
  });
})();
