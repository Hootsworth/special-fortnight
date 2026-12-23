(function (global) {
  'use strict';

  var API_BASE = 'https://api.frankfurter.dev/v2/rates';
  var cache = Object.create(null);

  function pad2(n) {
    return n < 10 ? '0' + n : String(n);
  }

  function dateToIsoUtc(d) {
    return d.getUTCFullYear() + '-' + pad2(d.getUTCMonth() + 1) + '-' + pad2(d.getUTCDate());
  }

  function todayIso() {
    var now = new Date();
    return now.getFullYear() + '-' + pad2(now.getMonth() + 1) + '-' + pad2(now.getDate());
  }

  function isoToExcelSerial(iso) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
    if (!m) return null;
    var utcMs = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    return Math.round(utcMs / 86400000) + 25569;
  }

  function normalizeDate(input) {
    if (input === null || input === undefined || input === '') return '';
    if (typeof input === 'number') {
      if (!isFinite(input) || input < 1) return '';
      var serialDay = Math.floor(input);
      if (serialDay === 60) return ''; // Invalid Excel lotus-bug date (1900-02-29)
      var utcMs = Math.round((serialDay - 25569) * 86400000);
      return dateToIsoUtc(new Date(utcMs));
    }
    if (input instanceof Date && !isNaN(input.getTime())) {
      return dateToIsoUtc(input);
    }
    var s = String(input).trim();
    var m = /^(\d{4})-(\d{2})-(\d{2})(?:[T\s].*)?$/.exec(s);
    if (!m) return '';
    var y = Number(m[1]);
    var mo = Number(m[2]);
    var da = Number(m[3]);
    var check = new Date(Date.UTC(y, mo - 1, da));
    if (check.getUTCFullYear() !== y || check.getUTCMonth() !== mo - 1 || check.getUTCDate() !== da) {
      return '';
    }
    return m[1] + '-' + m[2] + '-' + m[3];
  }

  function normalizeRule(input) {
    var s = String(input === null || input === undefined ? '' : input).trim().toLowerCase();
    if (!s || s === 'same' || s === 'date' || s === 'date received') return 'same';
    if (s === 'prev' || s === 'previous' || s === 'prev_month' || s === 'last day of the previous month') {
      return 'prev';
    }
    throw makeError('invalidValue', 'Rule must be "same" or "prev".');
  }

  function normalizeSource(input) {
    var s = String(input === null || input === undefined ? '' : input).trim().toLowerCase();
    if (!s || s === 'fbil') return 'fbil';
    if (s === 'blended' || s === 'all' || s === 'central') return '';
    throw makeError('invalidValue', 'Source must be "fbil" or "blended".');
  }

  function targetDate(isoDate, rule) {
    if (rule === 'same') return isoDate;
    var parts = isoDate.split('-').map(Number);
    return dateToIsoUtc(new Date(Date.UTC(parts[0], parts[1] - 1, 0)));
  }

  function makeError(kind, message) {
    if (typeof CustomFunctions !== 'undefined' && CustomFunctions.Error && CustomFunctions.ErrorCode) {
      var code = CustomFunctions.ErrorCode[kind] || CustomFunctions.ErrorCode.invalidValue;
      return new CustomFunctions.Error(code, message);
    }
    return new Error(message);
  }

  function fetchRate(day, src) {
    var key = day + '|' + (src || 'blended');
    if (!cache[key]) {
      var parts = day.split('-').map(Number);
      var from = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] - 14));
      var url = API_BASE + '?base=USD&quotes=INR&from=' + dateToIsoUtc(from) + '&to=' + day +
        (src ? '&providers=' + encodeURIComponent(src) : '');

      cache[key] = fetch(url)
        .then(function (r) {
          if (!r.ok) throw makeError('notAvailable', 'Rate service error ' + r.status);
          return r.json();
        })
        .then(function (list) {
          var hit = (Array.isArray(list) ? list : [])
            .filter(function (x) { return x && x.quote === 'INR' && x.date <= day && typeof x.rate === 'number'; })
            .sort(function (a, b) { return a.date.localeCompare(b.date); })
            .pop();
          if (!hit) {
            throw makeError('notAvailable', 'No rate for ' + day + '. Try "blended".');
          }
          return { date: hit.date, rate: hit.rate };
        });

      cache[key].catch(function () {
        delete cache[key];
      });
    }
    return cache[key];
  }

  function fetchForEntry(dateInput, ruleInput, srcInput) {
    var isoDate = normalizeDate(dateInput);
    if (!isoDate) {
      throw makeError('invalidValue', 'Invalid date. Use a date cell or YYYY-MM-DD.');
    }
    if (isoDate > todayIso()) {
      throw makeError('notAvailable', 'Future date (' + isoDate + ') has no published rate yet.');
    }
    var rule = normalizeRule(ruleInput);
    var src = normalizeSource(srcInput);
    var day = targetDate(isoDate, rule);
    return fetchRate(day, src);
  }

  /* ---- Excel Custom Functions ---- */

  function cfRate(date, rule, source) {
    if (date === null || date === undefined || date === '') return '';
    return fetchForEntry(date, rule, source).then(function (hit) {
      return hit.rate;
    });
  }

  function cfRateDate(date, rule, source) {
    if (date === null || date === undefined || date === '') return '';
    return fetchForEntry(date, rule, source).then(function (hit) {
      return hit.date;
    });
  }

  function cfConvert(usd, date, rule, source, ownRate) {
    if (usd === null || usd === undefined || usd === '') return '';
    if (date === null || date === undefined || date === '') return '';
    var amount = Number(usd);
    if (!isFinite(amount)) {
      throw makeError('invalidValue', 'USD amount must be a number.');
    }
    if (ownRate !== null && ownRate !== undefined && ownRate !== '') {
      var manual = Number(ownRate);
      if (isFinite(manual) && manual > 0) {
        return amount * manual;
      }
    }
    return fetchForEntry(date, rule, source).then(function (hit) {
      return amount * hit.rate;
    });
  }

  var registered = false;
  function registerCustomFunctions() {
    if (registered) return;
    if (typeof CustomFunctions !== 'undefined' && typeof CustomFunctions.associate === 'function') {
      CustomFunctions.associate('RATE', cfRate);
      CustomFunctions.associate('RATE_DATE', cfRateDate);
      CustomFunctions.associate('CONVERT', cfConvert);
      registered = true;
    }
  }

  registerCustomFunctions();

  global.DollarJournal = {
    todayIso: todayIso,
    normalizeDate: normalizeDate,
    normalizeRule: normalizeRule,
    normalizeSource: normalizeSource,
    isoToExcelSerial: isoToExcelSerial,
    targetDate: targetDate,
    fetchRate: fetchRate,
    fetchForEntry: fetchForEntry,
    registerCustomFunctions: registerCustomFunctions
  };
})(typeof self !== 'undefined' ? self : this);
