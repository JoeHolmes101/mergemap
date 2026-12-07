/* Merge & Map - core logic (no DOM). Works in browser and node. */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.MergeCore = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var CANON = ['Date', 'Description', 'Amount', 'Debit', 'Credit', 'Category', 'Account', 'Reference', 'Balance', 'Currency'];

  var SYNONYMS = {
    Date: ['date', 'transaction date', 'trans date', 'posted date', 'posting date', 'value date', 'booking date', 'posted', 'date posted', 'trans', 'when', 'datum', 'fecha', 'data', 'created', 'created utc', 'created at', 'created on', 'creation date', 'timestamp', 'time stamp', 'datetime', 'date time', 'date and time', 'processed', 'processed utc', 'processed at', 'settled', 'settled at', 'transaction timestamp', 'payment date', 'paid at', 'التاريخ', 'تاريخ'],
    Description: ['description', 'details', 'detail', 'narrative', 'memo', 'payee', 'particulars', 'transaction', 'merchant', 'text', 'label', 'name', 'وصف', 'البيان', 'تفاصيل'],
    Amount: ['amount', 'value', 'sum', 'total', 'amt', 'betrag', 'montant', 'importe', 'المبلغ', 'مبلغ'],
    Debit: ['debit', 'debits', 'withdrawal', 'withdrawals', 'money out', 'paid out', 'debit amount', 'out', 'مدين', 'سحب'],
    Credit: ['credit', 'credits', 'deposit', 'deposits', 'money in', 'paid in', 'credit amount', 'in', 'دائن', 'إيداع'],
    Category: ['category', 'type', 'transaction type', 'classification', 'class', 'الفئة', 'النوع'],
    Account: ['account', 'account name', 'account number', 'account no', 'bank', 'card', 'source', 'الحساب', 'البنك'],
    Reference: ['reference', 'ref', 'reference number', 'transaction id', 'id', 'cheque', 'check', 'المرجع'],
    Balance: ['balance', 'running balance', 'closing balance', 'الرصيد'],
    Currency: ['currency', 'ccy', 'العملة']
  };

  function norm(s) {
    return String(s == null ? '' : s)
      .toLowerCase()
      .replace(/[\u064B-\u0652]/g, '')
      .replace(/[^a-z0-9\u0600-\u06FF]+/g, ' ')
      .trim();
  }

  // Best canonical field for a header, or null when nothing is close.
  function suggestField(header) {
    var h = norm(header);
    if (!h) return null;
    var best = null, bestScore = 0;
    CANON.forEach(function (field) {
      var list = SYNONYMS[field] || [];
      list.forEach(function (syn) {
        var s = norm(syn);
        var score = 0;
        if (h === s) score = 3;
        else if (h.indexOf(s) !== -1 && s.length >= 3) score = 2;
        else if (s.indexOf(h) !== -1 && h.length >= 3) score = 1;
        if (score > bestScore) { bestScore = score; best = field; }
      });
    });
    return bestScore >= 2 ? best : null;
  }

  // Parse a number from messy text: currency symbols, thousands separators,
  // parentheses for negatives, trailing minus, European decimal commas.
  function parseNumber(value) {
    if (value == null || value === '') return null;
    if (typeof value === 'number' && isFinite(value)) return value;
    var s = String(value).trim();
    if (!s) return null;
    var negative = false;
    if (/^\(.*\)$/.test(s)) { negative = true; s = s.slice(1, -1); }
    if (/-$/.test(s)) { negative = true; s = s.replace(/-$/, ''); }
    s = s.replace(/[^\d.,\-+]/g, '');
    if (!s) return null;
    var lastComma = s.lastIndexOf(','), lastDot = s.lastIndexOf('.');
    if (lastComma > -1 && lastDot > -1) {
      if (lastComma > lastDot) { s = s.replace(/\./g, '').replace(',', '.'); }
      else { s = s.replace(/,/g, ''); }
    } else if (lastComma > -1) {
      var parts = s.split(',');
      if (parts.length === 2 && parts[1].length !== 3) s = s.replace(',', '.');
      else s = s.replace(/,/g, '');
    }
    var n = Number(s);
    if (!isFinite(n)) return null;
    return negative ? -Math.abs(n) : n;
  }

  var MONTHS = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12 };

  function pad(n) { return (n < 10 ? '0' : '') + n; }

  function iso(y, m, d) {
    if (!y || !m || !d) return null;
    if (y < 100) y += y < 70 ? 2000 : 1900;
    if (m < 1 || m > 12 || d < 1 || d > 31) return null;
    var dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return null;
    return y + '-' + pad(m) + '-' + pad(d);
  }

  // order: 'auto' | 'dmy' | 'mdy' | 'ymd'
  function normalizeDate(value, order) {
    if (value == null || value === '') return null;
    var s = String(value).trim();
    if (!s) return null;

    // Excel serial date
    if (/^\d{5}$/.test(s) && Number(s) > 20000 && Number(s) < 60000) {
      var serial = Number(s);
      var ms = Math.round((serial - 25569) * 86400 * 1000);
      var d0 = new Date(ms);
      return d0.getUTCFullYear() + '-' + pad(d0.getUTCMonth() + 1) + '-' + pad(d0.getUTCDate());
    }

    var t = s.replace(/[T ]\d{1,2}:\d{2}(:\d{2})?(\.\d+)?\s*(Z|[+-]\d{2}:?\d{2})?$/, '').replace(/Z$/, '').trim();

    // 12 Jan 2026 / Jan 12, 2026 / 12-Jan-26
    var m1 = t.match(/^(\d{1,2})[\s\-\/\.]([A-Za-z]{3,9})[\s\-\/\.](\d{2,4})$/);
    if (m1) {
      var mm1 = MONTHS[m1[2].toLowerCase().slice(0, 4)] || MONTHS[m1[2].toLowerCase().slice(0, 3)];
      if (mm1) return iso(+m1[3], mm1, +m1[1]);
    }
    var m2 = t.match(/^([A-Za-z]{3,9})[\s\-\/\.](\d{1,2}),?[\s\-\/\.](\d{2,4})$/);
    if (m2) {
      var mm2 = MONTHS[m2[1].toLowerCase().slice(0, 4)] || MONTHS[m2[1].toLowerCase().slice(0, 3)];
      if (mm2) return iso(+m2[3], mm2, +m2[2]);
    }

    var p = t.match(/^(\d{1,4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,4})$/);
    if (!p) return null;
    var a = +p[1], b = +p[2], c = +p[3];
    var ord = order || 'auto';
    if (ord === 'auto') {
      if (p[1].length === 4) ord = 'ymd';
      else if (a > 12) ord = 'dmy';
      else if (b > 12) ord = 'mdy';
      else ord = 'dmy';
    }
    if (ord === 'ymd') return iso(a, b, c);
    if (ord === 'mdy') return iso(c, a, b);
    return iso(c, b, a);
  }

  // Look at sample values and decide whether dates are day-first or month-first.
  function detectDateOrder(values) {
    var dmy = 0, mdy = 0, seen = 0;
    for (var i = 0; i < values.length && seen < 60; i++) {
      var v = String(values[i] == null ? '' : values[i]).trim();
      if (!v) continue;
      var p = v.replace(/[T ]\d{1,2}:\d{2}.*$/, '').match(/^(\d{1,4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,4})$/);
      if (!p) continue;
      seen++;
      if (p[1].length === 4) return 'ymd';
      var a = +p[1], b = +p[2];
      if (a > 12 && b <= 12) dmy++;
      else if (b > 12 && a <= 12) mdy++;
    }
    if (mdy > dmy) return 'mdy';
    return 'dmy';
  }

  function isBlankRow(row) {
    for (var i = 0; i < row.length; i++) if (String(row[i] == null ? '' : row[i]).trim() !== '') return false;
    return true;
  }

  // Build a file model: headers + rows, with header detection.
  function buildFile(id, name, sheet, table, forceHeader) {
    var rows = (table || []).filter(function (r) { return !isBlankRow(r); });
    if (!rows.length) return { id: id, name: name, sheet: sheet, headers: [], rows: [], error: 'Empty sheet' };
    var first = rows[0];
    var filled = first.filter(function (c) { return String(c == null ? '' : c).trim() !== ''; });
    var anyValue = filled.some(function (c) {
      var v = String(c == null ? '' : c).trim();
      return !isNaN(Number(v)) || !!normalizeDate(v, 'auto');
    });
    var looksLikeHeader = typeof forceHeader === 'boolean' ? forceHeader : (filled.length > 0 && !anyValue);
    var headers, body;
    if (looksLikeHeader) {
      headers = first.map(function (c, i) {
        var v = String(c == null ? '' : c).trim();
        return v || 'Column ' + (i + 1);
      });
      body = rows.slice(1);
    } else {
      headers = first.map(function (_, i) { return 'Column ' + (i + 1); });
      body = rows;
    }
    var width = headers.length;
    body = body.map(function (r) {
      var out = r.slice(0, width);
      while (out.length < width) out.push('');
      return out;
    });
    return { id: id, name: name, sheet: sheet || '', headers: headers, rows: body, raw: rows, hasHeader: looksLikeHeader, error: null };
  }

  // Default mapping for one file: canonical field when the header matches,
  // otherwise the header itself so nothing is silently dropped.
  function defaultMapping(headers) {
    return headers.map(function (h) {
      return suggestField(h) || h;
    });
  }

  function dateColumnIndex(mapping) { return mapping.indexOf('Date'); }

  // A row that summarises the rows above it. Found by its label and by the numbers
  // sitting next to it, because carrying a subtotal through as data double counts
  // in any sum the user runs on the merged table afterwards.
  var TOTAL_LABEL = /^(grand\s+)?(sub\s*-?\s*)?totals?(\s*[:.\-])?(\s+(for|of|as at|at)\b.*)?$/i;

  function isTotalsRow(row, mapping) {
    var label = '';
    var numeric = 0;
    for (var i = 0; i < row.length; i++) {
      var raw = row[i];
      if (raw == null) continue;
      var s = typeof raw === 'string' ? raw.trim() : String(raw);
      if (s === '') continue;
      var num = parseNumber(s);
      if (num !== null) { numeric++; continue; }
      if (label === '') label = s;
    }
    if (label === '' || numeric === 0) return false;
    if (label.length > 30) return false;
    return TOTAL_LABEL.test(label.replace(/\s+/g, ' '));
  }

  // Merge files into { fields, rows, stats }.
  // options: { trim, dates, dedupe, sourceCol, dropEmpty, dateOrder: {fileId: order} }
  function merge(files, options) {
    var opts = options || {};
    var fields = [];
    function addField(f) { if (f && f !== '__ignore' && fields.indexOf(f) === -1) fields.push(f); }

    files.forEach(function (f) {
      if (f.exclude) return;
      (f.mapping || []).forEach(function (target) { addField(target); });
    });

    var hasDebitCredit = files.some(function (f) {
      return !f.exclude && f.mapping && f.mapping.indexOf('Debit') !== -1 && f.mapping.indexOf('Credit') !== -1;
    });
    if (hasDebitCredit && fields.indexOf('Amount') === -1) fields.push('Amount');
    if (opts.sourceCol) addField('Source file');

    var rows = [];
    var inRows = 0, dropped = 0, totalsDropped = 0;
    var seen = Object.create(null);

    files.forEach(function (f) {
      if (f.exclude) return;
      var mapping = f.mapping || [];
      var order = (opts.dateOrder && opts.dateOrder[f.id]) || 'auto';
      f.rows.forEach(function (row) {
        inRows++;
        if (opts.dropTotals !== false && f.rows.length > 1 && isTotalsRow(row, mapping)) { totalsDropped++; return; }
        var out = {};
        var any = false;
        mapping.forEach(function (target, i) {
          if (!target || target === '__ignore') return;
          var raw = row[i];
          var value = raw;
          if (typeof value === 'string' && opts.trim !== false) value = value.trim();
          if (target === 'Date' && opts.dates !== false && value !== '' && value != null) {
            var d = normalizeDate(value, order);
            if (d) value = d;
          }
          if ((target === 'Amount' || target === 'Debit' || target === 'Credit' || target === 'Balance') && value !== '' && value != null) {
            var n = parseNumber(value);
            if (n !== null) value = n;
          }
          if (value !== '' && value != null) any = true;
          out[target] = value === '' || value == null ? '' : value;
        });
        if (!any && opts.dropEmpty !== false) { dropped++; return; }
        if (out.Amount === '' || out.Amount == null) {
          var debit = parseNumber(out.Debit);
          var credit = parseNumber(out.Credit);
          if (debit !== null || credit !== null) {
            out.Amount = (credit || 0) - (debit || 0);
            any = true;
          }
        }
        if (opts.sourceCol) out['Source file'] = f.name;
        if (opts.dedupe !== false) {
          var key = fields.map(function (fld) { return String(out[fld] == null ? '' : out[fld]); }).join('\u0001');
          if (seen[key]) { dropped++; return; }
          seen[key] = true;
        }
        rows.push(out);
      });
    });

    if (!opts.sourceCol) fields = fields.filter(function (f) { return f !== 'Source file'; });

    return {
      fields: fields,
      rows: rows,
      stats: { inRows: inRows, outRows: rows.length, removed: dropped, totals: totalsDropped, files: files.filter(function (f) { return !f.exclude; }).length }
    };
  }

  function toMatrix(result) {
    var header = result.fields.slice();
    var body = result.rows.map(function (r) {
      return header.map(function (f) { var v = r[f]; return v == null ? '' : v; });
    });
    return [header].concat(body);
  }

  function toCSV(result) {
    var m = toMatrix(result);
    return m.map(function (row) {
      return row.map(function (cell) {
        var s = String(cell == null ? '' : cell);
        return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
      }).join(',');
    }).join('\r\n');
  }

  return {
    CANON: CANON,
    norm: norm,
    suggestField: suggestField,
    parseNumber: parseNumber,
    normalizeDate: normalizeDate,
    detectDateOrder: detectDateOrder,
    buildFile: buildFile,
    defaultMapping: defaultMapping,
    merge: merge,
    toMatrix: toMatrix,
    toCSV: toCSV
  };
});
