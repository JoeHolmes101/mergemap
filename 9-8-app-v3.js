/* Merge & Map - UI */
(function () {
  'use strict';

  var C = window.MergeCore;
  var FREE_FILES = 3;
  var FREE_ROWS = 5000;
  var UNLOCK_CODES = ['MERGE-PRO-2026'];

  var state = {
    files: [],
    fields: [],
    pro: false,
    result: null,
    seq: 0
  };

  var el = {
    drop: document.getElementById('dropzone'),
    input: document.getElementById('fileinput'),
    pick: document.getElementById('pick'),
    sample: document.getElementById('loadsample'),
    stepFiles: document.getElementById('step-files'),
    filelist: document.getElementById('filelist'),
    newfield: document.getElementById('newfield'),
    addfield: document.getElementById('addfieldbtn'),
    stepOptions: document.getElementById('step-options'),
    stepPreview: document.getElementById('step-preview'),
    stats: document.getElementById('stats'),
    preview: document.getElementById('preview'),
    previewnote: document.getElementById('previewnote'),
    stepExport: document.getElementById('step-export'),
    exporthint: document.getElementById('exporthint'),
    xlsx: document.getElementById('downloadxlsx'),
    csv: document.getElementById('downloadcsv'),
    limit: document.getElementById('limit'),
    limittext: document.getElementById('limittext'),
    licence: document.getElementById('licence'),
    unlock: document.getElementById('unlockbtn'),
    limitnote: document.getElementById('limitnote'),
    optTrim: document.getElementById('opt-trim'),
    optDates: document.getElementById('opt-dates'),
    optDedupe: document.getElementById('opt-dedupe'),
    optSource: document.getElementById('opt-source'),
    optEmpty: document.getElementById('opt-empty'),
    optTotals: document.getElementById('opt-totals')
  };

  function options() {
    return {
      trim: el.optTrim.checked,
      dates: el.optDates.checked,
      dedupe: el.optDedupe.checked,
      sourceCol: el.optSource.checked,
      dropEmpty: el.optEmpty.checked,
      dropTotals: el.optTotals ? el.optTotals.checked : true,
      dateOrder: state.files.reduce(function (acc, f) { if (f.order) acc[f.id] = f.order; return acc; }, {})
    };
  }

  function storedMappings() {
    try { return JSON.parse(localStorage.getItem('mm.mappings') || '{}'); } catch (e) { return {}; }
  }
  function saveMappings() {
    var store = storedMappings();
    state.files.forEach(function (f) {
      if (f.headers && f.headers.length) store[f.headers.join('|')] = f.mapping;
    });
    try { localStorage.setItem('mm.mappings', JSON.stringify(store)); } catch (e) {}
  }

  function rememberFields() {
    state.files.forEach(function (f) {
      (f.mapping || []).forEach(function (name) {
        if (name && name !== '__ignore' && state.fields.indexOf(name) === -1) state.fields.push(name);
      });
    });
  }

  function addFileModel(model) {
    model.id = 'f' + (++state.seq);
    var saved = storedMappings()[model.headers.join('|')];
    model.mapping = saved && saved.length === model.headers.length ? saved.slice() : C.defaultMapping(model.headers);
    if (model.mapping.indexOf('Date') !== -1) {
      var idx = model.mapping.indexOf('Date');
      var sample = model.rows.slice(0, 60).map(function (r) { return r[idx]; });
      model.order = C.detectDateOrder(sample);
    }
    model.exclude = false;
    state.files.push(model);
    rememberFields();
  }

  function render() {
    var hasFiles = state.files.length > 0;
    el.stepFiles.classList.toggle('hidden', !hasFiles);
    el.stepOptions.classList.toggle('hidden', !hasFiles);
    if (!hasFiles) {
      el.stepPreview.classList.add('hidden');
      el.stepExport.classList.add('hidden');
      el.limit.classList.add('hidden');
      return;
    }
    renderFiles();
    recompute();
  }

  function fieldOptions(selected) {
    var names = C.CANON.slice();
    state.fields.forEach(function (f) { if (names.indexOf(f) === -1) names.push(f); });
    state.files.forEach(function (f) {
      (f.headers || []).forEach(function (h) { if (names.indexOf(h) === -1) names.push(h); });
    });
    if (selected && selected !== '__ignore' && names.indexOf(selected) === -1) names.push(selected);
    return names;
  }

  function renderFiles() {
    el.filelist.innerHTML = '';
    state.files.forEach(function (file) {
      var card = document.createElement('div');
      card.className = 'file' + (file.exclude ? ' excluded' : '');

      var head = document.createElement('div');
      head.className = 'file-head';

      var toggle = document.createElement('label');
      toggle.className = 'toggle';
      var cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.checked = !file.exclude;
      cb.setAttribute('aria-label', 'Include ' + file.name);
      cb.addEventListener('change', function () {
        file.exclude = !cb.checked;
        render();
      });
      toggle.appendChild(cb);
      toggle.appendChild(document.createTextNode('Use'));

      var hdrWrap = document.createElement('label');
      hdrWrap.className = 'toggle';
      var hcb = document.createElement('input');
      hcb.type = 'checkbox';
      hcb.checked = !!file.hasHeader;
      hcb.setAttribute('aria-label', 'First row is a header, ' + file.name);
      hcb.addEventListener('change', function () {
        var rebuilt = C.buildFile(file.id, file.name, file.sheet, file.raw, hcb.checked);
        rebuilt.id = file.id;
        rebuilt.exclude = file.exclude;
        var saved = storedMappings()[rebuilt.headers.join('|')];
        rebuilt.mapping = saved && saved.length === rebuilt.headers.length ? saved.slice() : C.defaultMapping(rebuilt.headers);
        if (rebuilt.mapping.indexOf('Date') !== -1) {
          var di = rebuilt.mapping.indexOf('Date');
          rebuilt.order = C.detectDateOrder(rebuilt.rows.slice(0, 60).map(function (r) { return r[di]; }));
        }
        state.files = state.files.map(function (f) { return f.id === file.id ? rebuilt : f; });
        rememberFields();
        render();
      });
      hdrWrap.appendChild(hcb);
      hdrWrap.appendChild(document.createTextNode('First row is a header'));

      var name = document.createElement('span');
      name.className = 'fname';
      name.textContent = file.name;

      var meta = document.createElement('span');
      meta.className = 'meta';
      meta.textContent = file.rows.length.toLocaleString() + ' rows' + (file.sheet ? ' - ' + file.sheet : '');

      var remove = document.createElement('button');
      remove.className = 'btn';
      remove.type = 'button';
      remove.textContent = 'Remove';
      remove.style.padding = '4px 10px';
      remove.addEventListener('click', function () {
        state.files = state.files.filter(function (f) { return f.id !== file.id; });
        render();
      });

      head.appendChild(toggle);
      head.appendChild(hdrWrap);
      head.appendChild(name);
      head.appendChild(meta);
      head.appendChild(remove);
      card.appendChild(head);

      var map = document.createElement('div');
      map.className = 'map';
      file.headers.forEach(function (header, i) {
        var row = document.createElement('div');
        row.className = 'maprow';

        var src = document.createElement('div');
        src.className = 'src';
        src.textContent = header;
        src.title = header;

        var sample = document.createElement('div');
        sample.className = 'sample';
        var firstVal = '';
        for (var r = 0; r < file.rows.length && r < 20; r++) {
          if (String(file.rows[r][i] == null ? '' : file.rows[r][i]).trim() !== '') { firstVal = String(file.rows[r][i]); break; }
        }
        sample.textContent = firstVal ? 'e.g. ' + firstVal.slice(0, 40) : '';
        sample.title = firstVal;

        var select = document.createElement('select');
        select.setAttribute('aria-label', 'Field for ' + header + ' in ' + file.name);
        var opts = ['__ignore'].concat(fieldOptions(file.mapping[i]));
        opts.forEach(function (name) {
          var o = document.createElement('option');
          o.value = name;
          o.textContent = name === '__ignore' ? 'Ignore this column' : name;
          if (name === file.mapping[i]) o.selected = true;
          select.appendChild(o);
        });
        select.className = file.mapping[i] === '__ignore' ? 'ignored' : (C.suggestField(header) === file.mapping[i] ? 'matched' : '');
        select.addEventListener('change', function () {
          file.mapping[i] = select.value;
          rememberFields();
          saveMappings();
          render();
        });

        row.appendChild(src);
        row.appendChild(sample);
        row.appendChild(select);
        map.appendChild(row);
      });
      card.appendChild(map);

      if (file.mapping.indexOf('Date') !== -1) {
        var dorow = document.createElement('div');
        dorow.className = 'dateorder';
        var label = document.createElement('label');
        label.textContent = 'Dates in this file read as';
        var sel = document.createElement('select');
        [['auto', 'Detect automatically'], ['dmy', 'Day first (31/12/2026)'], ['mdy', 'Month first (12/31/2026)'], ['ymd', 'Year first (2026/12/31)']].forEach(function (pair) {
          var o = document.createElement('option');
          o.value = pair[0];
          o.textContent = pair[1];
          if ((file.order || 'auto') === pair[0]) o.selected = true;
          sel.appendChild(o);
        });
        sel.addEventListener('change', function () {
          file.order = sel.value;
          recompute();
        });
        label.appendChild(sel);
        dorow.appendChild(label);
        card.appendChild(dorow);
      }

      el.filelist.appendChild(card);
    });
  }

  function recompute() {
    var active = state.files.filter(function (f) { return !f.exclude; });
    if (!active.length) {
      el.stepPreview.classList.add('hidden');
      el.stepExport.classList.add('hidden');
      el.limit.classList.add('hidden');
      return;
    }
    var result = C.merge(state.files, options());
    state.result = result;

    el.stepPreview.classList.remove('hidden');
    el.stats.textContent = result.stats.outRows.toLocaleString() + ' rows from ' + result.stats.files + ' file' + (result.stats.files === 1 ? '' : 's') +
      (result.stats.removed ? ', ' + result.stats.removed.toLocaleString() + ' blank or duplicate rows removed' : '') +
      (result.stats.totals ? ', ' + result.stats.totals.toLocaleString() + ' total row' + (result.stats.totals === 1 ? '' : 's') + ' left out' : '') + '.';

    var head = el.preview.querySelector('thead');
    var body = el.preview.querySelector('tbody');
    head.innerHTML = '';
    body.innerHTML = '';
    var htr = document.createElement('tr');
    result.fields.forEach(function (f) {
      var th = document.createElement('th');
      th.textContent = f;
      htr.appendChild(th);
    });
    head.appendChild(htr);

    var shown = result.rows.slice(0, 25);
    shown.forEach(function (row) {
      var tr = document.createElement('tr');
      result.fields.forEach(function (f) {
        var td = document.createElement('td');
        var v = row[f];
        td.textContent = v == null ? '' : String(v);
        if (typeof v === 'number') td.className = 'num';
        tr.appendChild(td);
      });
      body.appendChild(tr);
    });
    el.previewnote.textContent = result.rows.length > shown.length ? 'Showing the first 25 of ' + result.rows.length.toLocaleString() + ' rows. The download has all of them.' : '';

    // limits
    var tooBig = !state.pro && (result.stats.files > FREE_FILES || result.stats.outRows > FREE_ROWS);
    el.limit.classList.toggle('hidden', !tooBig);
    if (tooBig) {
      var reasons = [];
      if (result.stats.files > FREE_FILES) reasons.push(result.stats.files + ' files (free limit ' + FREE_FILES + ')');
      if (result.stats.outRows > FREE_ROWS) reasons.push(result.stats.outRows.toLocaleString() + ' rows (free limit ' + FREE_ROWS.toLocaleString() + ')');
      el.limittext.textContent = 'This merge has ' + reasons.join(' and ') + '. The preview above still works. To download the full table, unlock unlimited use.';
    }
    el.xlsx.disabled = tooBig;
    el.csv.disabled = tooBig;
    el.stepExport.classList.remove('hidden');
    el.exporthint.textContent = tooBig ? 'Unlock above to download.' : 'One clean table, ready for Excel or Google Sheets.';
  }

  function readFile(file) {
    return new Promise(function (resolve, reject) {
      var name = file.name || 'pasted';
      var lower = name.toLowerCase();
      var isCsv = /\.(csv|txt|tsv)$/.test(lower);
      var reader = new FileReader();
      reader.onerror = function () { reject(new Error('Could not read ' + name)); };
      if (isCsv) {
        reader.onload = function () {
          var text = String(reader.result || '').replace(/^\uFEFF/, '');
          var parsed = Papa.parse(text, { skipEmptyLines: 'greedy' });
          resolve(C.buildFile(null, name, '', parsed.data));
        };
        reader.readAsText(file);
      } else {
        reader.onload = function () {
          var wb = XLSX.read(new Uint8Array(reader.result), { type: 'array' });
          var sheetName = wb.SheetNames[0];
          var ws = wb.Sheets[sheetName];
          var table = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });
          resolve(C.buildFile(null, name, sheetName, table));
        };
        reader.readAsArrayBuffer(file);
      }
    });
  }

  function handleFiles(fileList) {
    var files = Array.prototype.slice.call(fileList || []);
    if (!files.length) return;
    var jobs = files.map(readFile);
    Promise.all(jobs).then(function (models) {
      models.forEach(function (m) {
        if (m.error) { alert(m.name + ': ' + m.error); return; }
        addFileModel(m);
      });
      render();
    }).catch(function (err) {
      alert(err.message || 'Could not read one of the files.');
    });
  }

  // Sample files: two layouts of the same kind of data.
  function loadSamples() {
    var a = 'Date,Description,Amount,Account\n' +
      '03/01/2026,Northwind Supplies Ltd,-248.50,Barclays Current\n' +
      '04/01/2026,Client payment INV-1042,1250.00,Barclays Current\n' +
      '09/01/2026,Adobe subscription,-54.99,Barclays Current\n' +
      '15/01/2026,Refund from Amazon,23.40,Barclays Current\n';
    var b = 'Posted,Payee,Debit,Credit,Notes\n' +
      '2026-01-06,Shell garage,61.20,,Fuel\n' +
      '2026-01-07,Invoice 1051 paid,,980.00,Client work\n' +
      '2026-01-11,Northwind Supplies Ltd,248.50,,Duplicate of January purchase\n' +
      '2026-01-19,Stripe payout,,312.75,Store sales\n';
    var models = [
      C.buildFile(null, 'bank-january.csv', '', Papa.parse(a, { skipEmptyLines: 'greedy' }).data),
      C.buildFile(null, 'card-statement.csv', '', Papa.parse(b, { skipEmptyLines: 'greedy' }).data)
    ];
    models.forEach(addFileModel);
    render();
  }

  function download(blob, filename) {
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 200);
  }

  // events
  el.pick.addEventListener('click', function () { el.input.click(); });
  el.drop.addEventListener('click', function (e) { if (e.target === el.drop || e.target.classList.contains('dz-title') || e.target.classList.contains('dz-sub')) el.input.click(); });
  el.drop.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); el.input.click(); } });
  el.input.addEventListener('change', function () { handleFiles(el.input.files); el.input.value = ''; });
  el.sample.addEventListener('click', loadSamples);

  ['dragenter', 'dragover'].forEach(function (evt) {
    el.drop.addEventListener(evt, function (e) { e.preventDefault(); el.drop.classList.add('drag'); });
  });
  ['dragleave', 'drop'].forEach(function (evt) {
    el.drop.addEventListener(evt, function (e) { e.preventDefault(); el.drop.classList.remove('drag'); });
  });
  el.drop.addEventListener('drop', function (e) {
    if (e.dataTransfer && e.dataTransfer.files) handleFiles(e.dataTransfer.files);
  });
  document.addEventListener('dragover', function (e) { e.preventDefault(); });
  document.addEventListener('drop', function (e) { e.preventDefault(); });

  el.addfield.addEventListener('click', function () {
    var name = el.newfield.value.trim();
    if (!name) return;
    if (state.fields.indexOf(name) === -1) state.fields.push(name);
    el.newfield.value = '';
    render();
  });

  [el.optTrim, el.optDates, el.optDedupe, el.optSource, el.optEmpty, el.optTotals].filter(Boolean).forEach(function (box) {
    box.addEventListener('change', recompute);
  });

  el.xlsx.addEventListener('click', function () {
    if (!state.result) return;
    var ws = XLSX.utils.aoa_to_sheet(C.toMatrix(state.result));
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Merged');
    XLSX.writeFile(wb, 'merged.xlsx');
  });

  el.csv.addEventListener('click', function () {
    if (!state.result) return;
    download(new Blob([C.toCSV(state.result)], { type: 'text/csv;charset=utf-8' }), 'merged.csv');
  });

  el.unlock.addEventListener('click', function () {
    var code = el.licence.value.trim().toUpperCase();
    if (UNLOCK_CODES.indexOf(code) !== -1) {
      state.pro = true;
      try { localStorage.setItem('mm.pro', '1'); } catch (e) {}
      el.limit.classList.add('hidden');
      recompute();
    } else {
      el.limitnote.textContent = 'That key was not recognised. Check for a missing character, or use the free version, which handles 3 files and 5,000 rows.';
    }
  });

  try { state.pro = localStorage.getItem('mm.pro') === '1'; } catch (e) {}

  if (/[?&]demo=1/.test(location.search)) {
    setTimeout(loadSamples, 60);
  }
})();
