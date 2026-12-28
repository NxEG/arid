/* عارض — فتح ملفات xlsx و CSV جوه المتصفح.
   مكتبة قراءة xlsx: read-excel-file (MIT © 2018 catamphetamine) — التفاصيل فى NOTICE وlicenses.html */
(function () {
  'use strict';
  var AR = ['٠','١','٢','٣','٤','٥','٦','٧','٨','٩'];
  function toAr(v) { return String(v).replace(/[0-9]/g, function (d) { return AR[+d]; }); }
  function $(id) { return document.getElementById(id); }

  var MAX_ROWS = 300;
  var rows = [], filter = '', fileName = '', sheets = [], curSheet = 0;

  function setStatus(msg, kind) {
    var s = $('status');
    s.textContent = msg || '';
    s.className = 'status' + (kind ? ' ' + kind : '');
  }
  function normText(s) {
    return String(s == null ? '' : s)
      .replace(/[\u064B-\u0652\u0640]/g, '')
      .replace(/[أإآٱ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه')
      .toLowerCase();
  }
  function isNumeric(v) {
    if (typeof v === 'number' || v instanceof Date) return true;
    var t = String(v == null ? '' : v).trim();
    return t !== '' && /^-?[0-9٠-٩][0-9٠-٩.,]*$/.test(t);
  }
  function cellText(v) {
    if (v == null) return '';
    if (v instanceof Date) {
      var d = v, p = function (n) { return (n < 10 ? '0' : '') + n; };
      // UTC مش محلى: المكتبة بترجع التاريخ نص ليل UTC، والتوقيت المحلى غرب UTC بيرجّعه يوم ورا
      return d.getUTCFullYear() + '-' + p(d.getUTCMonth() + 1) + '-' + p(d.getUTCDate());
    }
    return String(v);
  }

  /* ── CSV: محلل بسيط بيحترم علامات التنصيص ── */
  function parseCsv(text) {
    text = text.replace(/^\uFEFF/, '');
    var out = [], row = [], cur = '', q = false;
    for (var i = 0; i < text.length; i++) {
      var ch = text[i];
      if (q) {
        if (ch === '"') {
          if (text[i + 1] === '"') { cur += '"'; i++; }
          else q = false;
        } else cur += ch;
      } else if (ch === '"') q = true;
      else if (ch === ',') { row.push(cur); cur = ''; }
      else if (ch === '\n') { row.push(cur); out.push(row); row = []; cur = ''; }
      else if (ch === '\r') { /* تجاهل */ }
      else cur += ch;
    }
    if (cur !== '' || row.length) { row.push(cur); out.push(row); }
    return out.filter(function (r) { return r.some(function (c) { return String(c).trim() !== ''; }); });
  }

  function visibleRows() {
    if (!filter) return rows.slice(1);
    var f = normText(filter);
    // البحث فى صفوف البيانات بس — صف العناوين مش نتيجة
    return rows.slice(1).filter(function (r) {
      return r.some(function (c) { return normText(cellText(c)).indexOf(f) > -1; });
    });
  }

  function render() {
    var head = rows.length ? rows[0] : [];
    var body = rows.slice(1);
    var dataRows = filter ? visibleRows() : body;

    var thead = $('grid').tHead, tbody = $('grid').tBodies[0];
    thead.innerHTML = ''; tbody.innerHTML = '';

    var htr = document.createElement('tr');
    head.forEach(function (h, i) {
      var th = document.createElement('th');
      th.textContent = (h === '' || h == null) ? 'عمود ' + toAr(i + 1) : cellText(h);
      htr.appendChild(th);
    });
    thead.appendChild(htr);

    dataRows.slice(0, MAX_ROWS).forEach(function (r) {
      var tr = document.createElement('tr');
      for (var i = 0; i < head.length; i++) {
        var td = document.createElement('td');
        var v = r[i];
        td.textContent = cellText(v);
        if (isNumeric(v)) td.className = 'num';
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    });

    var total = dataRows.length;
    var sheetTag = (sheets.length > 1 && sheets[curSheet]) ? 'الورقة: ' + sheets[curSheet].name + ' · ' : '';
    $('meta').textContent = sheetTag + (filter ? 'نتيجة البحث: ' + toAr(total) + ' صف' : 'الصفوف: ' + toAr(total) + ' · الأعمدة: ' + toAr(head.length));
    var more = $('more');
    if (total > MAX_ROWS) {
      more.hidden = false;
      more.textContent = 'بيتعرض ' + toAr(MAX_ROWS) + ' من ' + toAr(total) + ' صف — البحث بيدوّر فى الكل، والتصدير بيصدّر الكل.';
    } else more.hidden = true;
  }

  function openFile(file) {
    fileName = file.name;
    $('fname').textContent = file.name;
    sheets = []; curSheet = 0;
    $('sheetSel').innerHTML = ''; $('sheetWrap').hidden = true;
    setStatus('بقرا الملف…');
    var isCsv = /\.(csv|txt)$/i.test(file.name) || /csv|text\/plain/i.test(file.type || '');
    if (isCsv) {
      var fr = new FileReader();
      fr.onerror = function () { setStatus('مش قادر أقرا الملف', 'err'); };
      fr.onload = function (e) { done(parseCsv(String(e.target.result))); };
      fr.readAsText(file, 'utf-8');
      return;
    }
    if (typeof window.readXlsxFile !== 'function') { setStatus('المكتبة مش محمّلة — أعِد تحميل الصفحة', 'err'); return; }
    window.readXlsxFile(file).then(function (out) {
      var list = (out || []).map(function (s) {
        return { name: (s && s.sheet) || 'ورقة', data: ((s && s.data) || []).map(function (r) { return r.map(cellText); }) };
      }).filter(function (s) { return s.data.length; });
      if (!list.length) { setStatus('الملف فاضى أو مفيهوش صفوف', 'err'); return; }
      sheets = list; curSheet = 0;
      var sel = $('sheetSel');
      sel.innerHTML = '';
      list.forEach(function (s, i) {
        var o = document.createElement('option');
        o.value = String(i); o.textContent = s.name; sel.appendChild(o);
      });
      sel.value = '0';
      $('sheetWrap').hidden = list.length < 2;
      done(list[0].data);
    }).catch(function () {
      setStatus('الملف مش مقروء كجدول — تأكد إنه xlsx أو csv (ملفات xls القديمة مش مدعومة)', 'err');
    });
  }

  function done(data) {
    rows = data || [];
    if (!rows.length) { setStatus('الملف فاضى أو مفيهوش صفوف', 'err'); return; }
    filter = ''; $('q').value = '';
    $('viewer').hidden = false;
    render();
    setStatus('الملف اتفتح — ' + toAr(Math.max(0, rows.length - 1)) + ' صف. كل حاجة على جهازك.', 'ok');
  }

  function download(text, name, type) {
    var blob = new Blob([text], { type: type });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
  }

  function csvOf(list) {
    return list.map(function (r) {
      return r.map(function (c) {
        var s = cellText(c);
        return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
      }).join(',');
    }).join('\r\n');
  }

  function exportCsv() {
    if (!rows.length) return;
    download('\uFEFF' + csvOf(rows), (fileName.replace(/\.[^.]+$/, '') || 'sheet') + '.csv', 'text/csv;charset=utf-8');
    setStatus('اتصدّر CSV — ' + toAr(rows.length) + ' صف', 'ok');
  }

  function exportJson() {
    if (!rows.length) return;
    var head = rows[0], out = [];
    for (var i = 1; i < rows.length; i++) {
      var o = {};
      head.forEach(function (h, k) {
        var key = (h === '' || h == null) ? 'عمود ' + (k + 1) : cellText(h);
        o[key] = rows[i][k] == null ? '' : cellText(rows[i][k]);
      });
      out.push(o);
    }
    download(JSON.stringify(out, null, 2), (fileName.replace(/\.[^.]+$/, '') || 'sheet') + '.json', 'application/json;charset=utf-8');
    setStatus('اتصدّر JSON — ' + toAr(out.length) + ' صف', 'ok');
  }

  $('pickBtn').addEventListener('click', function () { $('file').click(); });
  $('file').addEventListener('change', function (e) {
    var f = e.target.files && e.target.files[0];
    if (f) openFile(f);
    e.target.value = '';
  });
  $('q').addEventListener('input', function (e) { filter = e.target.value.trim(); render(); });
  $('sheetSel').addEventListener('change', function (e) {
    var i = parseInt(e.target.value, 10) || 0;
    if (!sheets[i]) return;
    curSheet = i; filter = ''; $('q').value = '';
    rows = sheets[i].data;
    render();
    setStatus('الورقة «' + sheets[i].name + '» — ' + toAr(Math.max(0, rows.length - 1)) + ' صف. كل حاجة على جهازك.', 'ok');
  });
  $('csvBtn').addEventListener('click', exportCsv);
  $('jsonBtn').addEventListener('click', exportJson);
  $('closeBtn').addEventListener('click', function () {
    rows = []; fileName = ''; sheets = []; curSheet = 0;
    $('sheetSel').innerHTML = ''; $('sheetWrap').hidden = true;
    $('viewer').hidden = true;
    $('fname').textContent = 'مفيش ملف مفتوح';
    setStatus('');
  });

  window.__aridDebug = function () {
    return { rows: rows.length, cols: rows.length ? rows[0].length : 0,
             shown: $('grid').tBodies[0].rows.length, filtered: !!filter, file: fileName,
             sheets: sheets.length, sheet: sheets[curSheet] ? sheets[curSheet].name : '' };
  };

  if ('serviceWorker' in navigator) {
    window.addEventListener('load', function () { navigator.serviceWorker.register('sw.js').catch(function () {}); });
  }
})();
