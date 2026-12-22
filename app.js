(function () {
  'use strict';

  /* ================= formatting ================= */
  var nf0 = new Intl.NumberFormat('en-US', { maximumFractionDigits: 0 });
  var nf1 = new Intl.NumberFormat('en-US', { maximumFractionDigits: 1 });
  var nf2 = new Intl.NumberFormat('en-US', { maximumFractionDigits: 2 });

  function num(v, d) {
    if (v == null || !isFinite(v)) return '—';
    if (d === 1) return nf1.format(v);
    if (d === 2) return nf2.format(v);
    return nf0.format(v);
  }
  function numQ(v) { return Number.isInteger(v) ? nf0.format(v) : nf1.format(v); }
  function pctf(v) { return isFinite(v) ? nf1.format(v) + '%' : '—'; }
  function signedPct(v) {
    if (!isFinite(v)) return '—';
    return (v > 0 ? '+' : '') + nf1.format(v) + '%';
  }

  var MONTHS = ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'];

  var TYPE_SALES = 'مبيعات';
  var TYPE_TRANSFER = 'تحويلات داخلية';
  var TYPE_RECEIPT = 'استلامات من موردين';
  var TYPE_OTHER = 'غير محدد';
  var TYPE_COLORS = { 'مبيعات': '#8b5cf6', 'تحويلات داخلية': '#22d3ee', 'استلامات من موردين': '#f59e0b', 'غير محدد': '#6b7280' };

  function classifyType(v) {
    var s = String(v == null ? '' : v).toLowerCase().trim();
    if (!s) return TYPE_OTHER;
    if (/transfer|تحويل|internal|نقل داخلي/.test(s)) return TYPE_TRANSFER;
    if (/receipt|goods receipt|purchase|\bpo\b|grpo|استلام|مورد/.test(s)) return TYPE_RECEIPT;
    if (/delivery|invoice|\bsale|sales|بيع|مبيعات|a\/r|ar invoice/.test(s)) return TYPE_SALES;
    return String(v).trim() || TYPE_OTHER;
  }
  function typeColor(name) { return TYPE_COLORS[name] || '#a78bfa'; }

  var CH_OBUR = 'مبيعات العبور';
  var CH_DIRECT = 'البيع المباشر';
  function classifyChannel(v) {
    var s = String(v == null ? '' : v).toLowerCase().trim();
    if (!s) return null;
    return /eubur|عبور/.test(s) ? CH_OBUR : CH_DIRECT;
  }
  /* لما الملف مافيهوش عمود قناة: القناة بتتحدد من مجموعة العميل/المورد */
  function classifyChannelGroup(v) {
    var s = String(v == null ? '' : v).toLowerCase().trim();
    if (!s) return null;
    if (/direct|مباشر/.test(s)) return CH_DIRECT;
    if (/customer|عبور|عملاء|زبون/.test(s)) return CH_OBUR;
    return null;
  }

  /* ---- الأقسام الثلاثة: المبيعات / التحويل الداخلي / الاستلامات ---- */
  var SECTIONS = {};
  SECTIONS[TYPE_SALES] = {
    key: TYPE_SALES, short: 'المبيعات', num: '١',
    tabs: ['overview', 'monthly', 'categories', 'items', 'customers', 'details'],
    labels: { categories: 'كيك / بسكويت', customers: 'العملاء' }
  };
  SECTIONS[TYPE_TRANSFER] = {
    key: TYPE_TRANSFER, short: 'التحويل الداخلي', num: '٢',
    tabs: ['overview', 'monthly', 'warehouses', 'items', 'details'],
    labels: { warehouses: 'من مخزن لمخزن' }
  };
  SECTIONS[TYPE_RECEIPT] = {
    key: TYPE_RECEIPT, short: 'الاستلامات', num: '٣',
    tabs: ['overview', 'monthly', 'customers', 'items', 'details'],
    labels: { customers: 'الموردون' }
  };
  var ALL_TABS = ['overview', 'monthly', 'type', 'warehouses', 'categories', 'items', 'customers', 'details'];
  var TAB_NAMES = { overview: 'نظرة عامة', monthly: 'الحركة الشهرية', type: 'نوع الحركة', warehouses: 'المخازن', categories: 'الفئات', items: 'الأصناف', customers: 'العملاء', details: 'التفاصيل' };

  function secCfg() { return SECTIONS[state.section] || null; }
  function secShort() { var c = secCfg(); return c ? c.short : ''; }
  function tabLabelOf(n) {
    var c = secCfg();
    if (c && c.labels && c.labels[n]) return c.labels[n];
    return TAB_NAMES[n];
  }
  function sectionTabs() {
    var c = secCfg();
    var list = c ? c.tabs.slice() : ALL_TABS.slice();
    return list.filter(function (n) {
      if (n === 'type') return state.hasTypes && !state.section;
      if (n === 'customers') return state.hasCustomers;
      if (n === 'warehouses') return state.hasWarehouses;
      return true;
    });
  }
  function catGroupOf(r) {
    var s = String((r.cat || '') + ' ' + (r.i || '')).toLowerCase();
    if (/كيك|cake|سويس|كرواسون|croissant/.test(s)) return 'كيك';
    if (/بسكويت|biscuit|cookie|ريو|تمرية/.test(s)) return 'بسكويت';
    return 'أخرى';
  }

  var state = {
    theme: 'dark',
    currency: 'د.ع',
    measure: 'value',
    rows: [],
    filtered: [],
    headers: [],
    aoa: [],
    workbook: null,
    sheetName: '',
    fileName: '',
    isDemo: true,
    mapping: {},
    filter: { from: null, to: null, year: '', type: '', channel: '', warehouse: '', category: '', customer: '' },
    topSort: 'value',
    page: 1,
    pageSize: 25,
    charts: {},
    tab: 'overview',
    itemSearch: '',
    custFirst: new Map(),
    hasCustomers: false,
    hasWarehouses: false,
    printPreview: false,
    section: '',
    catGroup: ''
  };

  function $(id) { return document.getElementById(id); }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  /* ================= dates & numbers ================= */
  function pad(n) { return n < 10 ? '0' + n : '' + n; }
  function stripTime(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
  function ymd(d) { return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
  function dmy(d) { return pad(d.getDate()) + '/' + pad(d.getMonth() + 1) + '/' + d.getFullYear(); }
  function mkDate(y, m, d) {
    if (!y || !m || !d) return null;
    var dt = new Date(y, m - 1, d);
    if (isNaN(dt.getTime()) || dt.getMonth() !== m - 1 || dt.getDate() !== d) return null;
    return dt;
  }
  function toWestern(s) {
    return String(s)
      .replace(/[\u0660-\u0669]/g, function (c) { return String(c.charCodeAt(0) - 0x0660); })
      .replace(/[\u06F0-\u06F9]/g, function (c) { return String(c.charCodeAt(0) - 0x06F0); });
  }

  function parseDate(v) {
    if (v == null || v === '') return null;
    if (v instanceof Date) {
      if (isNaN(v.getTime())) return null;
      var utcMidnight = v.getUTCHours() === 0 && v.getUTCMinutes() === 0 && v.getUTCSeconds() === 0;
      return utcMidnight ? new Date(v.getUTCFullYear(), v.getUTCMonth(), v.getUTCDate()) : stripTime(v);
    }
    if (typeof v === 'number') {
      if (v > 20000 && v < 80000) {
        var ms = Math.round((v - 25569) * 86400 * 1000);
        var dd = new Date(ms);
        return new Date(dd.getUTCFullYear(), dd.getUTCMonth(), dd.getUTCDate());
      }
      return null;
    }
    var s = toWestern(String(v)).trim();
    if (!s) return null;
    var m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
    if (m) return mkDate(+m[1], +m[2], +m[3]);
    m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})/);
    if (m) {
      var y = +m[3]; if (y < 100) y += 2000;
      var a = +m[1], b = +m[2];
      if (b > 12 && a <= 12) { var t = a; a = b; b = t; }
      return mkDate(y, b, a);
    }
    var t2 = Date.parse(s);
    if (!isNaN(t2)) return stripTime(new Date(t2));
    return null;
  }

  function parseNum(v) {
    if (v == null || v === '') return NaN;
    if (typeof v === 'number') return v;
    var s = toWestern(String(v)).trim();
    if (!s) return NaN;
    var neg = /^\(.*\)$/.test(s) || /^-/.test(s);
    s = s.replace(/[^\d.,\-]/g, '');
    if (!s) return NaN;
    if (s.indexOf(',') >= 0 && s.indexOf('.') >= 0) {
      if (s.lastIndexOf(',') > s.lastIndexOf('.')) s = s.replace(/\./g, '').replace(',', '.');
      else s = s.replace(/,/g, '');
    } else if (s.indexOf(',') >= 0) {
      if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) s = s.replace(/,/g, '');
      else s = s.replace(',', '.');
    }
    var n = parseFloat(s.replace(/-/g, function (d, i) { return i === 0 ? '-' : ''; }));
    if (isNaN(n)) return NaN;
    return neg && n > 0 ? -n : n;
  }

  /* ================= column roles ================= */
  var ROLES = [
    { key: 'date', label: 'التاريخ', kw: ['posting date', 'shipping date', 'movement date', 'docdate', 'doc date', 'invoice date', 'order date', 'تاريخ', 'التاريخ', 'date', 'يوم', 'day'] },
    { key: 'value', label: 'قيمة البيع (اختياري)', kw: ['item line total iqd', 'line total', 'item line total', 'sales amount', 'net sales', 'total amount', 'قيمة البيع', 'قيمة', 'مبيعات', 'إجمالي', 'اجمالي', 'صافي', 'amount', 'sales', 'total', 'value', 'revenue', 'net sales'] },
    { key: 'qty', label: 'الكمية', kw: ['out quantity', 'net quantity', 'quantity', 'qty', 'units', 'الكمية', 'كمية', 'عدد'] },
    { key: 'customer', label: 'العميل (اختياري)', kw: ['customer name', 'vendor name', 'supplier name', 'bp name', 'cardname', 'card name', 'اسم العميل', 'اسم المورد', 'العميل', 'customer', 'vendor', 'supplier', 'client', 'الزبون', 'account'] },
    { key: 'channel', label: 'قناة البيع (اختياري)', kw: ['sales channel', 'channel', 'قناة', 'قنوات البيع', 'slpname', 'sales employee'] },
    { key: 'chgroup', label: 'مجموعة العميل (تُستخدم لقناة البيع)', kw: ['vendor group name', 'customer group name', 'bp group name', 'business partner group', 'vendor group', 'customer group', 'sales channel group'] },
    { key: 'icode', label: 'كود الصنف (اختياري)', kw: ['item code', 'itemcode', 'item no', 'sku', 'كود الصنف', 'كود'] },
    { key: 'mtype', label: 'نوع الحركة (اختياري)', kw: ['transaction type name', 'transaction type', 'movement type', 'نوع الحركة', 'نوع العملية', 'نوع العمليه'] },
    { key: 'dim', label: 'المخزن / الفرع (اختياري)', kw: ['warehouse name', 'warehouse code', 'warehouse', 'مستودع', 'المستودع', 'مخزن', 'فرع', 'branch', 'slpname', 'sales employee'] },
    { key: 'item', label: 'الصنف', kw: ['item name', 'itemname', 'item', 'product name', 'product', 'sku', 'اسم الصنف', 'الصنف', 'صنف', 'منتج', 'description', 'البيان', 'بيان'] },
    { key: 'category', label: 'الفئة', kw: ['item category', 'item group name', 'category', 'sap master group name', 'group name', 'group', 'segment', 'family', 'الفئة', 'فئة', 'تصنيف', 'مجموعة'] },
    { key: 'cost', label: 'التكلفة (اختياري)', kw: ['total cost', 'cost amount', 'cogs', 'cost', 'التكلفة', 'تكلفة', 'تكلفه'] }
  ];

  function normHeader(h) {
    return String(h == null ? '' : h)
      .toLowerCase()
      .replace(/[\u064B-\u0652\u0640]/g, '')
      .replace(/[_\-\.\/]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function scoreHeader(norm, kw) {
    if (!norm) return 0;
    if (norm === kw) return 100 + kw.length;
    if (norm.indexOf(kw) >= 0) {
      var wordMatch = (' ' + norm + ' ').indexOf(' ' + kw + ' ') >= 0;
      return (wordMatch ? 60 : 40) + kw.length;
    }
    return 0;
  }

  function detectMapping(headers, aoa, headerIdx) {
    var pairs = [];
    headers.forEach(function (h, ci) {
      var nh = normHeader(h);
      ROLES.forEach(function (role) {
        role.kw.forEach(function (kw) {
          var sc = scoreHeader(nh, kw);
          if (sc > 0) {
            if (role.key === 'value' && /quantity|qty|\bعدد\b/.test(nh)) sc = 0;
            if (role.key === 'qty') {
              if (/\bout\b/.test(nh)) sc += 6;
              else if (/\bin\b/.test(nh)) sc -= 6;
            }
            pairs.push({ role: role.key, col: ci, score: sc });
          }
        });
      });
    });
    pairs.sort(function (a, b) { return b.score - a.score; });

    var map = {}, usedCols = {};
    pairs.forEach(function (p) {
      if (map[p.role] != null || usedCols[p.col]) return;
      map[p.role] = p.col;
      usedCols[p.col] = true;
    });

    if (map.date == null) {
      for (var c = 0; c < headers.length && map.date == null; c++) {
        if (usedCols[c]) continue;
        var ok = 0, tot = 0;
        for (var r = headerIdx + 1; r < Math.min(aoa.length, headerIdx + 30); r++) {
          var v = (aoa[r] || [])[c];
          if (v == null || v === '') continue;
          tot++;
          if (parseDate(v)) ok++;
        }
        if (tot >= 5 && ok / tot > 0.8) { map.date = c; usedCols[c] = true; }
      }
    }
    return map;
  }

  /* ================= screens & toast ================= */
  function setScreen(name) {
    $('screenUpload').hidden = name !== 'upload';
    $('screenMap').hidden = name !== 'map';
    $('screenDash').hidden = name !== 'dash';
    $('btnNewFile').hidden = name === 'upload';
    $('curWrap').hidden = name !== 'dash';
  }

  function toast(msg) {
    var t = $('toast');
    t.textContent = msg;
    t.hidden = false;
    clearTimeout(t._tm);
    t._tm = setTimeout(function () { t.hidden = true; }, 3800);
  }

  /* ================= file reading ================= */
  function readFile(file) {
    var errEl = $('uploadError');
    errEl.hidden = true;
    if (!file) return;
    var name = file.name || '';
    if (!/\.(xlsx|xls|xlsm|csv)$/i.test(name)) {
      errEl.textContent = 'الملف لازم يكون Excel أو CSV.';
      errEl.hidden = false;
      return;
    }
    var reader = new FileReader();
    reader.onerror = function () {
      errEl.textContent = 'تعذر قراءة الملف من الجهاز.';
      errEl.hidden = false;
    };
    reader.onload = function (e) {
      try {
        var wb;
        if (/\.csv$/i.test(name)) {
          var buf = e.target.result;
          var text = new TextDecoder('utf-8').decode(buf);
          if (text.indexOf('\uFFFD') >= 0) {
            try { text = new TextDecoder('windows-1256').decode(buf); } catch (e2) { /* keep utf-8 */ }
          }
          wb = XLSX.read(text, { type: 'string', cellDates: true, raw: false });
        } else {
          wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array', cellDates: true });
        }
        if (!wb || !wb.SheetNames || !wb.SheetNames.length) throw new Error('empty');
        state.workbook = wb;
        state.fileName = name;
        state.isDemo = false;
        var sel = $('sheetSelect');
        sel.innerHTML = wb.SheetNames.map(function (n) {
          return '<option value="' + esc(n) + '">' + esc(n) + '</option>';
        }).join('');
        $('sheetRow').hidden = wb.SheetNames.length < 2;
        state.sheetName = wb.SheetNames[0];
        sel.value = state.sheetName;
        loadSheet(state.sheetName);
        setScreen('map');
      } catch (err) {
        errEl.textContent = 'الملف مش مقروء كـ Excel/CSV صحيح. جرّب تصدّره تاني أو حوّله لـ xlsx.';
        errEl.hidden = false;
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function detectHeaderRow(aoa) {
    var best = 0, bestScore = -1;
    var lim = Math.min(aoa.length, 15);
    for (var i = 0; i < lim; i++) {
      var row = aoa[i] || [];
      var nonEmpty = 0, strings = 0;
      for (var j = 0; j < row.length; j++) {
        var v = row[j];
        if (v == null || String(v).trim() === '') continue;
        nonEmpty++;
        if (typeof v === 'string' && isNaN(Number(v))) strings++;
      }
      if (nonEmpty < 2) continue;
      var score = nonEmpty + strings * 0.6 - i * 0.15;
      if (score > bestScore) { bestScore = score; best = i; }
    }
    return best;
  }

  function loadSheet(name) {
    var ws = state.workbook.Sheets[name];
    var aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: false });
    if (!aoa.length) {
      $('mapError').textContent = 'الورقة فاضية.';
      $('mapError').hidden = false;
      return;
    }
    var hIdx = detectHeaderRow(aoa);
    var raw = aoa[hIdx] || [];
    var headers = [];
    var seen = {};
    for (var c = 0; c < raw.length; c++) {
      var h = raw[c] == null || String(raw[c]).trim() === '' ? 'عمود ' + (c + 1) : String(raw[c]).trim();
      if (seen[h]) h = h + ' (' + (c + 1) + ')';
      seen[h] = true;
      headers.push(h);
    }
    state.aoa = aoa;
    state.headers = headers;
    state.headerIdx = hIdx;
    state.mapping = detectMapping(headers, aoa, hIdx);
    renderMapping();
  }

  function sampleValue(ci) {
    for (var r = state.headerIdx + 1; r < Math.min(state.aoa.length, state.headerIdx + 40); r++) {
      var v = (state.aoa[r] || [])[ci];
      if (v != null && String(v).trim() !== '') return String(v).trim();
    }
    return '';
  }

  function renderMapping() {
    var grid = $('mapGrid');
    grid.innerHTML = ROLES.map(function (role) {
      var opts = ['<option value="">— بدون —</option>'];
      state.headers.forEach(function (h, ci) {
        var sv = sampleValue(ci);
        var lbl = h + (sv ? '  ·  ' + sv.slice(0, 22) : '');
        var sel = state.mapping[role.key] === ci ? ' selected' : '';
        opts.push('<option value="' + ci + '"' + sel + '>' + esc(lbl) + '</option>');
      });
      var filled = state.mapping[role.key] != null;
      var roleLabel = role.label;
      if (role.key === 'customer') roleLabel = isRecSec() ? 'المورد (اختياري)' : 'العميل (اختياري)';
      else if (role.key === 'channel') roleLabel = (isRecSec() || isTrnSec()) ? 'القناة (اختياري)' : 'قناة البيع (اختياري)';
      else if (role.key === 'value') roleLabel = (isRecSec() || isTrnSec()) ? 'القيمة (اختياري)' : 'قيمة البيع (اختياري)';
      return '<div class="field' + (filled ? ' hint-ok' : '') + '">' +
        '<label for="map-' + role.key + '">' + roleLabel + '</label>' +
        '<select id="map-' + role.key + '" data-role="' + role.key + '">' + opts.join('') + '</select>' +
        '</div>';
    }).join('');

    grid.querySelectorAll('select').forEach(function (s) {
      s.addEventListener('change', function () {
        var v = s.value === '' ? null : +s.value;
        state.mapping[s.getAttribute('data-role')] = v;
        s.parentElement.classList.toggle('hint-ok', v != null);
      });
    });

    var rows = state.aoa.slice(state.headerIdx + 1, state.headerIdx + 7);
    var head = '<thead><tr><th>#</th>' + state.headers.slice(0, 14).map(function (h) { return '<th>' + esc(h) + '</th>'; }).join('') + '</tr></thead>';
    var body = rows.map(function (r, i) {
      return '<tr><td class="num">' + (i + 1) + '</td>' + state.headers.slice(0, 14).map(function (h, ci) {
        var v = r[ci];
        if (v instanceof Date) return '<td class="num">' + dmy(v) + '</td>';
        return '<td>' + esc(v == null ? '' : v) + '</td>';
      }).join('') + '</tr>';
    }).join('');
    $('previewTable').innerHTML = head + '<tbody>' + body + '</tbody>';
    var dataRows = Math.max(0, state.aoa.length - state.headerIdx - 1);
    $('mapHint').textContent = num(dataRows) + ' صف · ' + state.headers.length + ' عمود';
  }

  /* ================= build records ================= */
  function itemLabel(name, code) {
    return code ? name + ' (' + code + ')' : name;
  }

  function cellStr(v, dflt) {
    if (v == null) return dflt;
    var s = String(v).trim();
    return s === '' ? dflt : s;
  }

  function buildRows(mapping, aoa, headerIdx) {
    var rows = [], skipped = 0, hasCost = mapping.cost != null;
    for (var r = headerIdx + 1; r < aoa.length; r++) {
      var row = aoa[r] || [];
      var empty = true;
      for (var k = 0; k < row.length; k++) { if (row[k] != null && String(row[k]).trim() !== '') { empty = false; break; } }
      if (empty) continue;
      var d = mapping.date != null ? parseDate(row[mapping.date]) : null;
      var q = mapping.qty != null ? parseNum(row[mapping.qty]) : NaN;
      var v;
      if (mapping.value != null) {
        v = parseNum(row[mapping.value]);
        if (isNaN(v)) { skipped++; continue; }
      } else {
        if (isNaN(q)) { skipped++; continue; }
        v = q;
      }
      var cost = hasCost ? parseNum(row[mapping.cost]) : NaN;
      rows.push({
        d: d,
        c: mapping.customer != null ? cellStr(row[mapping.customer], 'غير محدد') : null,
        w: mapping.dim != null ? cellStr(row[mapping.dim], 'غير محدد') : null,
        i: mapping.item != null ? cellStr(row[mapping.item], 'غير محدد') : 'غير محدد',
        cat: mapping.category != null ? cellStr(row[mapping.category], 'غير مصنف') : null,
        t: mapping.mtype != null ? classifyType(row[mapping.mtype]) : null,
        ch: mapping.channel != null ? classifyChannel(row[mapping.channel])
          : (mapping.chgroup != null ? classifyChannelGroup(row[mapping.chgroup]) : null),
        ic: mapping.icode != null ? cellStr(row[mapping.icode], '') : '',
        q: isNaN(q) ? 0 : q,
        v: v,
        cost: hasCost && isFinite(cost) ? cost : null
      });
    }
    return { rows: rows, skipped: skipped };
  }

  /* ================= aggregation ================= */
  /* في قسم المبيعات: «مبيعات العبور» عميل واحد، فبيتجمع في سطر واحد بدل تفصيل بالحساب */
  function custKeyOf(r) {
    if (r.c == null) return null;
    if (state.section === TYPE_SALES && r.ch === CH_OBUR) return CH_OBUR;
    return r.c;
  }

  function bucket(map, key) {
    var b = map.get(key);
    if (!b) { b = { v: 0, q: 0, c: 0, n: 0 }; map.set(key, b); }
    return b;
  }

  function aggregate(rows) {
    var a = {
      total: 0, qty: 0, cost: 0, hasCost: false,
      cust: new Set(), items: new Set(), whs: new Set(),
      monthly: new Map(), byCustomer: new Map(), byWarehouse: new Map(),
      byCategory: new Map(), byItem: new Map(), itemCat: new Map(), itemCode: new Map()
    };
    for (var x = 0; x < rows.length; x++) {
      var r = rows[x];
      a.total += r.v;
      a.qty += r.q;
      a.items.add(r.i);
      if (r.c != null) a.cust.add(custKeyOf(r));
      if (r.w != null) a.whs.add(r.w);
      if (r.cost != null) { a.cost += r.cost; a.hasCost = true; }
      if (r.d) {
        var mk = r.d.getFullYear() * 12 + r.d.getMonth();
        var m = a.monthly.get(mk) || { v: 0, q: 0, c: 0, n: 0 };
        m.v += r.v; m.q += r.q; m.n++;
        if (r.cost != null) m.c += r.cost;
        a.monthly.set(mk, m);
      }
      if (r.c != null) { var bc = bucket(a.byCustomer, custKeyOf(r)); bc.v += r.v; bc.q += r.q; bc.n++; if (r.cost != null) bc.c += r.cost; }
      if (r.w != null) { var bw = bucket(a.byWarehouse, r.w); bw.v += r.v; bw.q += r.q; bw.n++; if (r.cost != null) bw.c += r.cost; }
      var bg = bucket(a.byCategory, r.cat || r.i); bg.v += r.v; bg.q += r.q; bg.n++; if (r.cost != null) bg.c += r.cost;
      var bi = bucket(a.byItem, r.i); bi.v += r.v; bi.q += r.q; bi.n++; if (r.cost != null) bi.c += r.cost;
      if (!a.itemCat.has(r.i)) a.itemCat.set(r.i, r.cat || r.i);
      if (!a.itemCode.has(r.i) && r.ic) a.itemCode.set(r.i, r.ic);
    }
    a.avg = rows.length ? a.total / rows.length : 0;
    a.margin = a.hasCost && a.total > 0 ? (a.total - a.cost) / a.total * 100 : NaN;
    return a;
  }

  function mapToArr(map) {
    var out = [];
    map.forEach(function (v, k) { out.push({ name: k, v: v.v, q: v.q, c: v.c, n: v.n }); });
    return out;
  }

  function monthlyArr(map) {
    var keys = [];
    map.forEach(function (v, k) { keys.push(k); });
    keys.sort(function (a, b) { return a - b; });
    return keys.map(function (k) {
      var m = map.get(k);
      return { key: k, label: MONTHS[k % 12] + ' ' + Math.floor(k / 12), v: m.v, q: m.q, c: m.c, n: m.n };
    });
  }

  /* ================= chart helpers ================= */
  function theme() {
    if (state.theme === 'light') {
      return { text: '#3a3350', grid: 'rgba(30,16,60,.09)', muted: '#5b5470', border: 'rgba(30,16,60,.12)', tipBg: '#ffffff', tipText: '#241a37' };
    }
    return { text: '#c9c3dd', grid: 'rgba(255,255,255,.07)', muted: '#a49cc0', border: 'rgba(255,255,255,.10)', tipBg: '#1b1530', tipText: '#f4f1ff' };
  }
  var PALETTE = ['#8b5cf6', '#c084fc', '#6d28d9', '#a78bfa', '#7c3aed', '#d8b4fe', '#5b21b6', '#9333ea', '#e9d5ff', '#4c1d95'];

  function destroyChart(k) {
    if (state.charts[k]) { state.charts[k].destroy(); state.charts[k] = null; }
  }
  function anim() { return state.theme === 'light' ? false : { duration: 600, easing: 'easeOutQuart' }; }
  function unitLabel() {
    if (state.measure === 'value') return state.currency;
    return state.filter.type === TYPE_SALES ? 'علبة' : 'وحدة';
  }

  function qtyUnit() { return state.filter.type === TYPE_SALES ? 'علبة' : 'وحدة'; }
  function isRecSec() { return state.section === TYPE_RECEIPT; }
  function isTrnSec() { return state.section === TYPE_TRANSFER; }
  function isSalesSec() { return state.section === TYPE_SALES; }
  function showCust() { return state.hasCustomers && !isTrnSec(); }
  function custN() { return isRecSec() ? 'مورد' : 'عميل'; }
  function custP() { return isRecSec() ? 'موردين' : 'عملاء'; }
  function custPluralT() { return isRecSec() ? 'الموردون' : 'العملاء'; }
  function custPDef() { return isRecSec() ? 'الموردين' : 'العملاء'; }
  function docTitle() {
    if (isRecSec()) return 'تحليل الاستلامات';
    if (isTrnSec()) return 'تحليل التحويل الداخلي';
    if (isSalesSec()) return 'تحليل أداء المبيعات';
    return 'تحليل حركة المخازن';
  }
  function measureLabel() {
    if (state.measure !== 'value') return 'الكمية';
    if (isRecSec()) return 'قيمة الاستلامات';
    if (isTrnSec()) return 'الكمية';
    if (isSalesSec()) return 'المبيعات';
    return 'القيمة';
  }

  function tip(t) {
    return {
      rtl: true, backgroundColor: t.tipBg, borderColor: 'rgba(139,92,246,.4)', borderWidth: 1,
      titleColor: t.tipText, bodyColor: t.tipText, padding: 10
    };
  }

  function lineChart(canvasId, key, monthly, withCost) {
    var t = theme();
    destroyChart(key);
    var isVal = state.measure === 'value';
    var ds = [{
      label: measureLabel(),
      data: monthly.map(function (m) { return isVal ? m.v : m.q; }),
      borderColor: '#8b5cf6',
      backgroundColor: state.theme === 'light' ? 'rgba(139,92,246,.12)' : 'rgba(139,92,246,.16)',
      borderWidth: 2.5, pointRadius: 3, pointHoverRadius: 6,
      pointBackgroundColor: '#c084fc', pointBorderColor: '#8b5cf6',
      tension: .35, fill: true
    }];
    if (withCost) {
      ds.push({
        label: 'التكلفة',
        data: monthly.map(function (m) { return m.c; }),
        borderColor: state.theme === 'light' ? '#9a8fb5' : '#6f6790',
        backgroundColor: 'transparent', borderWidth: 2, borderDash: [6, 4],
        pointRadius: 0, tension: .35, fill: false
      });
    }
    state.charts[key] = new Chart($(canvasId), {
      type: 'line',
      data: { labels: monthly.map(function (m) { return m.label; }), datasets: ds },
      options: {
        responsive: true, maintainAspectRatio: false, animation: anim(),
        interaction: { mode: 'index', intersect: false },
        plugins: {
          legend: { display: !!withCost, position: 'top', rtl: true, labels: { color: t.text, boxWidth: 10, boxHeight: 10, usePointStyle: true, font: { size: 11 } } },
          tooltip: Object.assign(tip(t), {
            callbacks: {
              label: function (c) { return c.dataset.label + ': ' + num(c.parsed.y) + ' ' + unitLabel(); },
              afterBody: function (items) {
                var i = items[0].dataIndex;
                return 'الكمية: ' + numQ(monthly[i].q) + ' · ' + num(monthly[i].n) + ' صف';
              }
            }
          })
        },
        scales: {
          x: { grid: { color: t.grid, drawTicks: false }, border: { color: t.border }, ticks: { color: t.muted, font: { size: 11 }, autoSkip: true, maxTicksLimit: 12, maxRotation: 60, minRotation: 45 } },
          y: { grid: { color: t.grid }, border: { display: false }, ticks: { color: t.muted, font: { size: 11 }, callback: function (v) { return num(v); } } }
        }
      }
    });
  }

  function hBarChart(canvasId, key, arr, color) {
    var t = theme();
    destroyChart(key);
    var top = arr.slice(0, 10).reverse();
    state.charts[key] = new Chart($(canvasId), {
      type: 'bar',
      data: {
        labels: top.map(function (c) { return c.name; }),
        datasets: [{
          data: top.map(function (c) { return state.measure === 'value' ? c.v : c.q; }),
          backgroundColor: color || 'rgba(139,92,246,.78)',
          hoverBackgroundColor: '#c084fc',
          borderRadius: 6, barThickness: 14
        }]
      },
      options: {
        indexAxis: 'y', responsive: true, maintainAspectRatio: false, animation: anim(),
        plugins: {
          legend: { display: false },
          tooltip: Object.assign(tip(t), {
            callbacks: { label: function (c) { return num(c.parsed.x) + ' ' + unitLabel(); } }
          })
        },
        scales: {
          x: { reverse: true, position: 'bottom', grid: { color: t.grid }, border: { display: false }, ticks: { color: t.muted, font: { size: 10 }, maxTicksLimit: 6, callback: function (v) { return num(v); } } },
          y: { position: 'right', grid: { display: false }, border: { display: false }, ticks: { color: t.text, font: { size: 11 } } }
        }
      }
    });
  }

  function doughnutChart(canvasId, key, arr) {
    var t = theme();
    var top = arr.slice(0, 8);
    var rest = arr.slice(8);
    if (rest.length) {
      top.push({ name: 'أخرى', v: rest.reduce(function (s, x) { return s + x.v; }, 0) });
    }
    destroyChart(key);
    state.charts[key] = new Chart($(canvasId), {
      type: 'doughnut',
      data: {
        labels: top.map(function (c) { return c.name; }),
        datasets: [{
          data: top.map(function (c) { return state.measure === 'value' ? c.v : c.q; }),
          backgroundColor: PALETTE,
          borderColor: state.theme === 'light' ? '#ffffff' : '#131020',
          borderWidth: 3, hoverOffset: 6
        }]
      },
      options: {
        responsive: true, maintainAspectRatio: false, cutout: '62%', animation: anim(),
        plugins: {
          legend: { position: 'bottom', rtl: true, labels: { color: t.text, boxWidth: 9, boxHeight: 9, usePointStyle: true, padding: 10, font: { size: 11 } } },
          tooltip: Object.assign(tip(t), {
            callbacks: {
              label: function (c) {
                var tot = c.dataset.data.reduce(function (s, v) { return s + v; }, 0);
                var pc = tot ? (c.parsed / tot * 100) : 0;
                return c.label + ': ' + num(c.parsed) + ' ' + unitLabel() + ' (' + nf1.format(pc) + '%)';
              }
            }
          })
        }
      }
    });
  }

  /* ================= filters ================= */
  function computeFiltered() {
    var f = state.filter;
    return state.rows.filter(function (r) {
      if (f.year && (!r.d || r.d.getFullYear() !== +f.year)) return false;
      if (f.from && (!r.d || r.d.getTime() < f.from.getTime())) return false;
      if (f.to && (!r.d || r.d.getTime() > f.to.getTime())) return false;
      if (f.type && r.t !== f.type) return false;
      if (state.section && r.t !== state.section) return false;
      if (state.catGroup && catGroupOf(r) !== state.catGroup) return false;
      if (f.channel && (!state.section || state.section === TYPE_SALES) && r.ch !== f.channel) return false;
      if (f.warehouse && r.w !== f.warehouse) return false;
      if (f.customer && r.c !== f.customer) return false;
      if (f.category && (r.cat || r.i) !== f.category) return false;
      return true;
    });
  }

  /* المخازن بتتعرض حسب القسم: قسم المبيعات بيوري مخازن البيع بس */
  function fillWarehouseOptions(whsMap) {
    var sel = $('fWarehouse');
    if (!sel) return;
    var whs = whsMap;
    if (!whs) {
      whs = {};
      var src = state.section ? state.rows.filter(function (r) { return r.t === state.section; }) : state.rows;
      src.forEach(function (r) { if (r.w != null) whs[r.w] = (whs[r.w] || 0) + r.v; });
    }
    var arr = Object.keys(whs).sort(function (a, b) { return whs[b] - whs[a]; });
    var cur = sel.value;
    var allLabel = 'كل المخازن';
    if (state.section && arr.length) allLabel = 'كل المخازن (' + num(arr.length) + ')';
    sel.innerHTML = '<option value="">' + allLabel + '</option>' + arr.map(function (k) {
      return '<option value="' + esc(k) + '">' + esc(k) + '</option>';
    }).join('');
    if (cur && arr.indexOf(cur) >= 0) {
      sel.value = cur;
    } else {
      sel.value = '';
      if (state.filter) state.filter.warehouse = '';
    }
  }

  function populateFilters() {
    var custs = {}, cats = {}, whs = {}, years = {}, min = null, max = null;
    state.rows.forEach(function (r) {
      if (r.c != null) custs[r.c] = (custs[r.c] || 0) + r.v;
      if (r.w != null && (!state.section || r.t === state.section)) whs[r.w] = (whs[r.w] || 0) + r.v;
      var c = r.cat || r.i;
      cats[c] = (cats[c] || 0) + r.v;
      if (r.d) {
        years[r.d.getFullYear()] = true;
        if (!min || r.d < min) min = r.d;
        if (!max || r.d > max) max = r.d;
      }
    });
    function opts(map, allLabel) {
      var arr = Object.keys(map).sort(function (a, b) { return map[b] - map[a]; });
      return '<option value="">' + allLabel + '</option>' + arr.map(function (k) {
        return '<option value="' + esc(k) + '">' + esc(k) + '</option>';
      }).join('');
    }
    var types = {};
    state.rows.forEach(function (r) { if (r.t) types[r.t] = (types[r.t] || 0) + 1; });
    var typeArr = Object.keys(types);
    if (typeArr.length) {
      $('typeWrap').hidden = false;
      $('fType').innerHTML = '<option value="">كل الأنواع</option>' + typeArr.map(function (t) {
        return '<option value="' + esc(t) + '">' + esc(t) + ' (' + num(types[t]) + ')</option>';
      }).join('');
      state.typeOptsHTML = $('fType').innerHTML;
    } else {
      $('typeWrap').hidden = true;
      $('fType').innerHTML = '';
    }
    var chans = {};
    state.rows.forEach(function (r) { if (r.ch) chans[r.ch] = (chans[r.ch] || 0) + 1; });
    if (Object.keys(chans).length) {
      $('chanWrap').hidden = false;
      $('fChannel').innerHTML = '<option value="">كل القنوات</option>' +
        [CH_OBUR, CH_DIRECT].filter(function (c) { return chans[c]; }).map(function (c) {
          return '<option value="' + esc(c) + '">' + esc(c) + '</option>';
        }).join('');
      state.chanOptsHTML = $('fChannel').innerHTML;
    } else {
      $('chanWrap').hidden = true;
      $('fChannel').innerHTML = '';
    }
    $('fCustomer').innerHTML = opts(custs, isRecSec() ? 'كل الموردين' : 'كل العملاء');
    state.custOptsHTML = $('fCustomer').innerHTML;
    fillWarehouseOptions(whs);
    $('fCategory').innerHTML = opts(cats, 'كل الفئات');
    var yearArr = Object.keys(years).sort();
    if (yearArr.length > 1) {
      $('yearWrap').hidden = false;
      $('fYear').innerHTML = '<option value="">كل السنوات</option>' + yearArr.map(function (y) {
        return '<option value="' + y + '">' + y + '</option>';
      }).join('');
    } else {
      $('yearWrap').hidden = true;
      $('fYear').innerHTML = '';
    }
    if (min) {
      $('fFrom').min = ymd(min); $('fFrom').max = ymd(max);
      $('fTo').min = ymd(min); $('fTo').max = ymd(max);
    }
  }

  function readFilters() {
    state.filter.from = $('fFrom').value ? parseDate($('fFrom').value) : null;
    state.filter.to = $('fTo').value ? parseDate($('fTo').value) : null;
    state.filter.year = $('fYear').value || '';
    state.filter.type = $('fType').value || '';
    state.filter.channel = $('fChannel').value || '';
    state.filter.warehouse = $('fWarehouse').value;
    state.filter.customer = $('fCustomer').value;
    state.filter.category = $('fCategory').value;
    state.page = 1;
  }

  function period() {
    var min = null, max = null;
    state.rows.forEach(function (r) {
      if (!r.d) return;
      var t = r.d.getTime();
      if (min === null || t < min) min = t;
      if (max === null || t > max) max = t;
    });
    var from = state.filter.from ? state.filter.from.getTime() : min;
    var to = state.filter.to ? state.filter.to.getTime() : max;
    if (from == null || to == null || to < from) return null;
    var len = Math.round((to - from) / 86400000) + 1;
    return {
      from: new Date(from), to: new Date(to), len: len,
      prevFrom: new Date(from - len * 86400000), prevTo: new Date(from - 86400000)
    };
  }

  /* ================= dashboard ================= */
  function showDashboard(rows, meta) {
    state.rows = rows;
    state.isDemo = !!meta.demo;
    state.measure = meta.measure || 'value';
    state.baseMeasure = state.measure;
    state.page = 1;
    state.tab = 'overview';
    state.itemSearch = '';
    state.filter = { from: null, to: null, year: '', type: '', warehouse: '', category: '', customer: '' };
    state.section = '';
    state.catGroup = '';
    $('fFrom').value = '';
    $('fTo').value = '';
    $('fYear').value = '';
    $('fType').value = '';
    $('fChannel').value = '';
    $('fWarehouse').value = '';
    $('fCustomer').value = '';
    $('fCategory').value = '';
    $('itemSearch').value = '';

    state.custFirst = new Map();
    var hasC = false, hasW = false;
    rows.forEach(function (r) {
      if (r.c != null) {
        hasC = true;
        var cur = state.custFirst.get(r.c);
        if (r.d && (!cur || r.d < cur)) state.custFirst.set(r.c, r.d);
      }
      if (r.w != null) hasW = true;
    });
    state.hasCustomers = hasC;
    state.hasWarehouses = hasW;
    state.hasTypes = rows.some(function (r) { return !!r.t; });
    state.hasChannel = rows.some(function (r) { return !!r.ch; });
    state.obourCust = {};
    rows.forEach(function (r) { if (r.ch === CH_OBUR && r.c != null) state.obourCust[r.c] = true; });

    $('custWrap').hidden = !state.hasCustomers;
    $('whWrap').hidden = !state.hasWarehouses;
    populateFilters();
    $('sourceLine').textContent = meta.label;
    setScreen('dash');
    renderAll();
    window.scrollTo(0, 0);
  }

  function typeIsSales() { return !state.filter.type || state.filter.type === TYPE_SALES; }

  function updateTabVisibility() {
    var allowed = sectionTabs();
    var btns = document.querySelectorAll('.tab');
    for (var i = 0; i < btns.length; i++) {
      var n = btns[i].getAttribute('data-tab');
      var ok = allowed.indexOf(n) >= 0;
      btns[i].hidden = !ok;
      btns[i].textContent = ok ? tabLabelOf(n) : '';
    }
    var panels = document.querySelectorAll('.panel-tab');
    for (var j = 0; j < panels.length; j++) {
      var id = panels[j].id.replace('tab-', '');
      panels[j].setAttribute('data-print', allowed.indexOf(id) >= 0 ? '1' : '0');
    }
    if (allowed.indexOf(state.tab) < 0) state.tab = 'overview';
  }

  function syncSectionUI() {
    var secs = document.querySelectorAll('.sections .sec');
    for (var i = 0; i < secs.length; i++) {
      secs[i].classList.toggle('active', (secs[i].getAttribute('data-sec') || '') === state.section);
    }
    var chips = $('catChips');
    if (chips) {
      chips.hidden = state.section !== TYPE_SALES;
      var cs = chips.querySelectorAll('.chip');
      for (var k = 0; k < cs.length; k++) cs[k].classList.toggle('active', (cs[k].getAttribute('data-cat') || '') === state.catGroup);
    }
    var tw = $('typeWrap');
    if (tw && state.hasTypes) tw.hidden = !!state.section;
    var keys = ['overview', 'monthly', 'type', 'warehouses', 'categories', 'items', 'customers', 'details'];
    var visTabs = state.section ? sectionTabs() : keys;
    for (var q = 0; q < keys.length; q++) {
      var el = document.querySelector('#tab-' + keys[q] + ' h2.tab-title');
      if (el) el.textContent = visTabs.indexOf(keys[q]) >= 0 ? ((state.section ? secShort() + ' · ' : '') + tabLabelOf(keys[q])) : '';
    }
    if (state.section !== TYPE_SALES) {
      ['chanCards', 'chanObourTable', 'chanDirectTable'].forEach(function (id) {
        var e = $(id); if (e) e.innerHTML = '';
      });
    }
    if (isTrnSec()) {
      ['custTable', 'newCustTable'].forEach(function (id) {
        var e = $(id); if (e) e.innerHTML = '';
      });
      ['custChartTitle', 'custTableTitle', 'newCustTitle'].forEach(function (id) {
        var e = $(id); if (e) e.textContent = '';
      });
    }
    if ($('mapGrid') && $('mapGrid').children.length) renderMapping();
    if ($('pcSec')) $('pcSec').textContent = state.section ? ('القسم: ' + secShort()) : 'كل الأقسام';
    var cw = $('chanWrap');
    if (cw) {
      var showChan = state.hasChannel && (!state.section || state.section === TYPE_SALES);
      cw.hidden = !showChan;
      cw.style.display = showChan ? '' : 'none';
    }
    var custW = $('custWrap');
    if (custW) {
      custW.hidden = !state.hasCustomers || state.section === TYPE_TRANSFER;
      var cl = custW.querySelector('label');
      if (cl) cl.textContent = isTrnSec() ? '' : (isRecSec() ? 'المورد' : 'العميل');
    }
    var whW = $('whWrap');
    if (whW) whW.hidden = !state.hasWarehouses;
    if ($('whWrap')) {
      var whl = $('whWrap').querySelector('label');
      if (whl) whl.textContent = isSalesSec() ? 'المخزن (FG1 · FG2)' : 'المخزن';
    }
    var note = $('secNote');
    if (note) {
      if (isSalesSec()) {
        var saleWhs = [];
        state.rows.forEach(function (r) {
          if (r.t === TYPE_SALES && r.w != null && saleWhs.indexOf(r.w) < 0) saleWhs.push(r.w);
        });
        saleWhs.sort();
        note.hidden = false;
        note.textContent = 'قسم المبيعات بيشتغل من ' + num(saleWhs.length) + ' مخزن بس: ' +
          (saleWhs.join(' · ') || '—') + ' — والقنوات: ' + CH_OBUR + ' · ' + CH_DIRECT +
          ' (القناة بتتحدد من مجموعة العميل: Customers = ' + CH_OBUR + ' · Direct sales = ' + CH_DIRECT + ')';
      } else {
        note.hidden = true;
        note.textContent = '';
      }
    }
    var h1El = document.querySelector('header h1') || document.querySelector('h1');
    if (h1El) h1El.textContent = docTitle();
    ['printTitle', 'pdfTitle'].forEach(function (id) { var e = $(id); if (e) e.textContent = docTitle(); });
    if ($('fCustomer') && $('fCustomer').options.length) {
      $('fCustomer').options[0].textContent = isRecSec() ? 'كل الموردين' : 'كل العملاء';
    }
    if ($('custChartTitle')) $('custChartTitle').textContent = isTrnSec() ? '' : ('أعلى ١٠ ' + custP());
    if ($('custTableTitle')) $('custTableTitle').textContent = isTrnSec() ? '' : custPluralT();
    if ($('newCustTitle')) $('newCustTitle').textContent = isTrnSec() ? '' : (custP() + ' جدد في الفترة');
    var salesOn = !state.section || isSalesSec();
    if ($('chanLabel')) $('chanLabel').textContent = salesOn ? 'قناة البيع' : '';
    if ($('chanTrendTitle')) $('chanTrendTitle').textContent = salesOn ? 'الترند الشهري لكل قناة' : '';
    if ($('chanObourTitle')) $('chanObourTitle').textContent = salesOn ? (CH_OBUR + ' — عميل واحد') : '';
    if ($('chanDirectTitle')) $('chanDirectTitle').textContent = salesOn ? ('أعلى عملاء ' + CH_DIRECT) : '';
    if (state._secApplied !== state.section) {
      state._secApplied = state.section;
      if ($('fChannel')) $('fChannel').innerHTML = salesOn ? (state.chanOptsHTML || '') : '';
      if ($('fType')) $('fType').innerHTML = state.section ? '' : (state.typeOptsHTML || '');
      if ($('fCustomer')) $('fCustomer').innerHTML = isTrnSec() ? '' : (state.custOptsHTML || $('fCustomer').innerHTML);
      if ($('fCustomer') && $('fCustomer').options.length) $('fCustomer').options[0].textContent = isRecSec() ? 'كل الموردين' : 'كل العملاء';
      if ($('fCustomer')) $('fCustomer').value = '';
      if ($('fChannel')) $('fChannel').value = '';
      if ($('fType')) $('fType').value = '';
      if (state.filter) { state.filter.channel = ''; state.filter.type = state.section ? '' : state.filter.type; }
    }
    if (state.isDemo && $('sourceLine')) {
      $('sourceLine').textContent = 'بيانات تجريبية · ' + num(state.rows.length) + ' صف' + (state.section ? ' · ' + secShort() : '');
    }
    if (!document.body.classList.contains('deck-single')) document.title = docTitle();
    document.body.classList.toggle('sec-sales', state.section === TYPE_SALES);
    document.body.classList.toggle('sec-transfer', state.section === TYPE_TRANSFER);
    document.body.classList.toggle('sec-receipt', state.section === TYPE_RECEIPT);
  }

  function setSection(sec) {
    state.section = sec || '';
    state.measure = state.section === TYPE_TRANSFER ? 'qty' : (state.baseMeasure || state.measure);
    state.filter.type = state.section;
    state.catGroup = '';
    state.page = 1;
    var f = $('fType');
    if (f) f.value = state.section;
    state.tab = 'overview';
    state.filter.warehouse = '';
    fillWarehouseOptions();
    renderAll();
    var s = document.querySelector('.sections');
    if (s) s.scrollIntoView({ block: 'start', behavior: 'smooth' });
  }

  function setTab(name) {
    state.tab = name;
    var tabs = document.querySelectorAll('.tab');
    for (var i = 0; i < tabs.length; i++) tabs[i].classList.toggle('active', tabs[i].getAttribute('data-tab') === name);
    var panels = document.querySelectorAll('.panel-tab');
    for (var j = 0; j < panels.length; j++) panels[j].classList.toggle('active', panels[j].id === 'tab-' + name);
    renderTab(name);
  }

  function renderAll() {
    state.filtered = computeFiltered();
    state.agg = aggregate(state.filtered);
    updateTabVisibility();
    syncSectionUI();
    renderKPIs();
    renderHighlights();
    var tabs = document.querySelectorAll('.tab');
    for (var i = 0; i < tabs.length; i++) tabs[i].classList.toggle('active', tabs[i].getAttribute('data-tab') === state.tab);
    var panels = document.querySelectorAll('.panel-tab');
    for (var j = 0; j < panels.length; j++) panels[j].classList.toggle('active', panels[j].id === 'tab-' + state.tab);
    renderTab(state.tab);
    $('rowCount').textContent = '(' + num(state.filtered.length) + ' صف بعد الفلترة)';
    var p = period();
    $('printMeta').textContent = $('sourceLine').textContent + (p ? ' · من ' + dmy(p.from) + ' إلى ' + dmy(p.to) : '');
    $('printStamp').textContent = 'أُنشئ في ' + dmy(new Date()) + ' · خالد بورتال';
    if ($('pcSub')) {
      var pcs = $('sourceLine').textContent + (p ? '  ·  من ' + dmy(p.from) + ' إلى ' + dmy(p.to) : '');
      $('pcSub').textContent = pcs;
      var dimN = showCust() ? state.agg.cust.size : state.agg.whs.size;
      var dimL = showCust() ? custN() : 'مخزن';
      $('pcKpis').innerHTML = [
        [totalLabel(), num(state.agg.total) + ' ' + unitLabel()],
        ['عدد الحركات', num(state.filtered.length)],
        ['عدد ' + (showCust() ? custP() : 'المخازن'), num(dimN) + ' ' + dimL],
        ['عدد الأصناف', num(state.agg.items.size)]
      ].map(function (k) {
        return '<div class="pc-kpi"><div class="pc-label">' + k[0] + '</div><div class="pc-val">' + k[1] + '</div></div>';
      }).join('');
      $('pcFoot').textContent = 'أُنشئ في ' + dmy(new Date()) + ' · خالد بورتال';
    }
  }

  function renderTab(name) {
    if (name === 'overview') renderOverview();
    else if (name === 'monthly') renderMonthly();
    else if (name === 'type') renderType();
    else if (name === 'warehouses') renderWarehouses();
    else if (name === 'categories') renderCategories();
    else if (name === 'items') renderItems();
    else if (name === 'customers') renderCustomers();
    else if (name === 'details') renderDetail();
  }

  function totalLabel() {
    if (state.filter.type === TYPE_SALES) return 'إجمالي المبيعات';
    if (state.filter.type === TYPE_TRANSFER) return 'إجمالي التحويلات';
    if (state.filter.type === TYPE_RECEIPT) return 'إجمالي الاستلامات';
    return state.measure === 'value' ? 'إجمالي القيمة' : 'إجمالي الكمية';
  }

  function renderKPIs() {
    var a = state.agg, rows = state.filtered;
    var isVal = state.measure === 'value';
    var cards = [];
    var money = function (v) { return num(v) + '<span class="cur">' + esc(state.currency) + '</span>'; };
    var units = function (v) { return numQ(v) + '<span class="cur">' + esc(qtyUnit()) + '</span>'; };

    if (state.section === TYPE_SALES) {
      var ob = 0, di = 0, obN = 0, diN = 0;
      rows.forEach(function (r) { if (r.ch === CH_OBUR) { ob += r.v; obN++; } else if (r.ch === CH_DIRECT) { di += r.v; diN++; } });
      var tot = ob + di || 1;
      cards = [
        { label: 'إجمالي المبيعات', value: isVal ? money(a.total) : units(a.qty), sub: num(rows.length) + ' سطر بيع', cls: 'accent' },
        { label: 'مبيعات العبور', value: isVal ? money(ob) : numQ(obN) + ' سطر', sub: pctf(ob / tot * 100) + ' من المبيعات' },
        { label: 'البيع المباشر', value: isVal ? money(di) : numQ(diN) + ' سطر', sub: pctf(di / tot * 100) + ' من المبيعات' },
        { label: 'عدد العملاء', value: num(a.cust.size), sub: 'عميل مختلف' },
        { label: 'عدد الأصناف', value: num(a.items.size), sub: 'صنف مختلف' }
      ];
    } else if (state.section === TYPE_TRANSFER) {
      var routes = {}, topRoute = null, topQ = -1;
      rows.forEach(function (r) {
        var k = (r.w || '—') + ' ← ' + (r.w2 || '—');
        routes[k] = (routes[k] || 0) + r.q;
        if (routes[k] > topQ) { topQ = routes[k]; topRoute = k; }
      });
      cards = [
        { label: 'إجمالي الكمية المحوّلة', value: units(a.qty), sub: num(rows.length) + ' سطر تحويل', cls: 'accent' },
        { label: 'عدد التحويلات', value: num(rows.length), sub: 'حركة تحويل داخلي' },
        { label: 'عدد الأصناف المتحوّلة', value: num(a.items.size), sub: 'صنف مختلف' },
        { label: 'أكثر مسار تحويل', value: topRoute ? '<span class="kpi-sm">' + esc(topRoute) + '</span>' : '—', sub: topRoute ? numQ(topQ) + ' ' + esc(qtyUnit()) : 'محتاج عمود المخزن المستلم' },
        { label: 'عدد المخازن', value: num(a.whs.size), sub: 'مخزن متأثر' }
      ];
    } else if (state.section === TYPE_RECEIPT) {
      var sup = mapToArr(a.byCustomer).sort(function (x, y) { return y.v - x.v; });
      cards = [
        { label: isVal ? 'إجمالي قيمة الاستلامات' : 'إجمالي الكميات المستلمة', value: isVal ? money(a.total) : units(a.qty), sub: num(rows.length) + ' سطر استلام', cls: 'accent' },
        { label: 'عدد الموردين', value: num(a.cust.size), sub: 'مورد مختلف' },
        { label: 'عدد الاستلامات', value: num(rows.length), sub: 'حركة استلام' },
        { label: 'أعلى مورد', value: sup[0] ? '<span class="kpi-sm">' + esc(sup[0].name) + '</span>' : '—', sub: sup[0] ? (isVal ? money(sup[0].v) : units(sup[0].q)) : '' },
        { label: 'عدد الأصناف المستلمة', value: num(a.items.size), sub: 'صنف مختلف' }
      ];
    } else {
      cards = [
        { label: totalLabel(), value: num(a.total) + '<span class="cur">' + esc(isVal ? state.currency : 'وحدة') + '</span>', sub: num(rows.length) + ' صف', cls: 'accent' },
        showCust() ? { label: 'عدد ' + custPDef(), value: num(a.cust.size), sub: custN() + ' مختلف' } : { label: 'عدد المخازن', value: num(a.whs.size), sub: 'مخزن' },
        { label: 'عدد الأصناف', value: num(a.items.size), sub: 'صنف مختلف' },
        { label: isVal ? 'متوسط قيمة السطر' : 'متوسط الكمية للسطر', value: num(a.avg) + '<span class="cur">' + esc(isVal ? state.currency : 'وحدة') + '</span>', sub: (isVal ? 'الإجمالي' : 'إجمالي الكمية') + ' ÷ ' + num(rows.length) },
        a.hasCost ? { label: 'الهامش', value: pctf(a.margin), sub: 'التكلفة ' + num(a.cost) + ' ' + esc(state.currency), cls: a.margin >= 0 ? 'good' : 'bad' } : { label: 'الهامش', value: '—', sub: 'محتاج عمود تكلفة' }
      ];
    }
    $('kpis').innerHTML = cards.map(function (c) {
      return '<div class="kpi ' + (c.cls || '') + '">' +
        '<div class="kpi-label">' + c.label + '</div>' +
        '<div class="kpi-value">' + c.value + '</div>' +
        '<div class="kpi-sub">' + c.sub + '</div>' +
        '</div>';
    }).join('');
  }

  function renderHighlights() {
    var a = state.agg;
    var monthly = monthlyArr(a.monthly);
    var best = null;
    monthly.forEach(function (m) { if (!best || m.v > best.v) best = m; });
    var items = mapToArr(a.byItem).sort(function (x, y) { return y.v - x.v; });
    var rows;
    if (state.section === TYPE_TRANSFER) {
      var routes = {}, topR = null, topQ = -1;
      state.filtered.forEach(function (r) {
        var k = (r.w || '—') + ' ← ' + (r.w2 || '—');
        routes[k] = (routes[k] || 0) + r.q;
        if (routes[k] > topQ) { topQ = routes[k]; topR = k; }
      });
      rows = [
        ['أفضل شهر', best ? best.label : '—', best ? numQ(best.q) + ' ' + qtyUnit() : ''],
        ['أعلى صنف متحوّل', items[0] ? items[0].name : '—', items[0] ? numQ(items[0].q) + ' ' + qtyUnit() : ''],
        ['أكثر مسار تحويل', topR || '—', topR ? numQ(topQ) + ' ' + qtyUnit() : '']
      ];
    } else if (state.section === TYPE_RECEIPT) {
      var sup = mapToArr(a.byCustomer).sort(function (x, y) { return y.v - x.v; });
      var isVal = state.measure === 'value';
      rows = [
        ['أفضل شهر', best ? best.label : '—', best ? num(best.v) + ' ' + unitLabel() : ''],
        ['أعلى صنف مستلم', items[0] ? items[0].name : '—', items[0] ? num(items[0].v) + ' ' + unitLabel() : ''],
        ['أعلى مورد', sup[0] ? sup[0].name : '—', sup[0] ? (isVal ? num(sup[0].v) + ' ' + unitLabel() : numQ(sup[0].q) + ' ' + qtyUnit()) : '']
      ];
    } else {
      var dims = showCust()
        ? mapToArr(a.byCustomer).sort(function (x, y) { return y.v - x.v; })
        : mapToArr(a.byWarehouse).sort(function (x, y) { return y.v - x.v; });
      rows = [
        ['أفضل شهر', best ? best.label : '—', best ? num(best.v) + ' ' + unitLabel() : ''],
        ['أعلى صنف', items[0] ? items[0].name : '—', items[0] ? num(items[0].v) + ' ' + unitLabel() : ''],
        [showCust() ? ('أعلى ' + custN()) : 'أعلى مخزن', dims[0] ? dims[0].name : '—', dims[0] ? num(dims[0].v) + ' ' + unitLabel() : '']
      ];
    }
    $('highlights').innerHTML = rows.map(function (r) {
      return '<div class="hl"><span class="hl-label">' + r[0] + '</span>' +
        '<span class="hl-value">' + esc(r[1]) + ' <span class="hl-num">' + r[2] + '</span></span></div>';
    }).join('');
  }

  function renderOverview() {
    var a = state.agg;
    var monthly = monthlyArr(a.monthly);
    $('ovTrendTitle').textContent = state.section === TYPE_SALES
      ? 'ترند المبيعات الشهري'
      : state.section === TYPE_TRANSFER
        ? 'حركة التحويل الداخلي شهريًا'
        : state.section === TYPE_RECEIPT
          ? 'الاستلامات شهريًا'
          : (state.measure === 'value' ? 'ترند الحركة الشهرية' : 'الحركة الشهرية (كمية)');
    $('trendBadge').textContent = monthly.length ? (monthly.length + ' شهر') : 'لا يوجد تاريخ';
    lineChart('ovTrend', 'ov', monthly, a.hasCost);
    var isVal = state.measure === 'value';
    var topArr = mapToArr(a.byItem).sort(function (x, y) { return (isVal ? y.v - x.v : y.q - x.q); }).slice(0, 8);
    var maxV = topArr.reduce(function (m, x) { return Math.max(m, isVal ? x.v : x.q); }, 1);
    if ($('ovTopTitle')) $('ovTopTitle').textContent = state.section === TYPE_TRANSFER ? 'أعلى ٨ أصناف متحوّلة' : state.section === TYPE_RECEIPT ? 'أعلى ٨ أصناف مستلمة' : 'أعلى ٨ أصناف';
    if ($('ovTopBadge')) $('ovTopBadge').textContent = num(a.items.size) + ' صنف';
    if ($('ovTopTable')) $('ovTopTable').innerHTML =
      '<thead><tr><th>#</th><th>الصنف</th><th class="num">' + (isVal ? 'القيمة' : 'الكمية') + '</th><th class="num">%</th></tr></thead><tbody>' +
      (topArr.map(function (it, i) {
        var val = isVal ? it.v : it.q;
        return '<tr><td><span class="rank">' + (i + 1) + '</span></td><td>' + esc(itemLabel(it.name, a.itemCode.get(it.name))) + '</td>' +
          '<td class="num">' + (isVal ? num(it.v) : numQ(it.q)) + '</td>' +
          '<td class="bar-cell"><div class="bar" style="width:' + Math.max(4, val / maxV * 100) + '%"></div></td></tr>';
      }).join('') || '<tr><td colspan="4" class="empty">لا توجد بيانات</td></tr>') + '</tbody>';
  }

  function yearList(rows) {
    var ys = {};
    rows.forEach(function (r) { if (r.d) ys[r.d.getFullYear()] = true; });
    return Object.keys(ys).map(Number).sort(function (a, b) { return a - b; });
  }

  function rowsInMonth(rows, y, m) {
    return rows.filter(function (r) { return r.d && r.d.getFullYear() === y && r.d.getMonth() === m; });
  }

  function cmpDelta(cur, prev) {
    if (prev == null || !isFinite(prev) || prev === 0) return '—';
    var d = (cur - prev) / Math.abs(prev) * 100;
    return '<span class="' + (d >= 0 ? 'delta-up' : 'delta-down') + '">' + signedPct(d) + '</span>';
  }

  function renderMonthly() {
    var a = state.agg;
    var monthly = monthlyArr(a.monthly);
    var p = period();
    var ySel = state.filter.year;
    var isVal = state.measure === 'value';
    $('moTrendTitle').textContent = isVal
      ? (isSalesSec() ? 'المبيعات شهريًا'
        : isRecSec() ? 'الاستلامات شهريًا'
          : isTrnSec() ? 'التحويل الداخلي شهريًا'
            : (state.filter.type === TYPE_SALES ? 'المبيعات شهريًا' : 'الحركة شهريًا'))
      : 'الكمية شهريًا';
    $('moBadge').textContent = p ? ('من ' + dmy(p.from) + ' إلى ' + dmy(p.to)) : '';
    lineChart('moTrend', 'mo', monthly, a.hasCost);

    var years = yearList(state.rows);
    var showYears = !ySel && years.length > 1;
    $('yearCard').hidden = !showYears;
    $('cmpCard').hidden = showYears;
    if ($('monthCard')) $('monthCard').hidden = showYears;

    if (showYears) renderYearCompare(years, isVal);
    else renderPeriodCompare(p, isVal);

    var valOf = function (m) { return isVal ? m.v : m.q; };
    var maxV = monthly.reduce(function (m, x) { return Math.max(m, valOf(x)); }, 1);
    $('monthTable').innerHTML =
      '<thead><tr><th>الشهر</th><th class="num">' + (isVal ? 'القيمة' : 'الكمية') + '</th>' + (isVal ? '<th class="num">الكمية</th>' : '') + '<th class="num">الحركات</th><th class="num">%</th></tr></thead><tbody>' +
      (monthly.map(function (m) {
        return '<tr><td>' + m.label + '</td><td class="num">' + (isVal ? num(m.v) : numQ(m.q)) + '</td>' + (isVal ? '<td class="num">' + numQ(m.q) + '</td>' : '') + '<td class="num">' + num(m.n) + '</td>' +
          '<td class="bar-cell"><div class="bar" style="width:' + Math.max(3, valOf(m) / maxV * 100) + '%"></div></td></tr>';
      }).join('') || '<tr><td colspan="5" class="empty">لا توجد بيانات</td></tr>') + '</tbody>';
  }

  function renderYearCompare(years, isVal) {
    var rows = state.filtered;
    var per = years.map(function (y) {
      var sub = rows.filter(function (r) { return r.d && r.d.getFullYear() === y; });
      return { y: y, agg: aggregate(sub), n: sub.length };
    });
    $('yearBadge').textContent = per.length + ' سنة';

    var t = theme();
    destroyChart('year');
    state.charts.year = new Chart($('yearChart'), {
      type: 'bar',
      data: {
        labels: per.map(function (x) { return String(x.y); }),
        datasets: [{
          data: per.map(function (x) { return x.agg.total; }),
          backgroundColor: 'rgba(139,92,246,.78)',
          hoverBackgroundColor: '#c084fc',
          borderRadius: 6,
          barThickness: 34
        }]
      },
      options: {
        responsive: true, maintainAspectRatio: false, animation: anim(),
        plugins: {
          legend: { display: false },
          tooltip: Object.assign(tip(t), {
            callbacks: { label: function (c) { return num(c.parsed.y) + ' ' + unitLabel(); } }
          })
        },
        scales: {
          x: { grid: { display: false }, border: { color: t.border }, ticks: { color: t.text, font: { size: 12 } } },
          y: { grid: { color: t.grid }, border: { display: false }, ticks: { color: t.muted, font: { size: 10 }, callback: function (v) { return num(v); } } }
        }
      }
    });

    $('yearTable').innerHTML =
      '<thead><tr><th>السنة</th><th class="num">' + (isVal ? 'القيمة' : 'الكمية') + '</th><th class="num">الكمية</th><th class="num">الحركات</th><th class="num">التغير</th></tr></thead><tbody>' +
      per.map(function (x, i) {
        var prev = i > 0 ? per[i - 1].agg.total : null;
        return '<tr><td>' + x.y + '</td><td class="num">' + num(x.agg.total) + '</td><td class="num">' + numQ(x.agg.qty) + '</td>' +
          '<td class="num">' + num(x.n) + '</td><td class="num">' + (prev == null ? '—' : cmpDelta(x.agg.total, prev)) + '</td></tr>';
      }).join('') + '</tbody>';
  }

  function renderPeriodCompare(p, isVal) {
    var rows = state.filtered;
    var last = null;
    rows.forEach(function (r) { if (r.d && (!last || r.d > last)) last = r.d; });
    var cur = null, prev = null, curLabel = '', prevLabel = '';
    if (last) {
      var cy = last.getFullYear(), cm = last.getMonth();
      var py = cm === 0 ? cy - 1 : cy, pm = cm === 0 ? 11 : cm - 1;
      var curRows = rowsInMonth(rows, cy, cm);
      var prevRows = rowsInMonth(rows, py, pm);
      cur = { agg: aggregate(curRows), n: curRows.length };
      prev = { agg: aggregate(prevRows), n: prevRows.length };
      var now = new Date();
      curLabel = (cy === now.getFullYear() && cm === now.getMonth()) ? 'الشهر الجاري' : MONTHS[cm] + ' ' + cy;
      prevLabel = MONTHS[pm] + ' ' + py;
    }
    $('cmpTitle').textContent = last ? (curLabel + ' VS ' + prevLabel) : 'مقارنة بالفترة السابقة';

    var dimCount = showCust() ? custP() : 'المخازن';
    var dimCur = cur ? (showCust() ? cur.agg.cust.size : cur.agg.whs.size) : 0;
    var dimPrev = prev ? (showCust() ? prev.agg.cust.size : prev.agg.whs.size) : 0;
    var rowsCmp = [
      [isVal ? 'القيمة' : 'الكمية', cur ? num(cur.agg.total) : '—', prev ? num(prev.agg.total) : '—', cur && prev ? cmpDelta(cur.agg.total, prev.agg.total) : '—'],
      ['الكمية', cur ? numQ(cur.agg.qty) : '—', prev ? numQ(prev.agg.qty) : '—', cur && prev ? cmpDelta(cur.agg.qty, prev.agg.qty) : '—'],
      ['عدد الحركات', cur ? num(cur.n) : '—', prev ? num(prev.n) : '—', cur && prev ? cmpDelta(cur.n, prev.n) : '—'],
      ['عدد ' + dimCount, cur ? num(dimCur) : '—', prev ? num(dimPrev) : '—', '—'],
      ['عدد الأصناف', cur ? num(cur.agg.items.size) : '—', prev ? num(prev.agg.items.size) : '—', '—'],
      ['متوسط الحركة', cur ? num(cur.agg.avg) : '—', prev ? num(prev.agg.avg) : '—', cur && prev ? cmpDelta(cur.agg.avg, prev.agg.avg) : '—']
    ];
    $('compareTable').innerHTML =
      '<thead><tr><th>المؤشر</th><th class="num">' + (curLabel || 'الفترة') + '</th><th class="num">' + (prevLabel || 'السابقة') + '</th><th class="num">التغير</th></tr></thead><tbody>' +
      rowsCmp.map(function (r) {
        return '<tr><td>' + r[0] + '</td><td class="num">' + r[1] + '</td><td class="num">' + r[2] + '</td><td class="num">' + r[3] + '</td></tr>';
      }).join('') + '</tbody>';
    $('compareNote').textContent = curLabel
      ? 'مقارنة ' + curLabel + ' مع ' + prevLabel + ' (الشهر اللي قبله)'
      : 'مفيش تواريخ كافية للمقارنة.';
  }

  function renderWarehouses() {
    var a = state.agg;
    var arr = mapToArr(a.byWarehouse).sort(function (x, y) { return y.v - x.v; });
    var isTransfer = state.section === TYPE_TRANSFER;
    $('whChartTitle').textContent = isTransfer
      ? 'الكمية المتحركة من كل مخزن'
      : (state.measure === 'value'
        ? (isRecSec() ? 'قيمة الاستلامات لكل مخزن' : isSalesSec() ? 'المبيعات لكل مخزن' : 'القيمة لكل مخزن')
        : 'الكمية لكل مخزن');
    hBarChart('whChart', 'wh', arr);
    renderRoutes(isTransfer);
    var isValW = state.measure === 'value';
    var total = (isValW ? a.total : a.qty) || 1;
    $('whTable').innerHTML =
      '<thead><tr><th>المخزن</th><th class="num">' + (isValW ? 'القيمة' : 'الكمية') + '</th>' + (isValW ? '<th class="num">الكمية</th>' : '') + '<th class="num">الأسطر</th><th>الحصة</th></tr></thead><tbody>' +
      arr.map(function (c) {
        return '<tr><td>' + esc(c.name) + '</td><td class="num">' + (isValW ? num(c.v) : numQ(c.q)) + '</td>' + (isValW ? '<td class="num">' + numQ(c.q) + '</td>' : '') + '<td class="num">' + num(c.n) + '</td>' +
          '<td class="bar-cell"><div class="bar" style="width:' + Math.max(3, (isValW ? c.v : c.q) / total * 100) + '%"></div></td></tr>';
      }).join('') + '</tbody>';
  }

  function renderRoutes(isTransfer) {
    var wrap = $('routeWrap'), note = $('routeNote');
    if (!wrap) return;
    var rows = state.filtered;
    var hasW2 = rows.some(function (r) { return !!r.w2; });
    wrap.hidden = !isTransfer || !hasW2;
    note.hidden = !isTransfer || hasW2;
    if (isTransfer && !hasW2) {
      note.textContent = 'الملف مافيهوش عمود «المخزن المستلم»، فمش ممكن نبني مسار من مخزن لمخزن. ضيف العمود (To Warehouse) ومسار التحويل هيظهر هنا.';
      return;
    }
    if (!isTransfer || !hasW2) return;
    var map = new Map();
    rows.forEach(function (r) {
      if (!r.w2) return;
      var k = r.w + ' ← ' + r.w2;
      var b = map.get(k) || { q: 0, n: 0, items: new Set(), last: null };
      b.q += r.q; b.n++; b.items.add(r.i);
      if (r.d && (!b.last || r.d > b.last)) b.last = r.d;
      map.set(k, b);
    });
    var arr = [];
    map.forEach(function (v, k) { arr.push({ name: k, q: v.q, n: v.n, items: v.items.size, last: v.last }); });
    arr.sort(function (x, y) { return y.q - x.q; });
    var maxQ = arr.reduce(function (m, x) { return Math.max(m, x.q); }, 1);
    $('routeBadge').textContent = arr.length + ' مسار';
    $('routeTable').innerHTML =
      '<thead><tr><th>المسار</th><th class="num">الكمية</th><th class="num">عدد التحويلات</th><th class="num">عدد الأصناف</th><th class="num">آخر تحويل</th><th>الحصة</th></tr></thead><tbody>' +
      (arr.map(function (x) {
        return '<tr><td>' + esc(x.name) + '</td><td class="num">' + numQ(x.q) + '</td><td class="num">' + num(x.n) + '</td>' +
          '<td class="num">' + num(x.items) + '</td><td class="num">' + (x.last ? dmy(x.last) : '—') + '</td>' +
          '<td class="bar-cell"><div class="bar" style="width:' + Math.max(4, x.q / maxQ * 100) + '%"></div></td></tr>';
      }).join('') || '<tr><td colspan="6" class="empty">لا توجد مسارات</td></tr>') + '</tbody>';
  }

  function renderCategories() {
    var a = state.agg;
    var arr = mapToArr(a.byCategory).sort(function (x, y) { return y.v - x.v; });
    $('catTitle').textContent = (state.measure === 'value' ? (state.filter.type === TYPE_SALES ? 'المبيعات' : 'القيمة') : 'الكمية') + ' حسب الفئة';
    doughnutChart('catChart', 'cat', arr);
    var isValC = state.measure === 'value';
    var total = (isValC ? a.total : a.qty) || 1;
    $('catTable').innerHTML =
      '<thead><tr><th>الفئة</th><th class="num">' + (isValC ? 'القيمة' : 'الكمية') + '</th>' + (isValC ? '<th class="num">الكمية</th>' : '') + '<th>الحصة</th></tr></thead><tbody>' +
      arr.map(function (c) {
        return '<tr><td>' + esc(c.name) + '</td><td class="num">' + (isValC ? num(c.v) : numQ(c.q)) + '</td>' + (isValC ? '<td class="num">' + numQ(c.q) + '</td>' : '') +
          '<td class="bar-cell"><div class="bar" style="width:' + Math.max(3, (isValC ? c.v : c.q) / total * 100) + '%"></div></td></tr>';
      }).join('') + '</tbody>';
  }

  function renderItems() {
    var a = state.agg;
    var arr = mapToArr(a.byItem);
    arr.sort(function (x, y) { return state.topSort === 'qty' ? y.q - x.q : y.v - x.v; });
    var top = arr.slice(0, 10);
    var maxV = top.reduce(function (m, x) { return Math.max(m, x.v); }, 1);
    var maxQ = top.reduce(function (m, x) { return Math.max(m, x.q); }, 1);
    var isVal = state.measure === 'value';
    $('itemsTable').innerHTML =
      '<thead><tr><th>#</th><th>الصنف</th><th>الفئة</th><th class="num">الكمية</th>' + (isVal ? '<th class="num">القيمة</th>' : '') + '<th>الحصة</th></tr></thead><tbody>' +
      (top.map(function (it, i) {
        var w = (state.topSort === 'qty' || !isVal) ? (it.q / maxQ * 100) : (it.v / maxV * 100);
        return '<tr><td><span class="rank">' + (i + 1) + '</span></td><td>' + esc(itemLabel(it.name, a.itemCode.get(it.name))) + '</td>' +
          '<td class="muted">' + esc(a.itemCat.get(it.name) || '—') + '</td>' +
          '<td class="num">' + numQ(it.q) + '</td>' +
          (isVal ? '<td class="num">' + num(it.v) + '</td>' : '') +
          '<td class="bar-cell"><div class="bar" style="width:' + Math.max(4, w) + '%"></div></td></tr>';
      }).join('') || '<tr><td colspan="6" class="empty">لا توجد بيانات</td></tr>') + '</tbody>';

    var q = state.itemSearch.trim().toLowerCase();
    var all = arr.filter(function (it) { return !q || it.name.toLowerCase().indexOf(q) >= 0; });
    var shown = all.slice(0, 200);
    $('itemsAllTable').innerHTML =
      '<thead><tr><th>الصنف</th><th>الفئة</th><th class="num">الكمية</th>' + (isVal ? '<th class="num">القيمة</th>' : '') + '<th class="num">الأسطر</th></tr></thead><tbody>' +
      (shown.map(function (it) {
        return '<tr><td>' + esc(itemLabel(it.name, a.itemCode.get(it.name))) + '</td><td class="muted">' + esc(a.itemCat.get(it.name) || '—') + '</td>' +
          '<td class="num">' + numQ(it.q) + '</td>' + (isVal ? '<td class="num">' + num(it.v) + '</td>' : '') +
          '<td class="num">' + num(it.n) + '</td></tr>';
      }).join('') || '<tr><td colspan="5" class="empty">مفيش صنف بالاسم ده</td></tr>') + '</tbody>';
    $('itemsAllNote').textContent = num(all.length) + ' صنف' + (all.length > shown.length ? ' — بيظهر أول ' + num(shown.length) : '');
  }

  function renderChannels() {
    var rows = state.filtered.filter(function (r) { return r.ch; });
    $('chanBlock').hidden = !state.hasChannel || !rows.length;
    if ($('chanBlock').hidden) { destroyChart('chan'); return; }
    var isVal = state.measure === 'value';
    var map = new Map();
    rows.forEach(function (r) {
      var b = map.get(r.ch) || { v: 0, q: 0, n: 0, cust: new Set(), monthly: new Map() };
      b.v += r.v; b.q += r.q; b.n++;
      if (r.c) b.cust.add(r.c);
      if (r.d) {
        var mk = r.d.getFullYear() * 12 + r.d.getMonth();
        b.monthly.set(mk, (b.monthly.get(mk) || 0) + r.v);
      }
      map.set(r.ch, b);
    });
    var total = rows.reduce(function (sum, r) { return sum + r.v; }, 0) || 1;
    $('chanCards').innerHTML = [CH_OBUR, CH_DIRECT].map(function (name) {
      var b = map.get(name) || { v: 0, q: 0, n: 0, cust: new Set() };
      var who = name === CH_OBUR ? 'عميل واحد' : (num(b.cust.size) + ' ' + custN());
      return '<div class="kpi">' +
        '<div class="kpi-label">' + name + '</div>' +
        '<div class="kpi-value">' + num(b.v) + '<span class="cur">' + esc(isVal ? state.currency : unitLabel()) + '</span></div>' +
        '<div class="kpi-sub">' + who + ' · ' + numQ(b.q) + ' ' + qtyUnit() + ' · ' + nf1.format(b.v / total * 100) + '%</div>' +
        '</div>';
    }).join('');
    if ($('chanNote')) {
      $('chanNote').textContent = CH_OBUR + ' بتتحسب كعميل واحد — مفيش تفصيل بالمنطقة ولا بالحساب. ' + CH_DIRECT +
        ' بيتفصّل بالعميل بالاسم، وبياخد ديلي كيك · كيك بار · منتجات أبو جنة · السميلي.';
    }

    var keys = {};
    map.forEach(function (b) { b.monthly.forEach(function (v, k) { keys[k] = true; }); });
    var ks = Object.keys(keys).map(Number).sort(function (a, b) { return a - b; });
    var t = theme();
    destroyChart('chan');
    state.charts.chan = new Chart($('chanTrend'), {
      type: 'line',
      data: {
        labels: ks.map(function (k) { return MONTHS[k % 12] + ' ' + Math.floor(k / 12); }),
        datasets: [CH_OBUR, CH_DIRECT].map(function (name, i) {
          var b = map.get(name) || { monthly: new Map() };
          return {
            label: name,
            data: ks.map(function (k) { return b.monthly.get(k) || 0; }),
            borderColor: i === 0 ? '#8b5cf6' : '#22d3ee',
            backgroundColor: 'transparent', borderWidth: 2.2, pointRadius: 2.5, tension: .35
          };
        })
      },
      options: {
        responsive: true, maintainAspectRatio: false, animation: anim(),
        interaction: { mode: 'index', intersect: false },
        plugins: {
          legend: { position: 'top', rtl: true, labels: { color: t.text, boxWidth: 10, boxHeight: 10, usePointStyle: true, font: { size: 11 } } },
          tooltip: Object.assign(tip(t), { callbacks: { label: function (c) { return c.dataset.label + ': ' + num(c.parsed.y) + ' ' + unitLabel(); } } })
        },
        scales: {
          x: { grid: { color: t.grid, drawTicks: false }, border: { color: t.border }, ticks: { color: t.muted, font: { size: 10 } } },
          y: { grid: { color: t.grid }, border: { display: false }, ticks: { color: t.muted, font: { size: 10 }, callback: function (v) { return num(v); } } }
        }
      }
    });

    function chanTable(el, name) {
      var list = [];
      var agg = new Map();
      rows.forEach(function (r) {
        if (r.ch !== name || !r.c) return;
        var b = agg.get(r.c) || { v: 0, q: 0, n: 0 };
        b.v += r.v; b.q += r.q; b.n++;
        agg.set(r.c, b);
      });
      agg.forEach(function (b, k) { list.push({ name: k, v: b.v, q: b.q, n: b.n }); });
      list.sort(function (x, y) { return y.v - x.v; });
      $(el).innerHTML = '<thead><tr><th>العميل</th><th class="num">' + (isVal ? 'القيمة' : unitLabel()) + '</th><th class="num">' + unitLabel() + '</th><th class="num">الحركات</th></tr></thead><tbody>' +
        (list.slice(0, 10).map(function (c) {
          return '<tr><td>' + esc(c.name) + '</td><td class="num">' + num(c.v) + '</td><td class="num">' + numQ(c.q) + '</td><td class="num">' + num(c.n) + '</td></tr>';
        }).join('') || '<tr><td colspan="4" class="empty">لا يوجد عملاء</td></tr>') + '</tbody>';
    }
    var obB = map.get(CH_OBUR) || { v: 0, q: 0, n: 0 };
    $('chanObourTable').innerHTML =
      '<thead><tr><th>القناة</th><th class="num">' + (isVal ? 'القيمة' : unitLabel()) + '</th><th class="num">الحصة</th><th class="num">الحركات</th></tr></thead><tbody>' +
      '<tr><td>' + CH_OBUR + ' — عميل واحد</td><td class="num">' + num(obB.v) + '</td><td class="num">' + nf1.format(obB.v / total * 100) + '%</td><td class="num">' + num(obB.n) + '</td></tr>' +
      '</tbody>';
    chanTable('chanDirectTable', CH_DIRECT);
  }

  function renderCustomers() {
    var a = state.agg;
    var dim = custN();
    var dimPl = custP();
    if ($('custChartTitle')) $('custChartTitle').textContent = 'أعلى ١٠ ' + custP();
    if ($('custTableTitle')) $('custTableTitle').textContent = custPluralT();
    if ($('newCustTitle')) $('newCustTitle').textContent = dimPl + ' جدد في الفترة';
    if (state.section !== TYPE_RECEIPT) renderChannels();
    else { $('chanBlock').hidden = true; destroyChart('chan'); }
    var arr = mapToArr(a.byCustomer).sort(function (x, y) { return y.v - x.v; });
    hBarChart('custChart', 'cust', arr);
    var isVal = state.measure === 'value';
    var first = new Map(), last = {};
    state.custFirst.forEach(function (d, name) {
      if (!d) return;
      var k = (state.section === TYPE_SALES && state.obourCust && state.obourCust[name]) ? CH_OBUR : name;
      var f0 = first.get(k);
      if (!f0 || d < f0) first.set(k, d);
    });
    state.filtered.forEach(function (r) {
      if (r.c == null || !r.d) return;
      var k = custKeyOf(r);
      var cur = last[k];
      if (!cur || r.d > cur) last[k] = r.d;
    });
    $('custTable').innerHTML =
      '<thead><tr><th>' + dim + '</th><th class="num">' + (isVal ? 'القيمة' : 'الكمية') + '</th><th class="num">الكمية</th><th class="num">الأسطر</th><th class="num">' + (dim === 'المورد' ? 'أول توريد' : 'أول شراء') + '</th><th class="num">' + (dim === 'المورد' ? 'آخر توريد' : 'آخر شراء') + '</th></tr></thead><tbody>' +
      arr.map(function (c) {
        var f1 = first.get(c.name), l1 = last[c.name];
        return '<tr><td>' + esc(c.name) + '</td><td class="num">' + num(c.v) + '</td><td class="num">' + numQ(c.q) + '</td><td class="num">' + num(c.n) + '</td>' +
          '<td class="num">' + (f1 ? dmy(f1) : '—') + '</td><td class="num">' + (l1 ? dmy(l1) : '—') + '</td></tr>';
      }).join('') + '</tbody>';

    var p = period();
    var newOnes = [];
    if (p) {
      state.custFirst.forEach(function (d, name) {
        if (state.section === TYPE_SALES && state.obourCust && state.obourCust[name]) return;
        if (d && d.getTime() >= p.from.getTime() && d.getTime() <= p.to.getTime()) {
          var b = a.byCustomer.get(name);
          newOnes.push({ name: name, d: d, v: b ? b.v : 0, q: b ? b.q : 0 });
        }
      });
      newOnes.sort(function (x, y) { return y.v - x.v; });
    }
    $('newCustTable').innerHTML =
      '<thead><tr><th>' + dim + '</th><th class="num">' + (dim === 'المورد' ? 'أول توريد' : 'أول شراء') + '</th><th class="num">' + (isVal ? 'القيمة' : 'الكمية') + '</th><th class="num">الكمية</th></tr></thead><tbody>' +
      (newOnes.map(function (c) {
        return '<tr><td>' + esc(c.name) + '</td><td class="num">' + dmy(c.d) + '</td><td class="num">' + num(c.v) + '</td><td class="num">' + numQ(c.q) + '</td></tr>';
      }).join('') || '<tr><td colspan="4" class="empty">مفيش ' + custP() + ' جدد في الفترة دي</td></tr>') + '</tbody>';
  }

  function renderDetail() {
    var rows = state.filtered;
    var hasCost = rows.some(function (r) { return r.cost != null; });
    var isVal = state.measure === 'value';
    var total = rows.length;
    var pages = Math.max(1, Math.ceil(total / state.pageSize));
    if (state.page > pages) state.page = pages;
    var start = (state.page - 1) * state.pageSize;
    var slice = rows.slice(start, start + state.pageSize);
    var head = '<thead><tr><th>التاريخ</th>' + (state.hasWarehouses ? '<th>المخزن</th>' : '') +
      (showCust() ? '<th>' + (isRecSec() ? 'المورد' : (state.section ? 'العميل' : 'العميل / المورد')) + '</th>' : '') +
      (state.hasChannel && isSalesSec() ? '<th>قناة البيع</th>' : '') +
      '<th>الفئة</th><th>الصنف</th><th class="num">الكمية</th>' + (isVal ? '<th class="num">القيمة</th>' : '') +
      (hasCost ? '<th class="num">التكلفة</th><th class="num">الهامش</th>' : '') + '</tr></thead>';
    var body = slice.map(function (r) {
      var m = (r.cost != null && r.v) ? ((r.v - r.cost) / r.v * 100) : NaN;
      return '<tr><td class="num">' + (r.d ? dmy(r.d) : '—') + '</td>' +
        (state.hasWarehouses ? '<td>' + esc(r.w || '—') + '</td>' : '') +
        (showCust() ? '<td>' + esc(r.c || '—') + '</td>' : '') +
        (state.hasChannel && isSalesSec() ? '<td>' + esc(r.ch || '—') + '</td>' : '') +
        '<td class="muted">' + esc(r.cat || '—') + '</td>' +
        '<td>' + esc(itemLabel(r.i, r.ic)) + '</td>' +
        '<td class="num">' + numQ(r.q) + '</td>' +
        (isVal ? '<td class="num">' + num(r.v) + '</td>' : '') +
        (hasCost ? '<td class="num">' + (r.cost == null ? '—' : num(r.cost)) + '</td><td class="num">' + pctf(m) + '</td>' : '') +
        '</tr>';
    }).join('');
    $('detailTable').innerHTML = head + '<tbody>' + (body || '<tr><td colspan="8" class="empty">لا توجد صفوف مطابقة للفلاتر</td></tr>') + '</tbody>';
    $('pageInfo').textContent = total ? ('صفحة ' + state.page + ' من ' + pages) : 'لا صفوف';
    $('prevPage').disabled = state.page <= 1;
    $('nextPage').disabled = state.page >= pages;
  }

  /* ================= movement types tab ================= */
  function renderType() {
    var rows = state.filtered;
    var map = new Map();
    rows.forEach(function (r) {
      var k = r.t || TYPE_OTHER;
      var b = map.get(k);
      if (!b) { b = { v: 0, q: 0, n: 0, monthly: new Map() }; map.set(k, b); }
      b.v += r.v; b.q += r.q; b.n++;
      if (r.d) {
        var mk = r.d.getFullYear() * 12 + r.d.getMonth();
        b.monthly.set(mk, (b.monthly.get(mk) || 0) + r.v);
      }
    });
    var types = [];
    map.forEach(function (v, k) { types.push({ name: k, v: v.v, q: v.q, n: v.n, monthly: v.monthly }); });
    types.sort(function (a, b) { return b.v - a.v; });
    var total = rows.reduce(function (sum, r) { return sum + r.v; }, 0) || 1;
    var isVal = state.measure === 'value';

    $('typeCards').innerHTML = types.map(function (ty) {
      var share = ty.v / total * 100;
      return '<div class="kpi" style="border-color:' + typeColor(ty.name) + '55">' +
        '<div class="kpi-label">' + esc(ty.name) + '</div>' +
        '<div class="kpi-value">' + num(ty.v) + '<span class="cur">' + esc(isVal ? state.currency : 'وحدة') + '</span></div>' +
        '<div class="kpi-sub">' + numQ(ty.q) + ' وحدة · ' + num(ty.n) + ' حركة · ' + nf1.format(share) + '%</div>' +
        '</div>';
    }).join('') || '<div class="empty">لا توجد بيانات</div>';

    var keys = {};
    types.forEach(function (ty) { ty.monthly.forEach(function (v, k) { keys[k] = true; }); });
    var sortedKeys = Object.keys(keys).map(Number).sort(function (a, b) { return a - b; });
    var labels = sortedKeys.map(function (k) { return MONTHS[k % 12] + ' ' + Math.floor(k / 12); });
    var t = theme();
    destroyChart('typeTrend');
    state.charts.typeTrend = new Chart($('typeTrend'), {
      type: 'line',
      data: {
        labels: labels,
        datasets: types.map(function (ty) {
          return {
            label: ty.name,
            data: sortedKeys.map(function (k) { return ty.monthly.get(k) || 0; }),
            borderColor: typeColor(ty.name),
            backgroundColor: 'transparent',
            borderWidth: 2.2,
            pointRadius: 2.5,
            tension: .35
          };
        })
      },
      options: {
        responsive: true, maintainAspectRatio: false, animation: anim(),
        interaction: { mode: 'index', intersect: false },
        plugins: {
          legend: { position: 'top', rtl: true, labels: { color: t.text, boxWidth: 10, boxHeight: 10, usePointStyle: true, font: { size: 11 } } },
          tooltip: Object.assign(tip(t), {
            callbacks: { label: function (c) { return c.dataset.label + ': ' + num(c.parsed.y) + ' ' + unitLabel(); } }
          })
        },
        scales: {
          x: { grid: { color: t.grid, drawTicks: false }, border: { color: t.border }, ticks: { color: t.muted, font: { size: 10 } } },
          y: { grid: { color: t.grid }, border: { display: false }, ticks: { color: t.muted, font: { size: 10 }, callback: function (v) { return num(v); } } }
        }
      }
    });

    $('typeBadge').textContent = types.length + ' نوع';

    $('typeTable').innerHTML =
      '<thead><tr><th>النوع</th><th class="num">' + (isVal ? 'القيمة' : 'الكمية') + '</th><th class="num">الكمية</th><th class="num">عدد الحركات</th><th>النسبة</th></tr></thead><tbody>' +
      types.map(function (ty) {
        return '<tr><td><span style="display:inline-block;width:9px;height:9px;border-radius:50%;background:' + typeColor(ty.name) + ';margin-inline-end:7px"></span>' + esc(ty.name) + '</td>' +
          '<td class="num">' + num(ty.v) + '</td><td class="num">' + numQ(ty.q) + '</td><td class="num">' + num(ty.n) + '</td>' +
          '<td class="bar-cell"><div class="bar" style="width:' + Math.max(3, ty.v / total * 100) + '%"></div></td></tr>';
      }).join('') + '</tbody>';

    destroyChart('typeShare');
    state.charts.typeShare = new Chart($('typeShare'), {
      type: 'doughnut',
      data: {
        labels: types.map(function (ty) { return ty.name; }),
        datasets: [{
          data: types.map(function (ty) { return ty.v; }),
          backgroundColor: types.map(function (ty) { return typeColor(ty.name); }),
          borderColor: state.theme === 'light' ? '#ffffff' : '#131020',
          borderWidth: 3
        }]
      },
      options: {
        responsive: true, maintainAspectRatio: false, cutout: '62%', animation: anim(),
        plugins: {
          legend: { position: 'bottom', rtl: true, labels: { color: t.text, boxWidth: 9, boxHeight: 9, usePointStyle: true, padding: 10, font: { size: 11 } } },
          tooltip: Object.assign(tip(t), {
            callbacks: {
              label: function (c) {
                var tot = c.dataset.data.reduce(function (sum, v) { return sum + v; }, 0);
                return c.label + ': ' + num(c.parsed) + ' (' + nf1.format(tot ? c.parsed / tot * 100 : 0) + '%)';
              }
            }
          })
        }
      }
    });
  }

  /* ================= exports ================= */
  function loadScript(src) {
    return new Promise(function (res, rej) {
      var s = document.createElement('script');
      s.src = src;
      s.onload = function () { res(); };
      s.onerror = function () { rej(new Error('تعذر تحميل ' + src)); };
      document.head.appendChild(s);
    });
  }

  function download(blobUrl, name) {
    var a = document.createElement('a');
    a.href = blobUrl;
    a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { document.body.removeChild(a); }, 500);
  }

  function stamp() {
    var d = new Date();
    return ymd(d) + '_' + pad(d.getHours()) + pad(d.getMinutes());
  }

  function exportExcel() {
    var a = state.agg, rows = state.filtered;
    var wb = XLSX.utils.book_new();
    var isVal = state.measure === 'value';
    var mLabel = measureLabel();

    var summary = [
      [docTitle(), ''],
      ['المصدر', state.isDemo ? 'بيانات تجريبية' : state.fileName],
      ['الفترة', ($('fFrom').value || 'البداية') + ' إلى ' + ($('fTo').value || 'النهاية')],
      ['العملة', isVal ? state.currency : 'كمية'],
      ['', ''],
      ['إجمالي ' + mLabel, a.total],
      ['عدد الأسطر', rows.length],
      ['عدد الأصناف', a.items.size],
      [showCust() ? 'عدد ' + custPDef() : 'عدد المخازن', showCust() ? a.cust.size : a.whs.size],
      ['إجمالي الكمية', a.qty],
      [isVal ? 'متوسط قيمة الطلب' : 'متوسط الكمية للسطر', a.avg],
      ['التكلفة', a.hasCost ? a.cost : 'لا يوجد عمود تكلفة'],
      ['الهامش %', a.hasCost ? a.margin : '—']
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(summary), 'الملخص');

    var monthly = [['الشهر', mLabel, 'الكمية', 'عدد الأسطر']].concat(
      monthlyArr(a.monthly).map(function (m) { return [m.label, m.v, m.q, m.n]; }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(monthly), 'الشهور');

    if (state.hasWarehouses) {
      var whs = [['المخزن', mLabel, 'الكمية', 'عدد الأسطر']].concat(
        mapToArr(a.byWarehouse).sort(function (x, y) { return y.v - x.v; }).map(function (c) { return [c.name, c.v, c.q, c.n]; }));
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(whs), 'المخازن');
    }

    if (state.hasTypes) {
      var tmap = new Map();
      rows.forEach(function (r) {
        var k = r.t || TYPE_OTHER;
        var b = tmap.get(k) || { v: 0, q: 0, n: 0 };
        b.v += r.v; b.q += r.q; b.n++;
        tmap.set(k, b);
      });
      var trows = [['نوع الحركة', mLabel, 'الكمية', 'عدد الحركات']];
      tmap.forEach(function (b, k) { trows.push([k, b.v, b.q, b.n]); });
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(trows), 'الأنواع');
    }

    var cats = [['الفئة', mLabel, 'الكمية']].concat(
      mapToArr(a.byCategory).sort(function (x, y) { return y.v - x.v; }).map(function (c) { return [c.name, c.v, c.q]; }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(cats), 'الفئات');

    var items = [['الصنف', 'الكمية', mLabel]].concat(
      mapToArr(a.byItem).sort(function (x, y) { return y.v - x.v; }).map(function (c) { return [c.name, c.q, c.v]; }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(items), 'الأصناف');

    if (showCust()) {
      var custs = [[custN(), mLabel, 'الكمية', 'عدد الأسطر', isRecSec() ? 'أول توريد' : 'أول شراء']].concat(
        mapToArr(a.byCustomer).sort(function (x, y) { return y.v - x.v; }).map(function (c) {
          var f1 = state.custFirst.get(c.name);
          return [c.name, c.v, c.q, c.n, f1 ? ymd(f1) : ''];
        }));
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(custs), custPluralT());
    }

    var hasCost = rows.some(function (r) { return r.cost != null; });
    var head = ['التاريخ'];
    if (state.hasWarehouses) head.push('المخزن');
    if (showCust()) head.push(custN());
    if (state.hasTypes) head.push('نوع الحركة');
    head = head.concat(['الفئة', 'الصنف', 'الكمية']);
    if (isVal) head.push('القيمة');
    if (hasCost) head.push('التكلفة');
    var detail = [head].concat(rows.map(function (r) {
      var line = [r.d ? ymd(r.d) : ''];
      if (state.hasWarehouses) line.push(r.w || '');
      if (showCust()) line.push(r.c || '');
      if (state.hasTypes) line.push(r.t || '');
      line = line.concat([r.cat || '', r.i, r.q]);
      if (isVal) line.push(r.v);
      if (hasCost) line.push(r.cost == null ? '' : r.cost);
      return line;
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(detail), 'التفاصيل');

    XLSX.writeFile(wb, 'sales-analysis-' + stamp() + '.xlsx');
    toast('تم تنزيل ملف الإكسل');
  }

  function exportImage() {
    var btn = $('btnImg');
    var old = btn.textContent;
    btn.disabled = true;
    btn.textContent = '…';
    var panel = document.querySelector('.panel-tab.active');
    var run = function () {
      document.body.classList.add('capturing');
      html2canvas(panel, {
        backgroundColor: state.theme === 'light' ? '#ffffff' : '#08070d',
        scale: 2, useCORS: true, logging: false,
        windowWidth: Math.max(panel.scrollWidth, 1100)
      }).then(function (canvas) {
        canvas.toBlob(function (blob) {
          var url = URL.createObjectURL(blob);
          download(url, 'sales-' + state.tab + '-' + stamp() + '.png');
          setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
          document.body.classList.remove('capturing');
          btn.disabled = false; btn.textContent = old;
          toast('تم تنزيل الصورة');
        }, 'image/png');
      }).catch(function () {
        document.body.classList.remove('capturing');
        btn.disabled = false; btn.textContent = old;
        toast('تعذر إنشاء الصورة، جرّب مرة تانية');
      });
    };
    if (window.html2canvas) run();
    else loadScript('html2canvas.min.js').then(run).catch(function () {
      btn.disabled = false; btn.textContent = old;
      toast('تعذر تحميل أداة الصورة');
    });
  }

  function fillPdfCover() {
    var p = period();
    $('pdfCoverSub').textContent = $('sourceLine').textContent + (p ? '  ·  من ' + dmy(p.from) + ' إلى ' + dmy(p.to) : '');
    var dimL = showCust() ? custN() : 'مخزن';
    var dimN = showCust() ? state.agg.cust.size : state.agg.whs.size;
    $('pdfCoverKpis').innerHTML = [
      [totalLabel(), num(state.agg.total) + ' ' + unitLabel()],
      ['عدد الحركات', num(state.filtered.length)],
      ['عدد ' + (showCust() ? custP() : 'المخازن'), num(dimN) + ' ' + dimL],
      ['عدد الأصناف', num(state.agg.items.size)]
    ].map(function (k) {
      return '<div class="pdc-kpi"><div class="pdc-label">' + k[0] + '</div><div class="pdc-val">' + k[1] + '</div></div>';
    }).join('');
    $('pdfCoverFoot').textContent = 'أُنشئ في ' + dmy(new Date()) + ' · خالد بورتال';
  }

  function exportPDFDeck() {
    var btn = $('btnPdf');
    var old = btn.textContent;
    btn.disabled = true;
    btn.textContent = '…';
    var restore = function () {
      document.body.classList.remove('print-mode');
      document.body.style.width = '';
      var pc = $('printCss');
      if (pc) pc.setAttribute('media', 'print');
      state.theme = 'dark';
      state.pageSize = 25;
      state.page = 1;
      if (state.rows.length) renderAll();
      btn.disabled = false;
      btn.textContent = old;
    };
    var fail = function (msg) { restore(); toast(msg || 'تعذر إنشاء ملف PDF'); };
    var go = function () {
      try {
        var jsPDFCtor = (window.jspdf && window.jspdf.jsPDF) || window.jsPDF;
        if (!jsPDFCtor) { fail('تعذر تحميل أداة PDF'); return; }
        var pdf = new jsPDFCtor({ orientation: 'portrait', unit: 'mm', format: 'a4' });
        var pw = pdf.internal.pageSize.getWidth();
        var ph = pdf.internal.pageSize.getHeight();

        document.body.style.width = '794px';
        document.body.classList.add('print-mode');
        state.theme = 'light';
        state.pageSize = 30;
        state.page = 1;
        if (window.Chart) window.Chart.defaults.animation = false;
        var pc = $('printCss');
        if (pc) pc.setAttribute('media', 'all');
        renderAll();
        renderEveryTab();

        var fontsReady = (document.fonts && document.fonts.load)
          ? Promise.all([
              document.fonts.load('400 16px "Noto Arabic"'),
              document.fonts.load('600 16px "Noto Arabic"'),
              document.fonts.load('700 16px "Noto Arabic"')
            ]).then(function () { return document.fonts.ready; })
          : Promise.resolve();

        var shots = [];
        var chain = fontsReady.then(function () { return new Promise(function (r) { setTimeout(r, 700); }); });

        var grab = function (el) {
          return html2canvas(el, { backgroundColor: '#ffffff', scale: 1.55, logging: false, useCORS: true });
        };

        chain = chain.then(function () { return grab($('dashboard').querySelector('.print-cover')); }).then(function (c) {
          shots.push(c);
        });

        sectionTabs().forEach(function (name) {
          chain = chain.then(function () {
            var p = document.getElementById('tab-' + name);
            if (p) p.setAttribute('data-print', '1');
            return new Promise(function (r) { setTimeout(r, 120); });
          }).then(function () {
            return grab(document.getElementById('tab-' + name));
          }).then(function (c) { shots.push(c); });
        });

        chain.then(function () {
          shots.forEach(function (canvas, i) {
            if (i > 0) pdf.addPage();
            var imgW = pw, imgH = ph;
            var ratio = canvas.height / canvas.width;
            if (ratio > ph / pw) { imgH = ph; imgW = ph / ratio; } else { imgW = pw; imgH = pw * ratio; }
            pdf.addImage(canvas.toDataURL('image/jpeg', 0.9), 'JPEG', (pw - imgW) / 2, (ph - imgH) / 2, imgW, imgH);
          });
          if ((new URLSearchParams(location.search)).get('pdftest') === '1') {
            var d = document.createElement('div');
            d.id = 'pdfout';
            d.textContent = pdf.output('datauristring');
            document.body.appendChild(d);
            restore();
          } else {
            pdf.save('movement-deck-' + stamp() + '.pdf');
            toast('تم تنزيل ملف PDF (' + shots.length + ' صفحة)');
            restore();
          }
        }).catch(function (e) { fail('تعذر إنشاء ملف PDF'); });
      } catch (e) { fail('تعذر إنشاء ملف PDF'); }
    };
    var need = [];
    if (!window.html2canvas) need.push(loadScript('html2canvas.min.js'));
    if (!window.jspdf) need.push(loadScript('jspdf.umd.min.js'));
    Promise.all(need).then(go).catch(function () { fail('تعذر تحميل أدوات PDF'); });
  }

  function renderEveryTab() {
    sectionTabs().forEach(function (n) { renderTab(n); });
  }

  function printPDF() {
    state.theme = 'light';
    state.pageSize = 30;
    state.page = 1;
    document.body.classList.add('print-mode');
    renderAll();
    renderEveryTab();
    toast('من نافذة الطباعة اختار «حفظ كـ PDF» — كل تاب في صفحة كاملة');
    setTimeout(function () { window.print(); }, 400);
  }

  function endPrint() {
    if (!state.printPreview) {
      state.theme = 'dark';
      state.pageSize = 25;
      state.page = 1;
      document.body.classList.remove('print-mode');
      if (state.rows.length) { renderAll(); }
    }
  }
  window.addEventListener('afterprint', endPrint);
  window.addEventListener('beforeprint', function () {
    if (!document.body.classList.contains('print-mode')) {
      state.theme = 'light';
      document.body.classList.add('print-mode');
      renderAll();
      renderEveryTab();
    }
  });

  /* ================= PowerPoint ================= */
  var DECK = { BG: '0B0912', CARD: '171325', TXT: 'F4F1FF', MUT: 'A49CC0', ACC: '8B5CF6', ACC2: 'C084FC', LINE: '2A2340', F: 'Segoe UI', HEAD: '221A38' };

  function exportPPTX() {
    var btn = $('btnPptx');
    var old = btn.textContent;
    btn.disabled = true;
    btn.textContent = '…';
    var done = function (msg) {
      btn.disabled = false;
      btn.textContent = old;
      if (msg) toast(msg);
    };
    var go = function () {
      try {
        var pptx = new PptxGenJS();
        pptx.layout = 'LAYOUT_16x9';
        pptx.author = 'Khaled Portal';
        pptx.company = 'Khaled Portal';
        pptx.title = docTitle();
        buildDeck(pptx);
        pptx.writeFile({ fileName: 'sales-analysis-' + stamp() + '.pptx' }).then(function () {
          done('تم تنزيل ملف PowerPoint');
        }).catch(function () { done('تعذر إنشاء ملف PowerPoint'); });
      } catch (e) {
        done('تعذر إنشاء ملف PowerPoint');
      }
    };
    if (window.PptxGenJS) go();
    else loadScript('pptxgen.bundle.js').then(go).catch(function () { done('تعذر تحميل أداة PowerPoint'); });
  }

  function buildDeck(pptx) {
    var D = DECK, F = D.F;
    var a = state.agg;
    var isVal = state.measure === 'value';
    var unit = unitLabel();
    var mLabel = measureLabel();
    var p = period();
    var monthly = monthlyArr(a.monthly);
    var srcLabel = state.isDemo ? 'بيانات تجريبية' : state.fileName;
    var rangeTxt = p ? ('من ' + dmy(p.from) + ' إلى ' + dmy(p.to)) : '';
    var tOpt = {
      border: { type: 'solid', color: D.LINE, pt: 0.5 },
      color: D.TXT, fontFace: F, fontSize: 9, align: 'right', valign: 'middle',
      fill: { color: D.CARD }, rowH: 0.28, margin: 0.03, rtlMode: true
    };
    var hOpt = { bold: true, color: 'D9CCFF', fill: { color: D.HEAD }, fontSize: 9.5 };

    function slide(title, sub) {
      var s = pptx.addSlide();
      s.background = { color: D.BG };
      s.addShape(pptx.ShapeType.rect, { x: 9.86, y: 0, w: 0.14, h: 5.63, fill: { color: D.ACC }, line: { color: D.ACC } });
      if (title) s.addText(title, { x: 0.4, y: 0.22, w: 9.1, h: 0.45, fontSize: 21, bold: true, color: D.TXT, align: 'right', rtlMode: true, fontFace: F });
      if (sub) s.addText(sub, { x: 0.4, y: 0.68, w: 9.1, h: 0.28, fontSize: 10, color: D.MUT, align: 'right', rtlMode: true, fontFace: F });
      return s;
    }
    function card(s, x, y, w, h) {
      s.addShape(pptx.ShapeType.roundRect, { x: x, y: y, w: w, h: h, fill: { color: D.CARD }, line: { color: D.LINE, width: 1 }, rectRadius: 0.05 });
    }
    function tableRows(head, data, title) {
      var rows = [];
      if (title) rows.push([{ text: title, options: { bold: true, color: D.ACC2, fill: { color: D.HEAD }, fontSize: 10, colspan: head.length } }]);
      rows.push(head.map(function (h) { return { text: h, options: hOpt }; }));
      data.forEach(function (r) { rows.push(r.map(function (c) { return { text: String(c), options: {} }; })); });
      return rows;
    }

    /* 1 — cover */
    var s1 = slide();
    s1.addText('تحليل حركة المخازن', { x: 0.5, y: 1.45, w: 8.9, h: 0.85, fontSize: 40, bold: true, color: D.TXT, align: 'right', rtlMode: true, fontFace: F });
    s1.addText(srcLabel + (rangeTxt ? '  ·  ' + rangeTxt : ''), { x: 0.5, y: 2.32, w: 8.9, h: 0.4, fontSize: 13, color: D.MUT, align: 'right', rtlMode: true, fontFace: F });
    s1.addText(num(a.total) + ' ' + unit, { x: 0.5, y: 3.0, w: 8.9, h: 0.95, fontSize: 44, bold: true, color: D.ACC2, align: 'right', rtlMode: true, fontFace: F });
    s1.addText(totalLabel() + ' في الفترة المختارة', { x: 0.5, y: 3.9, w: 8.9, h: 0.35, fontSize: 12, color: D.MUT, align: 'right', rtlMode: true, fontFace: F });
    s1.addText('خالد بورتال · ' + dmy(new Date()), { x: 0.5, y: 5.0, w: 8.9, h: 0.3, fontSize: 10, color: D.MUT, align: 'right', rtlMode: true, fontFace: F });

    /* 2 — overview */
    var s2 = slide('نظرة عامة', srcLabel + (rangeTxt ? '  ·  ' + rangeTxt : ''));
    var kpis = [
      [isVal ? ('إجمالي ' + measureLabel()) : 'إجمالي الكمية', num(a.total), unit],
      [showCust() ? 'عدد ' + custPDef() : 'عدد المخازن', num(showCust() ? a.cust.size : a.whs.size), ''],
      ['عدد الأصناف', num(a.items.size), ''],
      [isVal ? 'متوسط قيمة الطلب' : 'متوسط الكمية للسطر', num(a.avg), unit],
      ['الهامش', a.hasCost ? pctf(a.margin) : '—', a.hasCost ? '' : 'محتاج عمود تكلفة']
    ];
    var cw = 1.72, gap = 0.08, x0 = 9.86 - 0.14 - (cw * 5 + gap * 4);
    kpis.forEach(function (k, i) {
      var x = x0 + (4 - i) * (cw + gap);
      card(s2, x, 1.05, cw, 1.2);
      s2.addText(k[0], { x: x + 0.08, y: 1.14, w: cw - 0.16, h: 0.28, fontSize: 9.5, color: D.MUT, align: 'right', rtlMode: true, fontFace: F });
      s2.addText(k[1], { x: x + 0.08, y: 1.44, w: cw - 0.16, h: 0.45, fontSize: 17, bold: true, color: i === 0 ? D.ACC2 : D.TXT, align: 'right', rtlMode: true, fontFace: F });
      s2.addText(k[2], { x: x + 0.08, y: 1.92, w: cw - 0.16, h: 0.26, fontSize: 8.5, color: D.MUT, align: 'right', rtlMode: true, fontFace: F });
    });
    if (monthly.length) {
      s2.addChart(pptx.ChartType.line,
        [{ name: mLabel, labels: monthly.map(function (m) { return m.label; }), values: monthly.map(function (m) { return Math.round(m.v); }) }],
        {
          x: 0.4, y: 2.45, w: 9.2, h: 2.95,
          chartColors: [D.ACC], lineSize: 2, lineDataSymbol: 'circle', lineDataSymbolSize: 5,
          showLegend: false, catAxisLabelColor: D.MUT, valAxisLabelColor: D.MUT,
          catAxisLabelFontSize: 8, valAxisLabelFontSize: 8,
          valGridLine: { color: '2A2340', style: 'dash', size: 1 }, catGridLine: { style: 'none' }
        });
    }

    /* 3 — monthly */
    var s3 = slide('الحركة الشهرية', rangeTxt);
    if (monthly.length) {
      s3.addChart(pptx.ChartType.line,
        [{ name: mLabel, labels: monthly.map(function (m) { return m.label; }), values: monthly.map(function (m) { return Math.round(m.v); }) }],
        {
          x: 0.4, y: 1.0, w: 5.4, h: 4.2,
          chartColors: [D.ACC], lineSize: 2, lineDataSymbol: 'circle', lineDataSymbolSize: 4,
          showLegend: false, catAxisLabelColor: D.MUT, valAxisLabelColor: D.MUT,
          catAxisLabelFontSize: 8, valAxisLabelFontSize: 8,
          valGridLine: { color: '2A2340', style: 'dash', size: 1 }, catGridLine: { style: 'none' }
        });
    }
    var prev = null;
    if (p) {
      var f = state.filter;
      prev = aggregate(state.rows.filter(function (r) {
        if (!r.d) return false;
        var t = r.d.getTime();
        if (t < p.prevFrom.getTime() || t > p.prevTo.getTime()) return false;
        if (f.warehouse && r.w !== f.warehouse) return false;
        if (f.customer && r.c !== f.customer) return false;
        if (f.category && (r.cat || r.i) !== f.category) return false;
        return true;
      }));
    }
    var cmpRows = [
      [isVal ? ('إجمالي ' + measureLabel()) : 'إجمالي الكمية', num(a.total), prev ? num(prev.total) : '—'],
      ['الكمية', numQ(a.qty), prev ? numQ(prev.qty) : '—'],
      ['عدد الأسطر', num(state.filtered.length), prev ? num(state.rows.length) : '—'],
      ['متوسط السطر', num(a.avg), prev ? num(prev.avg) : '—']
    ];
    s3.addTable(tableRows(['المؤشر', 'الفترة', 'السابقة'], cmpRows, 'مقارنة بالفترة السابقة'),
      Object.assign({}, tOpt, { x: 6.0, y: 1.0, w: 3.6, colW: [1.7, 0.95, 0.95] }));

    /* 4 — warehouses */
    if (state.hasWarehouses) {
      var s4 = slide('المخازن', rangeTxt);
      var whs = mapToArr(a.byWarehouse).sort(function (x, y) { return y.v - x.v; });
      if (whs.length) {
        s4.addChart(pptx.ChartType.bar,
          [{ name: mLabel, labels: whs.slice(0, 10).map(function (c) { return c.name; }), values: whs.slice(0, 10).map(function (c) { return Math.round(state.measure === 'value' ? c.v : c.q); }) }],
          {
            x: 0.4, y: 1.0, w: 5.4, h: 4.2, barDir: 'bar',
            chartColors: [D.ACC], showLegend: false, showValue: true, dataLabelColor: D.MUT, dataLabelFontSize: 8,
            catAxisLabelColor: D.TXT, valAxisLabelColor: D.MUT, catAxisLabelFontSize: 8, valAxisLabelFontSize: 8,
            valGridLine: { color: '2A2340', style: 'dash', size: 1 }, catGridLine: { style: 'none' }
          });
      }
      s4.addTable(tableRows(['المخزن', mLabel, 'الكمية', 'الأسطر'],
        whs.map(function (c) { return [c.name, num(c.v), numQ(c.q), num(c.n)]; }), 'جدول المخازن'),
        Object.assign({}, tOpt, { x: 6.0, y: 1.0, w: 3.6, colW: [1.6, 0.9, 0.7, 0.5] }));
    }

    /* 5 — categories */
    var s5 = slide('الفئات', rangeTxt);
    var cats = mapToArr(a.byCategory).sort(function (x, y) { return y.v - x.v; });
    if (cats.length) {
      s5.addChart(pptx.ChartType.doughnut,
        [{ name: mLabel, labels: cats.slice(0, 8).map(function (c) { return c.name; }), values: cats.slice(0, 8).map(function (c) { return Math.round(state.measure === 'value' ? c.v : c.q); }) }],
        {
          x: 0.4, y: 1.0, w: 5.2, h: 4.2,
          chartColors: ['8B5CF6', 'C084FC', '6D28D9', 'A78BFA', '7C3AED', 'D8B4FE', '5B21B6', '9333EA'],
          showLegend: true, legendPos: 'b', legendColor: D.TXT, legendFontSize: 8, showPercent: true, dataLabelColor: 'FFFFFF', dataLabelFontSize: 8
        });
    }
    s5.addTable(tableRows(['الفئة', mLabel, 'الكمية'],
      cats.map(function (c) { return [c.name, num(c.v), numQ(c.q)]; }), 'جدول الفئات'),
      Object.assign({}, tOpt, { x: 5.8, y: 1.0, w: 3.8, colW: [1.9, 1.1, 0.8] }));

    /* 6 — items */
    var s6 = slide('الأصناف', rangeTxt);
    var items = mapToArr(a.byItem).sort(function (x, y) { return y.v - x.v; });
    s6.addTable(tableRows(['#', 'الصنف', 'الكمية', mLabel],
      items.slice(0, 12).map(function (c, i) { return [i + 1, c.name, numQ(c.q), num(c.v)]; }), 'أعلى ١٢ صنف'),
      Object.assign({}, tOpt, { x: 5.0, y: 1.0, w: 4.6, colW: [0.35, 2.15, 0.9, 1.2] }));
    s6.addTable(tableRows(['الصنف', 'الكمية', mLabel],
      items.slice(12, 34).map(function (c) { return [c.name, numQ(c.q), num(c.v)]; }), 'بقية الأصناف'),
      Object.assign({}, tOpt, { x: 0.35, y: 1.0, w: 4.5, colW: [2.4, 0.9, 1.2], autoPage: false }));

    /* 7 — customers */
    if (showCust()) {
      var s7 = slide(custPluralT(), rangeTxt);
      var custs = mapToArr(a.byCustomer).sort(function (x, y) { return y.v - x.v; });
      if (custs.length) {
        s7.addChart(pptx.ChartType.bar,
          [{ name: mLabel, labels: custs.slice(0, 10).map(function (c) { return c.name; }), values: custs.slice(0, 10).map(function (c) { return Math.round(state.measure === 'value' ? c.v : c.q); }) }],
          {
            x: 0.4, y: 1.0, w: 5.4, h: 4.2, barDir: 'bar',
            chartColors: [D.ACC], showLegend: false, showValue: true, dataLabelColor: D.MUT, dataLabelFontSize: 8,
            catAxisLabelColor: D.TXT, valAxisLabelColor: D.MUT, catAxisLabelFontSize: 8, valAxisLabelFontSize: 8,
            valGridLine: { color: '2A2340', style: 'dash', size: 1 }, catGridLine: { style: 'none' }
          });
      }
      s7.addTable(tableRows([custN(), mLabel, 'الكمية', 'الأسطر'],
        custs.slice(0, 12).map(function (c) { return [c.name, num(c.v), numQ(c.q), num(c.n)]; }), 'أعلى ' + custP()),
        Object.assign({}, tOpt, { x: 6.0, y: 1.0, w: 3.6, colW: [1.6, 0.9, 0.65, 0.45] }));
    }

    /* 8 — details */
    var s8 = slide('التفاصيل', num(state.filtered.length) + ' صف بعد الفلاتر · أول 40 صف (الكل في ملف الإكسل)');
    var hasCost = state.filtered.some(function (r) { return r.cost != null; });
    var dh = ['التاريخ'];
    if (state.hasWarehouses) dh.push('المخزن');
    if (showCust()) dh.push(custN());
    dh = dh.concat(['الفئة', 'الصنف', 'الكمية']);
    if (isVal) dh.push('القيمة');
    if (hasCost) dh.push('التكلفة');
    var dRows = state.filtered.slice(0, 40).map(function (r) {
      var line = [r.d ? dmy(r.d) : '—'];
      if (state.hasWarehouses) line.push(r.w || '—');
      if (showCust()) line.push(r.c || '—');
      line = line.concat([r.cat || '—', r.i, numQ(r.q)]);
      if (isVal) line.push(num(r.v));
      if (hasCost) line.push(r.cost == null ? '—' : num(r.cost));
      return line;
    });
    s8.addTable(tableRows(dh, dRows, 'تفاصيل العمليات'),
      Object.assign({}, tOpt, { x: 0.35, y: 1.0, w: 9.3, fontSize: 7.5, rowH: 0.19, autoPage: true, autoPageRepeatHeader: true }));
  }

  /* ================= demo data ================= */
  function seeded(seed) {
    var s = seed % 2147483647;
    if (s <= 0) s += 2147483646;
    return function () { s = (s * 16807) % 2147483647; return (s - 1) / 2147483646; };
  }

  var DEMO_ITEMS = [
    { name: 'كرواسون بالشوكولاتة 60 غم', cat: 'كرواسون', price: 24000 },
    { name: 'كرواسون بالجبنة 60 غم', cat: 'كرواسون', price: 23500 },
    { name: 'سويس رول فراولة 200 غم', cat: 'كيك', price: 18500 },
    { name: 'كيك برتقال 30 غم', cat: 'كيك', price: 16500 },
    { name: 'كيك شوكولاتة 30 غم', cat: 'كيك', price: 17000 },
    { name: 'نودلز دجاج 70 غم', cat: 'نودلز', price: 15000 },
    { name: 'نودلز خضار 70 غم', cat: 'نودلز', price: 14800 },
    { name: 'بسكويت ريو شوكولاتة', cat: 'بسكويت محشي وريو', price: 21000 },
    { name: 'بسكويت محشي تمر', cat: 'بسكويت محشي وريو', price: 20500 },
    { name: 'تمرية بالسمسم', cat: 'تمرية', price: 26000 },
    { name: 'تمرية عادية', cat: 'تمرية', price: 24500 },
    { name: 'شعرية 400 غم', cat: 'شعريه', price: 12500 },
    { name: 'سباجيتي 400 غم', cat: 'باستا', price: 14000 },
    { name: 'معكرونة بينيه 400 غم', cat: 'باستا', price: 14200 },
    { name: 'معكرونة حلزوني 400 غم', cat: 'باستا', price: 14300 }
  ];

  var DEMO_CUSTOMERS = [
    'سوبر ماركت النخيل', 'أسواق بغداد', 'ماركت الرشيد', 'هايبر ديالى',
    'مركز الجملة الكرادة', 'أسواق الزيونة', 'ماركت المنصور', 'توزيع كركوك',
    'سوبر ماركت دجلة', 'ماركت الأمل', 'بقالة الأمانة', 'أسواق الحلة'
  ];

  var DEMO_WAREHOUSES = ['مخبز الإنتاج', 'مخزن الكرواسون', 'مخزن الباستا', 'المخازن الرئيسية'];
  var DEMO_SUPPLIERS = ['شركة النخيل للتوريدات', 'مطاحن الرافدين', 'مورد التغليف الحديث', 'الشركة العراقية للسكر', 'استيراد الشام', 'مخازن الأنبار للتجارة', 'شركة دجلة للزيوت'];

  function demoRows() {
    var rnd = seeded(20261221);
    var rows = [];
    var YEARS = [2024, 2025, 2026];
    for (var yi = 0; yi < YEARS.length; yi++) {
      var yr = YEARS[yi];
      for (var m = 0; m < 12; m++) {
        var base = (26 + yi * 11) + m * 2.2;
        for (var j = 0; j < 18; j++) {
          var it = DEMO_ITEMS[Math.floor(rnd() * DEMO_ITEMS.length)];
          var ci = Math.floor(rnd() * DEMO_CUSTOMERS.length);
          var cu = DEMO_CUSTOMERS[ci];
          var wh = DEMO_WAREHOUSES[Math.floor(rnd() * DEMO_WAREHOUSES.length)];
          var day = 1 + Math.floor(rnd() * 27);
          var tr = rnd();
          var typ = tr < 0.58 ? TYPE_SALES : (tr < 0.84 ? TYPE_TRANSFER : TYPE_RECEIPT);
          var value = (base * (0.75 + rnd() * 0.6)) * 1000000 / 18 * (it.price / 19000);
          var qty = Math.max(4, Math.round(value / it.price));
          var w2 = null;
          if (typ === TYPE_TRANSFER) {
            var alt = DEMO_WAREHOUSES.filter(function (x) { return x !== wh; });
            w2 = alt[Math.floor(rnd() * alt.length)];
          }
          var supName = typ === TYPE_RECEIPT ? DEMO_SUPPLIERS[Math.floor(rnd() * DEMO_SUPPLIERS.length)] : null;
          rows.push({
            d: new Date(yr, m, day),
            c: typ === TYPE_SALES ? cu : supName,
            w2: w2,
            ch: typ === TYPE_SALES ? (ci < 8 ? CH_OBUR : CH_DIRECT) : null,
            ic: 'FG' + (3001 + DEMO_ITEMS.indexOf(it)),
            w: wh,
            i: it.name,
            cat: it.cat,
            t: typ,
            q: qty,
            v: Math.round(qty * it.price),
            cost: null
          });
        }
      }
    }
    return rows;
  }

  function startDemo() {
    var dr = demoRows();
    showDashboard(dr, {
      label: 'بيانات تجريبية · ' + num(dr.length) + ' صف · ٣ أقسام (مبيعات / تحويل داخلي / استلامات)',
      demo: true, measure: 'value'
    });
  }

  /* ================= init ================= */
  function buildFromMap() {
    var err = $('mapError');
    err.hidden = true;
    if (state.mapping.value == null && state.mapping.qty == null) {
      err.textContent = 'لازم تحدد عمود القيمة أو عمود الكمية.';
      err.hidden = false;
      return;
    }
    var res = buildRows(state.mapping, state.aoa, state.headerIdx);
    if (!res.rows.length) {
      err.textContent = 'مفيش صفوف صالحة — اتأكد إن عمود القيمة أو الكمية فيه أرقام.';
      err.hidden = false;
      return;
    }
    var label = state.fileName + ' · ' + state.sheetName;
    if (res.skipped) label += ' · تجاهلنا ' + num(res.skipped) + ' صف بدون قيمة';
    showDashboard(res.rows, {
      label: label,
      demo: false,
      measure: state.mapping.value != null ? 'value' : 'qty'
    });
  }

  function init() {
    var dz = $('dropZone');
    var fi = $('fileInput');

    dz.addEventListener('click', function (e) {
      if (e.target.closest && e.target.closest('#btnPick')) return;
      fi.click();
    });
    $('btnPick').addEventListener('click', function (e) { e.stopPropagation(); fi.click(); });
    fi.addEventListener('change', function (e) {
      var f = e.target.files && e.target.files[0];
      if (f) readFile(f);
      fi.value = '';
    });
    ['dragenter', 'dragover'].forEach(function (ev) {
      dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.add('drag'); });
    });
    ['dragleave', 'dragend'].forEach(function (ev) {
      dz.addEventListener(ev, function () { dz.classList.remove('drag'); });
    });
    dz.addEventListener('drop', function (e) {
      e.preventDefault();
      dz.classList.remove('drag');
      var f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (f) readFile(f);
    });

    $('btnDemo').addEventListener('click', startDemo);
    $('btnNewFile').addEventListener('click', function () { setScreen('upload'); });
    $('btnMapBack').addEventListener('click', function () { setScreen('upload'); });
    $('sheetSelect').addEventListener('change', function (e) {
      state.sheetName = e.target.value;
      loadSheet(state.sheetName);
    });
    $('btnBuild').addEventListener('click', buildFromMap);

    var tabBtns = document.querySelectorAll('.tab');
    for (var i = 0; i < tabBtns.length; i++) {
      tabBtns[i].addEventListener('click', function () {
        if (this.hidden) return;
        setTab(this.getAttribute('data-tab'));
      });
    }

    ['fFrom', 'fTo', 'fYear', 'fType', 'fChannel', 'fWarehouse', 'fCategory', 'fCustomer'].forEach(function (id) {
      $(id).addEventListener('change', function () {
        if (id === 'fType' && SECTIONS[this.value]) {
          setSection(this.value);
          return;
        }
        if (id === 'fType' && !this.value && state.section) {
          setSection('');
          return;
        }
        readFilters();
        renderAll();
      });
    });

    $('btnReset').addEventListener('click', function () {
      ['fFrom', 'fTo', 'fYear', 'fType', 'fChannel', 'fWarehouse', 'fCategory', 'fCustomer'].forEach(function (id) { $(id).value = ''; });
      state.page = 1;
      if (state.section) { setSection(''); return; }
      readFilters();
      renderAll();
    });

    $('currency').addEventListener('change', function (e) {
      state.currency = e.target.value;
      renderAll();
    });

    $('itemSearch').addEventListener('input', function (e) {
      state.itemSearch = e.target.value || '';
      renderItems();
    });

    $('sortValue').addEventListener('click', function () {
      state.topSort = 'value';
      $('sortValue').classList.add('active');
      $('sortQty').classList.remove('active');
      renderItems();
    });
    $('sortQty').addEventListener('click', function () {
      state.topSort = 'qty';
      $('sortQty').classList.add('active');
      $('sortValue').classList.remove('active');
      renderItems();
    });

    $('prevPage').addEventListener('click', function () {
      if (state.page > 1) { state.page--; renderDetail(); }
    });
    $('nextPage').addEventListener('click', function () {
      state.page++;
      renderDetail();
    });

    document.querySelectorAll('.sections .sec').forEach(function (b) {
      b.addEventListener('click', function () { setSection(b.getAttribute('data-sec')); });
    });
    document.querySelectorAll('#catChips .chip').forEach(function (b) {
      b.addEventListener('click', function () {
        state.catGroup = b.getAttribute('data-cat') || '';
        state.page = 1;
        renderAll();
      });
    });
    $('btnXls').addEventListener('click', exportExcel);
    $('btnImg').addEventListener('click', exportImage);
    $('btnPdf').addEventListener('click', exportPDFDeck);
    $('btnPrint').addEventListener('click', printPDF);
    $('btnPptx').addEventListener('click', exportPPTX);

    var qs = new URLSearchParams(location.search);
    if (qs.get('print') === '1') {
      state.printPreview = true;
      state.theme = 'light';
      var pc = $('printCss');
      if (pc) pc.media = 'all';
      document.body.classList.add('print-preview', 'print-mode');
    }
    startDemo();
    if (qs.get('section')) { setSection(qs.get('section')); }
    if (qs.get('year')) { $('fYear').value = qs.get('year'); readFilters(); renderAll(); }
    if (qs.get('cat')) { state.catGroup = qs.get('cat'); renderAll(); }
    if (qs.get('tab')) setTab(qs.get('tab'));
    if (qs.get('type')) {
      $('fType').value = qs.get('type');
      if (SECTIONS[qs.get('type')]) setSection(qs.get('type'));
      else { readFilters(); renderAll(); }
    }
    if (state.printPreview) {
      document.querySelectorAll('.panel-tab').forEach(function (p) { p.style.display = 'block'; });
      renderEveryTab();
    }
    if (qs.get('deck') === '1') {
      document.body.classList.add('print-mode', 'deck-single');
      var pcx = $('printCss'); if (pcx) pcx.setAttribute('media', 'all');
      var ds = document.createElement('style');
      ds.textContent = 'body.deck-single{background:#fff !important;margin:0 !important}'
        + 'body.deck-single .print-cover{justify-content:center !important}'
        + 'body.deck-single .print-cover .pc-foot{margin-top:14mm !important}'
        + 'body.deck-single .panel-tab{height:297mm !important}'
        + 'body.deck-single .print-cover{height:297mm !important}'
        + 'body.deck-single main{padding:0 !important;margin:0 !important}';
      document.head.appendChild(ds);
      document.body.style.width = '794px';
      state.theme = 'light'; state.pageSize = 30; state.page = 1;
      if (window.Chart) window.Chart.defaults.animation = false;
      renderAll(); renderEveryTab();
      var pi = parseInt(qs.get('page') || '0', 10);
      var visTabs = sectionTabs();
      visTabs.forEach(function (n) { var p = document.getElementById('tab-' + n); if (p) p.setAttribute('data-print', '1'); });
      var pages = [document.querySelector('.print-cover')].concat(visTabs.map(function (n) { return document.getElementById('tab-' + n); }));
      pages.forEach(function (el, i) {
        if (!el) return;
        var show = i === pi;
        var disp = (el.classList.contains('print-cover') ? 'flex' : 'block');
        el.style.setProperty('display', show ? disp : 'none', 'important');
      });
      var rc = document.querySelector('.print-cover');
      var r1 = rc ? rc.getBoundingClientRect() : null;
      document.title = 'DECKPAGES=' + pages.length + ' PAGE=' + pi
        + ' cover=' + (r1 ? Math.round(r1.width) + 'x' + Math.round(r1.height) + '@' + Math.round(r1.top) : 'none')
        + ' body=' + Math.round(document.body.getBoundingClientRect().height)
        + ' htmlbg=' + getComputedStyle(document.documentElement).backgroundColor
        + ' mainbg=' + getComputedStyle(document.querySelector('main') || document.body).backgroundColor;
      return;
    }
    if (qs.get('pdftest') === '1') {
      setTimeout(function () { exportPDFDeck(); }, 1200);
    }
    if (qs.get('debug') === '1') {
      setTimeout(function () {
        var out = [];
        document.querySelectorAll('body *').forEach(function (el) {
          var w = el.scrollWidth;
          if (w > 1250) out.push((el.id ? '#' + el.id : (el.className || el.tagName)) + ' w=' + w);
        });
        var d = document.createElement('div');
        d.id = 'dbg';
        d.textContent = 'DOC ' + document.documentElement.scrollWidth + ' x ' + document.documentElement.scrollHeight + ' || ' + out.slice(0, 25).join(' | ');
        document.body.appendChild(d);
      }, 1500);
    }
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
