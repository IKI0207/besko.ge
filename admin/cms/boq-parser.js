/* BESKO CMS — ხარჯთაღრიცხვის Excel ფაილის წამკითხველი (XLSX და XLS). მაკროები არ სრულდება. */
(function (root) {
  'use strict';
  var FIELDS = ['rate', 'labor', 'price', 'amount', 'qty', 'unit', 'name', 'id'];
  var PATTERNS = {
    rate: /ტარიფ|ბრიგად/i,
    labor: /შრომ|ხელფას/i,
    price: /ფასი/i,
    amount: /თანხა|ღირებულება|ჯამი|სულ/i,
    qty: /რაოდენობა|მოცულობა/i,
    unit: /ერთეული|განზ|ზომის/i,
    name: /სამუშაო|დასახელება/i,
    id: /^(id|№|n|#|ნომერი|რიგითი|კოდი)\b|^№|^id$/i
  };
  var LABELS = { id: 'ნომერი (ID)', name: 'დასახელება', qty: 'რაოდენობა', unit: 'ერთეული', price: 'ერთეულის ფასი', amount: 'თანხა', labor: 'შრომა ერთეულზე', rate: 'ბრიგადის ტარიფი' };
  var TOTAL_RE = /^\s*(სულ\s*ჯამი|ჯამი|სულ)(?=\s|:|$)/i;

  function XL() { return root.XLSX || (typeof require === 'function' ? require('xlsx') : null); }
  function range(ws) { var X = XL(); return ws['!ref'] ? X.utils.decode_range(ws['!ref']) : { s: { r: 0, c: 0 }, e: { r: -1, c: -1 } }; }
  function cell(ws, r, c) { return ws[XL().utils.encode_cell({ r: r, c: c })]; }
  function text(ws, r, c) { var x = cell(ws, r, c); if (!x || x.v === undefined || x.v === null) return ''; return String(x.v).replace(/\s+/g, ' ').trim(); }
  // რიცხვი: {v: მნიშვნელობა ან null, pending: true თუ ფორმულა დაუთვლელია, bad: true თუ ტექსტი რიცხვად ვერ იკითხება}
  function num(ws, r, c) {
    var x = cell(ws, r, c);
    if (!x) return { v: null };
    if (x.f && (x.v === undefined || x.v === null || x.v === '' || x.t === 'e' || x.t === 'z')) return { v: null, pending: true };
    if (x.f && x.v === 0) return { v: 0, zeroFormula: true };
    if (x.v === undefined || x.v === null) return { v: null };
    if (typeof x.v === 'number') return { v: isFinite(x.v) ? x.v : null };
    var s = String(x.v).replace(/\u00a0|\s/g, '');
    if (s === '' || /^[—–-]+$/.test(s)) return { v: null };
    s = s.replace(/,(\d{3})(?=\D|$)/g, '$1').replace(',', '.');
    return /^-?\d+(\.\d+)?$/.test(s) ? { v: parseFloat(s) } : { v: null, bad: true };
  }
  function classify(h) {
    for (var i = 0; i < FIELDS.length; i++) if (PATTERNS[FIELDS[i]].test(h)) return FIELDS[i];
    return null;
  }
  function analyzeSheet(ws, name) {
    var rg = range(ws), best = { row: -1, score: 0, map: {} };
    for (var r = rg.s.r; r <= Math.min(rg.e.r, rg.s.r + 40); r++) {
      var map = {}, score = 0;
      for (var c = rg.s.c; c <= rg.e.c; c++) {
        var h = text(ws, r, c); if (!h || h.length > 60) continue;
        var f = classify(h); if (f && map[f] === undefined) { map[f] = c; score++; }
      }
      if (score > best.score) best = { row: r, score: score, map: map };
    }
    var headers = [];
    if (best.row >= 0) for (var c2 = rg.s.c; c2 <= rg.e.c; c2++) headers.push({ col: c2, letter: XL().utils.encode_col(c2), title: text(ws, best.row, c2) });
    return { name: name, rowCount: rg.e.r - rg.s.r + 1, headerRow: best.score >= 2 ? best.row : -1, map: best.score >= 2 ? best.map : {}, headers: headers, merges: (ws['!merges'] || []).length };
  }
  function analyze(wb) { return { sheets: wb.SheetNames.map(function (n) { return analyzeSheet(wb.Sheets[n], n); }) }; }

  function build(wb, opt) {
    var ws = wb.Sheets[opt.workSheet], m = opt.workMap, rg = range(ws), out = { items: [], warnings: [], errors: [], fileTotal: null, fileTotalPending: false };
    ['id', 'name', 'qty', 'unit'].forEach(function (f) { if (m[f] === undefined || m[f] === null || m[f] === '') out.errors.push('სვეტი „' + LABELS[f] + '“ მითითებული არ არის'); });
    if (m.price === undefined && m.amount === undefined) out.errors.push('მიუთითეთ ერთეულის ფასის ან თანხის სვეტი');
    if (out.errors.length) return out;
    var section = null, seen = {}, totalZeroFormula = false;
    for (var r = opt.workHeaderRow + 1; r <= rg.e.r; r++) {
      var id = text(ws, r, m.id), name = text(ws, r, m.name), q = num(ws, r, m.qty), rowNo = r + 1;
      var firstText = id || name;
      if (TOTAL_RE.test(firstText) || (!id && TOTAL_RE.test(name))) {
        var tc = m.amount !== undefined ? m.amount : m.price, t = num(ws, r, tc);
        if (t.pending) { out.fileTotalPending = true; out.warnings.push('სტრიქონი ' + rowNo + ': ჯამის ფორმულა დაუთვლელია, ფაილის ჯამი უცნობია'); }
        else if (t.v !== null) { out.fileTotal = t.v; totalZeroFormula = !!t.zeroFormula; }
        continue;
      }
      if (!id && !name) continue;
      if (!id) { if (q.v === null) section = name; else out.warnings.push('სტრიქონი ' + rowNo + ': „' + name + '“ ნომრის გარეშეა და გამოტოვებულია (რესურსი ან ქვეჯამი)'); continue; }
      if (!name) { out.warnings.push('სტრიქონი ' + rowNo + ': ნომერი ' + id + ' დასახელების გარეშეა, გამოტოვებულია'); continue; }
      if (q.pending) { out.errors.push('სტრიქონი ' + rowNo + ' (' + id + '): რაოდენობის ფორმულა დაუთვლელია'); continue; }
      if (q.v === null) { if (q.bad) out.errors.push('სტრიქონი ' + rowNo + ' (' + id + '): რაოდენობა რიცხვი არ არის'); else section = name; continue; }
      var unit = text(ws, r, m.unit);
      if (!unit) { out.errors.push('სტრიქონი ' + rowNo + ' (' + id + '): ერთეული მითითებული არ არის'); continue; }
      var p = m.price !== undefined ? num(ws, r, m.price) : { v: null }, a = m.amount !== undefined ? num(ws, r, m.amount) : { v: null };
      if (a.zeroFormula && p.v && q.v) a = { v: null, pending: true };
      if (p.pending || a.pending) out.warnings.push('სტრიქონი ' + rowNo + ' (' + id + '): ფორმულა დაუთვლელია, მნიშვნელობა ნულად არ ჩაითვალა');
      var price = p.v, amount = a.v;
      if (price === null && amount !== null && q.v !== 0) price = amount / q.v;
      if (price === null && amount === null) { out.errors.push('სტრიქონი ' + rowNo + ' (' + id + '): ფასი და თანხა უცნობია'); continue; }
      if (price !== null && amount !== null && Math.abs(price * q.v - amount) > 0.01 + Math.abs(amount) * 1e-6) out.warnings.push('სტრიქონი ' + rowNo + ' (' + id + '): რაოდენობა × ფასი არ ემთხვევა თანხას');
      if (seen[id]) out.warnings.push('ნომერი ' + id + ' მეორდება (სტრიქონები ' + seen[id] + ' და ' + rowNo + ')'); else seen[id] = rowNo;
      var it = { source_no: id, section: section, name: name, unit: unit, qty: q.v, unit_price: price, amount: amount, labor_unit: null, brigade_rate: null, source_sheet: opt.workSheet, source_row: rowNo };
      if (m.labor !== undefined) it.labor_unit = num(ws, r, m.labor).v;
      if (m.rate !== undefined) it.brigade_rate = num(ws, r, m.rate).v;
      out.items.push(it);
    }
    if (opt.resSheet && wb.Sheets[opt.resSheet]) {
      var rs = wb.Sheets[opt.resSheet], rm = opt.resMap, rr = range(rs), byId = {};
      if (rm.id === undefined) out.errors.push('რესურსების ფურცელზე ნომრის სვეტი მითითებული არ არის');
      else {
        for (var r2 = opt.resHeaderRow + 1; r2 <= rr.e.r; r2++) {
          var rid = text(rs, r2, rm.id); if (!rid) continue;
          if (byId[rid]) out.warnings.push('რესურსების ფურცელი: ნომერი ' + rid + ' მეორდება, გამოყენებულია პირველი');
          else byId[rid] = { labor: rm.labor !== undefined ? num(rs, r2, rm.labor).v : null, rate: rm.rate !== undefined ? num(rs, r2, rm.rate).v : null };
        }
        out.items.forEach(function (it) {
          var x = byId[it.source_no];
          if (!x) { out.warnings.push(it.source_no + ': რესურსების ფურცელზე ვერ მოიძებნა, შრომის მონაცემი არ არის'); return; }
          if (x.labor !== null) it.labor_unit = x.labor;
          if (x.rate !== null) it.brigade_rate = x.rate;
        });
        Object.keys(byId).forEach(function (k) { if (!seen[k]) out.warnings.push('რესურსების ფურცელი: ნომერი ' + k + ' სამუშაოებში არ არის'); });
      }
    }
    var sum = 0; out.items.forEach(function (it) { sum += Math.round((it.amount !== null ? it.amount : it.qty * it.unit_price) * 100) / 100; });
    out.sumAmount = Math.round(sum * 100) / 100;
    if (totalZeroFormula && out.sumAmount !== 0) { out.fileTotal = null; out.fileTotalPending = true; out.warnings.push('ჯამის ფორმულა დაუთვლელია, ფაილის ჯამი უცნობია'); }
    out.totalMatches = out.fileTotal === null ? null : Math.abs(out.fileTotal - out.sumAmount) < 0.005;
    if (out.totalMatches === false) out.warnings.push('პოზიციების ჯამი ' + out.sumAmount + ' არ ემთხვევა ფაილის ჯამს ' + out.fileTotal);
    return out;
  }
  var api = { analyze: analyze, build: build, LABELS: LABELS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.BoqParser = api;
})(typeof window !== 'undefined' ? window : globalThis);
