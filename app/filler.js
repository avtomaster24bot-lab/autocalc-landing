/* AutoCalc Expert — заполнение Excel-шаблона дефектовочного акта (ExcelJS, в браузере). */
(function (root) {
  'use strict';

  var MARKUPS = [['База', 1.0], ['+12%', 1.12], ['+20%', 1.20], ['+32%', 1.32]];
  var FIELD_LABELS = {
    org_name: /организац|наименование\s+сто|автосервис|исполнитель\s*:?$/i,
    car_model: /марка|модель|^авто(мобиль)?\s*:?$|клиент\s*\/\s*авто/i,
    date: /^\s*дата/i,
    odometer: /одометр|пробег/i,
    gov_num: /гос\.?\s*(рег\.?)?\s*номер|гос\.?\s*№|госномер/i,
    vin: /vin|номер\s+кузова/i,
    order_num: /(номер|№)\s*(заказ|наряд|акта)|заказ[-\s]?наряд\s*№|^акт\s*№/i
  };
  // Раскладка шаблона «Автодом» из бота (на случай, если заголовки не распознаны)
  var DEFAULT_LAYOUT = {
    headerRow: 8, dataStart: 9, cols: { num: 1, work: 2, part: 6, workSum: 10, qty: 11, price: 12, partSum: 13, total: 14 },
    meta: { org_name: [5, 4], car_model: [5, 12], date: [6, 4], odometer: [6, 12], gov_num: [7, 4], vin: [7, 12] }
  };

  function colLetter(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
  function decode(addr) {
    var m = /^\$?([A-Z]+)\$?(\d+)$/.exec(addr); var c = 0;
    for (var i = 0; i < m[1].length; i++) c = c * 26 + (m[1].charCodeAt(i) - 64);
    return { col: c, row: parseInt(m[2], 10) };
  }
  function rangeOf(r) { var p = r.split(':'); var a = decode(p[0]), b = decode(p[1] || p[0]); return { top: Math.min(a.row, b.row), left: Math.min(a.col, b.col), bottom: Math.max(a.row, b.row), right: Math.max(a.col, b.col) }; }
  function rangeStr(g) { return colLetter(g.left) + g.top + ':' + colLetter(g.right) + g.bottom; }
  function clone(o) { return o == null ? o : JSON.parse(JSON.stringify(o)); }

  function cellText(v) {
    if (v == null) return '';
    if (typeof v === 'string') return v;
    if (typeof v === 'number') return String(v);
    if (v instanceof Date) return v.toLocaleDateString('ru-RU');
    if (v.richText) return v.richText.map(function (t) { return t.text; }).join('');
    if (v.text) return String(v.text);
    if (v.result != null) return cellText(v.result);
    return '';
  }

  function merges(ws) { return (ws.model.merges || []).map(rangeOf); }
  function mergeAt(ms, row, col) {
    for (var i = 0; i < ms.length; i++) { var g = ms[i]; if (row >= g.top && row <= g.bottom && col >= g.left && col <= g.right) return g; }
    return null;
  }
  function maxCol(ws) { var m = ws.columnCount || 0; merges(ws).forEach(function (g) { if (g.right > m) m = g.right; }); return Math.max(m, 14); }

  // ── Распознавание раскладки шаблона ─────────────────────────────────────
  function detectLayout(ws) {
    var mc = maxCol(ws), ms = merges(ws);
    var best = null;
    for (var r = 1; r <= Math.min(ws.rowCount, 60); r++) {
      var cols = {}, score = 0;
      for (var c = 1; c <= mc; c++) {
        var cell = ws.getRow(r).getCell(c);
        if (cell.isMerged && cell.master && cell.master.address !== cell.address) continue;
        var t = cellText(cell.value).toLowerCase().replace(/\s+/g, ' ').trim();
        if (!t) continue;
        if (/^№|п\s*\\?\/?\s*п/.test(t) && !cols.num) { cols.num = c; continue; }
        if (/сумма.*(раб|услуг)|стоимость\s+работ/.test(t)) { cols.workSum = c; score++; continue; }
        if (/сумма.*(зап|част|детал|товар|материал)/.test(t)) { cols.partSum = c; score++; continue; }
        if (/кол-?\s*во|количество/.test(t)) { cols.qty = c; score++; continue; }
        if (/цена/.test(t)) { cols.price = c; score++; continue; }
        if (/общ|итого|всего/.test(t) || (/^сумма/.test(t) && !cols.total)) { cols.total = c; score++; continue; }
        if (/(наимен|назван).*(зап|част|детал|материал)|^запчаст|^запасн|^детал/.test(t)) { cols.part = c; score += 2; continue; }
        if (/наимен|работ|услуг/.test(t) && !cols.work) { cols.work = c; score += 2; continue; }
      }
      if (cols.work && score >= 3 && (!best || score > best.score)) best = { row: r, cols: cols, score: score };
    }
    if (!best) return null;
    var layout = { headerRow: best.row, dataStart: best.row + 1, cols: best.cols, meta: {} };
    // если заголовок занимает несколько строк (объединения) — данные начинаются ниже
    var hm = mergeAt(ms, best.row, best.cols.work);
    if (hm) layout.dataStart = hm.bottom + 1;
    layout.single = !best.cols.part;
    // Поля шапки: подпись → ячейка справа
    for (var rr = 1; rr < best.row; rr++) {
      for (var cc = 1; cc <= mc; cc++) {
        var cl = ws.getRow(rr).getCell(cc);
        if (cl.isMerged && cl.master && cl.master.address !== cl.address) continue;
        var tx = cellText(cl.value).trim();
        if (!tx || tx.length > 60) continue;
        for (var k in FIELD_LABELS) {
          if (layout.meta[k] || !FIELD_LABELS[k].test(tx)) continue;
          if (k === 'org_name' && /дата|авто/i.test(tx)) continue;
          var g = mergeAt(ms, rr, cc);
          var vc = (g ? g.right : cc) + 1;
          if (vc > mc) continue;
          layout.meta[k] = [rr, vc];
          break;
        }
      }
    }
    return layout;
  }

  function findTotalRow(ws, layout) {
    for (var r = layout.dataStart; r <= Math.min(ws.rowCount, layout.dataStart + 200); r++) {
      var row = ws.getRow(r);
      for (var c = 1; c <= maxCol(ws); c++) {
        var t = cellText(row.getCell(c).value).toLowerCase();
        if (/итог|всего/.test(t)) return r;
      }
    }
    return null;
  }

  function readMeta(ws, layout) {
    var out = {};
    for (var k in layout.meta) {
      var p = layout.meta[k];
      var v = ws.getRow(p[0]).getCell(p[1]).value;
      var t = v instanceof Date ? v.toLocaleDateString('ru-RU') : cellText(v).trim();
      if (t) out[k] = t;
    }
    return out;
  }

  function analyze(wb) {
    var ws = wb.worksheets[0];
    var layout = detectLayout(ws) || clone(DEFAULT_LAYOUT);
    var totalRow = findTotalRow(ws, layout);
    return { ws: ws, layout: layout, totalRow: totalRow, meta: readMeta(ws, layout) };
  }

  // сдвиг ссылок в формулах подвала
  function shiftFormula(f, fromRow, shift) {
    return f.replace(/(\$?[A-Z]{1,3}\$?)(\d+)(?![\d(])/g, function (m, c, r) {
      r = parseInt(r, 10); return c + (r >= fromRow ? r + shift : r);
    });
  }

  function copyCell(src, dst, value) {
    dst.style = clone(src.style) || {};
    if (value !== undefined) dst.value = value;
  }

  // ── Построение листа ─────────────────────────────────────────────────────
  function buildSheet(wbOut, tpl, name, mult, meta, rows) {
    var ws = tpl.ws, L = tpl.layout, C = L.cols;
    var out = wbOut.addWorksheet(name, {
      pageSetup: clone(ws.pageSetup), properties: clone(ws.properties), views: clone(ws.views),
      headerFooter: clone(ws.headerFooter)
    });
    var mc = maxCol(ws);
    for (var c = 1; c <= mc; c++) {
      var col = ws.getColumn(c);
      if (col.width) out.getColumn(c).width = col.width;
      if (col.hidden) out.getColumn(c).hidden = true;
    }
    var ds = L.dataStart;
    var tplTotal = tpl.totalRow || (ds + 1);
    var ms = merges(ws);

    // Строки данных (одна позиция = одна строка; если колонки запчасти нет — работа и запчасть отдельными строками)
    var lines = [];
    rows.forEach(function (r) {
      var wp = Math.round((Number(r.work_price) || 0) * mult);
      var pp = Math.round((Number(r.part_price) || 0) * mult);
      var q = Number(r.part_qty) || (r.part_name ? 1 : 0);
      if (L.single) {
        if (r.work_name || wp) lines.push({ name: r.work_name || 'Работа', qty: 1, price: wp });
        if (r.part_name || pp) lines.push({ name: r.part_name || 'Запчасть', qty: q || 1, price: pp });
      } else lines.push({ work: r.work_name || '', wp: wp, part: r.part_name || '', pp: pp, q: r.part_name || pp ? (q || 1) : 0 });
    });
    var n = Math.max(lines.length, 1);
    var newTotal = ds + n;
    var shift = newTotal - tplTotal;

    // 1) шапка как есть
    for (var r = 1; r < ds; r++) {
      var sr = ws.getRow(r), dr = out.getRow(r);
      if (sr.height) dr.height = sr.height;
      if (sr.hidden) dr.hidden = true;
      for (c = 1; c <= mc; c++) copyCell(sr.getCell(c), dr.getCell(c), clone(sr.getCell(c).value));
    }
    // 2) строки данных по образцу первой строки
    var sample = ws.getRow(ds);
    var sampleMerges = ms.filter(function (g) { return g.top === ds && g.bottom === ds; });
    var sums = { work: 0, parts: 0, total: 0 };
    for (var i = 0; i < n; i++) {
      var rr = ds + i, row = out.getRow(rr), ln = lines[i];
      if (sample.height) row.height = sample.height;
      for (c = 1; c <= mc; c++) copyCell(sample.getCell(c), row.getCell(c), null);
      if (!ln) continue;
      var set = function (cc, v) { if (cc) row.getCell(cc).value = v; };
      set(C.num, i + 1);
      if (L.single) {
        set(C.work, ln.name);
        set(C.qty, ln.qty); set(C.price, ln.price);
        var s = Math.round(ln.qty * ln.price);
        if (C.total) set(C.total, C.qty && C.price ? { formula: colLetter(C.qty) + rr + '*' + colLetter(C.price) + rr, result: s } : s);
        sums.total += s;
      } else {
        set(C.work, ln.work);
        if (C.workSum && ln.wp) set(C.workSum, ln.wp);
        set(C.part, ln.part);
        var ps = Math.round(ln.pp * ln.q);
        if (ln.part || ln.pp) {
          if (C.qty) set(C.qty, ln.q);
          if (C.price) set(C.price, ln.pp);
          if (C.partSum) set(C.partSum, C.qty && C.price ? { formula: colLetter(C.qty) + rr + '*' + colLetter(C.price) + rr, result: ps } : ps);
        }
        var tot = ln.wp + ps;
        if (C.total) {
          var parts = [];
          if (C.workSum) parts.push(colLetter(C.workSum) + rr);
          if (C.partSum) parts.push(colLetter(C.partSum) + rr);
          set(C.total, parts.length ? { formula: parts.join('+'), result: tot } : tot);
        }
        sums.work += ln.wp; sums.parts += ps; sums.total += tot;
      }
      sampleMerges.forEach(function (g) { out.mergeCells(rr, g.left, rr, g.right); });
    }
    // 3) строка «Итого» по образцу шаблона
    var st = ws.getRow(tplTotal), tr = out.getRow(newTotal);
    if (st.height) tr.height = st.height;
    var last = newTotal - 1;
    var sumCols = {};
    if (L.single) { if (C.total) sumCols[C.total] = sums.total; }
    else {
      if (C.workSum) sumCols[C.workSum] = sums.work;
      if (C.partSum) sumCols[C.partSum] = sums.parts;
      if (C.total) sumCols[C.total] = sums.total;
    }
    var hasLabel = false;
    for (c = 1; c <= mc; c++) {
      var sc = st.getCell(c), v = clone(sc.value);
      if (sumCols[c] !== undefined) v = { formula: 'SUM(' + colLetter(c) + ds + ':' + colLetter(c) + last + ')', result: sumCols[c] };
      else if (v && v.formula) v = { formula: shiftFormula(v.formula, tplTotal, shift), result: undefined };
      if (/итог/i.test(cellText(v))) hasLabel = true;
      copyCell(sc, tr.getCell(c), v);
    }
    if (!hasLabel) {
      var lc = (L.single ? C.work : C.part) || C.work;
      var lcell = tr.getCell(lc); lcell.value = 'Итого:'; lcell.font = Object.assign({}, lcell.font || {}, { bold: true });
    }
    ms.filter(function (g) { return g.top === tplTotal && g.bottom === tplTotal; })
      .forEach(function (g) { out.mergeCells(newTotal, g.left, newTotal, g.right); });
    // 4) подвал со сдвигом
    for (r = tplTotal + 1; r <= ws.rowCount; r++) {
      var fr = ws.getRow(r), to = out.getRow(r + shift);
      if (fr.height) to.height = fr.height;
      if (fr.hidden) to.hidden = true;
      for (c = 1; c <= mc; c++) {
        var fc = fr.getCell(c), fv = clone(fc.value);
        if (fv && fv.formula) {
          var nf = shiftFormula(fv.formula, tplTotal, shift);
          // «ВСЕГО» = итог работ + итог запчастей
          var res;
          if (/^SUM\(.*\)$|^[A-Z]+\d+\+[A-Z]+\d+$/.test(nf) && nf.indexOf(String(newTotal)) >= 0) res = sums.total;
          fv = { formula: nf, result: res };
        } else if (fv && fv.sharedFormula) fv = null;
        copyCell(fc, to.getCell(c), fv);
      }
    }
    // 5) объединения шапки и подвала
    ms.forEach(function (g) {
      try {
        if (g.bottom < ds) out.mergeCells(rangeStr(g));
        else if (g.top > tplTotal) out.mergeCells(g.top + shift, g.left, g.bottom + shift, g.right);
      } catch (e) { /* пересечение — пропускаем */ }
    });
    // 6) поля шапки
    for (var k in L.meta) {
      var val = meta[k];
      if (val == null || String(val).trim() === '') continue;
      var p = L.meta[k];
      var cell = out.getRow(p[0]).getCell(p[1]);
      if (cell.isMerged && cell.master) cell = cell.master;
      cell.value = String(val);
    }
    if (out.pageSetup && out.pageSetup.printArea) delete out.pageSetup.printArea;
    return sums;
  }

  async function fill(ExcelJS, templateBuffer, meta, rows, markups) {
    var wb = new ExcelJS.Workbook();
    await wb.xlsx.load(templateBuffer);
    var tpl = analyze(wb);
    var out = new ExcelJS.Workbook();
    out.creator = 'AutoCalc Expert';
    out.created = new Date();
    out.calcProperties = { fullCalcOnLoad: true };
    var result = [];
    (markups || MARKUPS).forEach(function (m) { result.push({ sheet: m[0], sums: buildSheet(out, tpl, m[0], m[1], meta || {}, rows || []) }); });
    var buf = await out.xlsx.writeBuffer();
    return { buffer: buf, sheets: result, layout: tpl.layout };
  }

  async function inspect(ExcelJS, templateBuffer) {
    var wb = new ExcelJS.Workbook();
    await wb.xlsx.load(templateBuffer);
    var a = analyze(wb);
    return { layout: a.layout, totalRow: a.totalRow, meta: a.meta, detected: !!detectLayout(a.ws), sheet: a.ws.name };
  }

  var api = { fill: fill, inspect: inspect, MARKUPS: MARKUPS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.AutoCalcFiller = api;
})(typeof window !== 'undefined' ? window : this);
