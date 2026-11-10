/* AutoCalc Expert — разбор диктовки мастера в строки акта (работа + запчасть).
 * Работает полностью в браузере, без ключей и сервера. */
(function (root) {
  'use strict';

  var UNITS = {
    'ноль': 0, 'нуль': 0,
    'один': 1, 'одна': 1, 'одну': 1, 'одно': 1, 'одной': 1, 'одного': 1,
    'два': 2, 'две': 2, 'двух': 2, 'три': 3, 'трёх': 3, 'трех': 3,
    'четыре': 4, 'четырёх': 4, 'четырех': 4, 'пять': 5, 'шесть': 6, 'семь': 7,
    'восемь': 8, 'девять': 9, 'десять': 10, 'одиннадцать': 11, 'двенадцать': 12,
    'тринадцать': 13, 'четырнадцать': 14, 'пятнадцать': 15, 'шестнадцать': 16,
    'семнадцать': 17, 'восемнадцать': 18, 'девятнадцать': 19,
    'двадцать': 20, 'тридцать': 30, 'сорок': 40, 'пятьдесят': 50, 'шестьдесят': 60,
    'семьдесят': 70, 'восемьдесят': 80, 'девяносто': 90,
    'сто': 100, 'двести': 200, 'триста': 300, 'четыреста': 400, 'пятьсот': 500,
    'шестьсот': 600, 'семьсот': 700, 'восемьсот': 800, 'девятьсот': 900,
    'полторы': 1.5, 'полтора': 1.5, 'пол': 0.5
  };
  var THOUSAND = /^(тысяч[аиу]?|тыс\.?|тыщ[аиу]?|тысяч)$/;
  var MILLION = /^(миллион(а|ов)?|млн\.?|лям(а|ов)?)$/;
  var QTY_UNIT = /^(шт\.?|штук[аи]?|штуки|штучк[аи]|штучек|литр(а|ов)?|л\.?|комплект(а|ов)?|компл\.?|к-т|пар[аы]?|ед\.?|единиц[аы]?|банк[аи]|бутыл(ка|ки|ок)|флакон(а|ов)?|канистр[аы]?|метр(а|ов)?|м\.?)$/;
  var CURRENCY = /^(руб(л(ей|я|ь))?\.?|р\.?|₽|тенге|тг\.?|₸|сум(ов)?|сом(ов)?|бел\.?)$/;
  var FILLER = /^(и|а|ещё|еще|плюс|потом|также|так|далее|дальше|затем|ну|вот|это|короче|значит|стоит|цена|ценой|стоимость|за|итого|всего)$/;
  var SELF = /^(сам|сама|сами|само|саму|самих|самой)$/;
  // Слова-действия: такая позиция — работа (услуга)
  var WORK_RE = [
    /^замен[аыуеой]?$/, /^поменять$/, /^менять$/, /^ремонт(а|у|ом)?$/, /^отремонтировать$/,
    /^диагностик[аиуе]?$/, /^компьютерн(ая|ой|ую)$/, /^регулировк[аиуе]?$/, /^балансировк[аиуе]?$/,
    /^развал(-?схожден(ие|ия))?$/, /^схожден(ие|ия)$/, /^установк[аиуе]?$/, /^установить$/,
    /^снятие$/, /^сняти[ея]$/, /^демонтаж(а)?$/, /^монтаж(а)?$/, /^шиномонтаж(а)?$/,
    /^покраск[аиуе]?$/, /^окраск[аиуе]?$/, /^рихтовк[аиуе]?$/, /^промывк[аиуе]?$/, /^чистк[аиуе]?$/,
    /^очистк[аиуе]?$/, /^прокачк[аиуе]?$/, /^заправк[аиуе]?$/, /^проверк[аиуе]?$/, /^переборк[аиуе]?$/,
    /^шлифовк[аиуе]?$/, /^сварк[аиуе]?$/, /^зарядк[аиуе]?$/, /^разборк[аиуе]?$/, /^сборк[аиуе]?$/,
    /^настройк[аиуе]?$/, /^прошивк[аиуе]?$/, /^перепрошивк[аиуе]?$/, /^замер$/, /^мойк[аиуе]?$/,
    /^полировк[аиуе]?$/, /^обслуживани[ея]$/, /^то$/, /^работ[аы]$/, /^услуг[аи]$/, /^переобувк[аиуе]?$/,
    /^калибровк[аиуе]?$/, /^адаптаци[яи]$/, /^дефектовк[аиуе]?$/, /^осмотр$/, /^протяжк[аиуе]?$/,
    /^подтяжк[аиуе]?$/, /^смазк[аиуе]?$/, /^герметизаци[яи]$/, /^восстановлени[ея]$/, /^расточк[аиуе]?$/,
    /^опрессовк[аиуе]?$/, /^пайк[аиуе]?$/, /^кодировк[аиуе]?$/, /^антикор$/, /^тонировк[аиуе]?$/,
    /^правк[аиуе]?$/, /^наладк[аиуе]?$/, /^выпрессовк[аиуе]?$/, /^запрессовк[аиуе]?$/, /^раскоксовк[аиуе]?$/,
    /^сброс$/, /^прописка$/, /^активаци[яи]$/, /^эвакуаци[яи]$/, /^буксировк[аиуе]?$/, /^ошиповк[аиуе]?$/,
    /^вулканизаци[яи]$/, /^выезд$/, /^вскрытие$/, /^изготовлени[ея]$/, /^нарезк[аиуе]?$/, /^ремкомплект(а)?\s*установка$/
  ];

  function lc(w) { return w.toLowerCase().replace(/ё/g, 'е'); }
  function isWorkWord(w) {
    var l = lc(w).replace(/[.,!?:;]+$/, '');
    for (var i = 0; i < WORK_RE.length; i++) if (WORK_RE[i].test(l)) return true;
    return false;
  }
  function unitVal(w) {
    var l = lc(w);
    if (Object.prototype.hasOwnProperty.call(UNITS, l)) return UNITS[l];
    if (Object.prototype.hasOwnProperty.call(UNITS, w.toLowerCase())) return UNITS[w.toLowerCase()];
    return null;
  }

  // ── Токенизация ─────────────────────────────────────────────────────────
  // Возвращает поток токенов: {t:'w', s} слово, {t:'n', v, words, digits} число, {t:'sep'} разделитель
  function tokenize(text) {
    var src = String(text || '')
      .replace(/[\u00A0\u202F]/g, ' ')
      .replace(/(\d)\s+(?=\d{3}(?!\d))/g, '$1')       // «15 500» → «15500»
      .replace(/(\d),(\d{3})(?!\d)/g, '$1$2')           // «15,500» → «15500»
      .replace(/(\d)[.,](\d{1,2})\s*(к|т|тыс|тысяч[аи]?)\b/gi, function (m, a, b, u) { return a + '.' + b + ' тысяч'; })
      .replace(/(\d+)\s*(к|т|тыс|тыщ)(?=[\s,.;]|$)/gi, '$1 тысяч')
      .replace(/(^|\s)[x×х*]\s*(\d{1,3})(?=[\s,.;]|$)/gi, '$1×$2')
      .replace(/(\d{1,3})\s*[x×х*](?=[\s]|$)/gi, '×$1');
    var raw = src.split(/(\s+|[,;\n]+|\.(?=\s|$)|!|\?)/);
    var out = [];
    for (var i = 0; i < raw.length; i++) {
      var p = raw[i];
      if (!p) continue;
      if (/^\s+$/.test(p) && !/\n/.test(p)) continue;
      if (/^[,;\n.!?\s]+$/.test(p)) { out.push({ t: 'sep' }); continue; }
      var w = p.replace(/^[«"'(]+|[»"')]+$/g, '').replace(/:$/, '');
      if (!w) continue;
      if (/^×\d+$/.test(w)) { out.push({ t: 'q', v: parseInt(w.slice(1), 10) }); continue; }
      if (/^\d+([.,]\d+)?$/.test(w)) { out.push({ t: 'd', v: parseFloat(w.replace(',', '.')), s: w }); continue; }
      out.push({ t: 'w', s: w });
    }
    // Сворачиваем числительные: «семь тысяч пятьсот», «4 тысячи», «две с половиной тысячи»
    var res = [];
    for (var j = 0; j < out.length; j++) {
      var tk = out[j];
      var startsNum = tk.t === 'd' || (tk.t === 'w' && unitVal(tk.s) !== null && lc(tk.s) !== 'пол') ||
        (tk.t === 'w' && THOUSAND.test(lc(tk.s)) && !(res.length && res[res.length - 1].t === 'n'));
      if (!startsNum) { res.push(tk); continue; }
      var total = 0, cur = 0, k = j, used = 0, hasWords = false, hasThousand = false, digitsOnly = true, lastDigit = false;
      while (k < out.length) {
        var x = out[k];
        if (x.t === 'd') {
          if (lastDigit) break;            // два числа подряд — это разные значения
          cur += x.v; lastDigit = true; k++; used++; continue;
        }
        if (x.t !== 'w') break;
        var l = lc(x.s);
        var uv = unitVal(x.s);
        if (uv !== null && l !== 'пол') {
          if (lastDigit && uv < 1000) break;
          // «двадцать пять»: нельзя складывать единицы с единицами
          if (cur && uv >= 1 && ((uv < 10 && cur % 10 !== 0) || (uv >= 10 && uv < 100 && cur % 100 !== 0) || (uv >= 100 && cur > 0 && cur % 1000 !== 0))) break;
          cur += uv; hasWords = true; digitsOnly = false; lastDigit = false; k++; used++; continue;
        }
        if (l === 'с' && k + 1 < out.length && out[k + 1].t === 'w' && /^половин/.test(lc(out[k + 1].s))) {
          cur += 0.5; k += 2; used += 2; hasWords = true; digitsOnly = false; continue;
        }
        if (THOUSAND.test(l)) { total += (cur || 1) * 1000; cur = 0; hasThousand = true; digitsOnly = false; lastDigit = false; k++; used++; continue; }
        if (MILLION.test(l)) { total += (cur || 1) * 1000000; cur = 0; hasThousand = true; digitsOnly = false; lastDigit = false; k++; used++; continue; }
        break;
      }
      if (!used) { res.push(tk); continue; }
      res.push({ t: 'n', v: Math.round((total + cur) * 100) / 100, words: hasWords, thousand: hasThousand, digits: digitsOnly });
      j = k - 1;
    }
    return res;
  }

  function cap(s) { s = s.trim(); return s ? s.charAt(0).toUpperCase() + s.slice(1) : s; }

  // ── Разбивка на позиции ───────────────────────────────────────────────────
  function segment(tokens) {
    var segs = [];
    var cur = null;
    function fresh() { cur = { words: [], prices: [], qty: null, self: false, closed: false }; segs.push(cur); }
    function hasName() { return cur && cur.words.length > 0; }
    fresh();
    for (var i = 0; i < tokens.length; i++) {
      var tk = tokens[i];
      if (tk.t === 'sep') { if (hasName() || cur.prices.length) fresh(); continue; }
      if (tk.t === 'q') { cur.qty = tk.v; continue; }
      if (tk.t === 'n') {
        var next = tokens[i + 1];
        var nextL = next && next.t === 'w' ? lc(next.s) : '';
        // «2 шт», «4 литра» — количество
        if (QTY_UNIT.test(nextL) && tk.v <= 100) {
          cur.qty = tk.v; i++;
          // «по 3000»
          continue;
        }
        // «4 по 3000» — 4 штуки по 3000
        if (nextL === 'по' && tokens[i + 2] && tokens[i + 2].t === 'n' && tk.v <= 100) {
          cur.qty = tk.v; continue;
        }
        // Число сразу за буквенно-цифровым названием («масло 5W 30»)? — оставляем как цену
        var v = tk.v;
        if (tk.words && !tk.thousand && v < 10) v = v * 1000;   // «полторы», «две с половиной» → тысячи
        if (cur.prices.length && cur.words.length === 0) { cur.prices.push(v); continue; }
        cur.prices.push(v);
        cur.closed = true;
        continue;
      }
      // слово
      var l = lc(tk.s);
      if (CURRENCY.test(l)) continue;
      if (l === 'по' && cur.closed === false && tokens[i + 1] && tokens[i + 1].t === 'n') continue;
      if (SELF.test(l)) {
        if (hasName() || cur.closed) fresh();
        cur.self = true; continue;
      }
      if (cur.closed) {
        // после цены: короткое уточнение без глагола («передние») относим к предыдущей позиции,
        // если за ним сразу идёт «сами …» или новая работа
        fresh();
      } else if (hasName() && isWorkWord(tk.s) && !isWorkWord(cur.words[cur.words.length - 1]) && cur.words.length > 0 && !/^(и|с|на|под|для)$/.test(lc(cur.words[cur.words.length - 1]))) {
        // новая работа без цены у предыдущей позиции: «диагностика замена масла 1500»
        if (isWorkWord(cur.words[0]) || cur.self) fresh();
      }
      if (FILLER.test(l) && cur.words.length === 0) continue;
      cur.words.push(tk.s);
    }
    // чистим хвостовые служебные слова
    var clean = [];
    for (var s = 0; s < segs.length; s++) {
      var sg = segs[s];
      while (sg.words.length && (FILLER.test(lc(sg.words[sg.words.length - 1])) || /^(по|на|за)$/.test(lc(sg.words[sg.words.length - 1])))) sg.words.pop();
      if (!sg.words.length && !sg.prices.length) continue;
      if (!sg.words.length && clean.length) { // цена без названия — к предыдущей
        var pv = clean[clean.length - 1];
        if (!pv.prices.length) pv.prices = sg.prices;
        continue;
      }
      // Осколок-уточнение без цены перед «сами …»: «… 4000 передние сами колодки 7000»
      var nx = segs[s + 1];
      if (!sg.prices.length && !sg.self && sg.words.length <= 2 && !isWorkWord(sg.words[0]) && clean.length && nx && nx.self) {
        var prev = clean[clean.length - 1];
        prev.words = prev.words.concat(sg.words);
        nx.words = nx.words.concat(sg.words);
        continue;
      }
      clean.push(sg);
    }
    return clean;
  }

  function normQty(q) {
    q = Number(q);
    if (!isFinite(q) || q <= 0) return 1;
    if (q > 100) return 1;               // количество никогда не цена
    return Math.round(q * 100) / 100;
  }

  function parse(text) {
    var segs = segment(tokenize(text));
    var rows = [];
    var lastFromWork = false;
    for (var i = 0; i < segs.length; i++) {
      var sg = segs[i];
      var name = cap(sg.words.join(' ').replace(/\s+([,.])/g, '$1'));
      var price = sg.prices.length ? sg.prices[sg.prices.length - 1] : 0;
      var isWork = !sg.self && sg.words.length && isWorkWord(sg.words[0]);
      if (isWork) {
        rows.push({ work_name: name, work_price: price, part_name: '', part_price: 0, part_qty: 1 });
        lastFromWork = true;
      } else {
        var last = rows[rows.length - 1];
        var qty = normQty(sg.qty == null ? 1 : sg.qty);
        if (last && lastFromWork && !last.part_name) {
          last.part_name = name; last.part_price = price; last.part_qty = qty;
        } else {
          rows.push({ work_name: '', work_price: 0, part_name: name, part_price: price, part_qty: qty });
        }
        lastFromWork = false;
      }
    }
    return rows;
  }

  function totals(rows, mult) {
    mult = mult || 1;
    var w = 0, p = 0;
    rows.forEach(function (r) {
      w += Math.round((Number(r.work_price) || 0) * mult);
      if (r.part_name || r.part_price) p += Math.round((Number(r.part_price) || 0) * mult) * (Number(r.part_qty) || 0);
    });
    return { work: w, parts: p, total: w + p };
  }

  var api = { parse: parse, totals: totals, tokenize: tokenize, _isWorkWord: isWorkWord };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.AutoCalcParser = api;
})(typeof window !== 'undefined' ? window : this);
