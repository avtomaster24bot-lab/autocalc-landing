/* AutoCalc Expert — веб-версия: шаблон → шапка → диктовка → позиции → Excel. */
(function () {
  'use strict';
  // Необязательный сервер с ИИ (распознавание аудио и разбор текста). Пусто — всё работает локально.
  var AI_URL = window.AUTOCALC_AI_URL || '';

  var $ = function (id) { return document.getElementById(id); };
  var LS = { org: 'ac_org', counter: 'ac_counter', draft: 'ac_draft_v1' };
  var MARKUPS = window.AutoCalcFiller.MARKUPS;
  var state = { rows: [], tplBuffer: null, tplName: '', builtinBuffer: null, ai: { ai: false, stt: false } };

  function fmt(n) { return Math.round(Number(n) || 0).toLocaleString('ru-RU'); }
  function num(v) { var n = parseFloat(String(v == null ? '' : v).replace(/\s/g, '').replace(',', '.')); return isFinite(n) ? n : 0; }
  function today() { var d = new Date(); return ('0' + d.getDate()).slice(-2) + '.' + ('0' + (d.getMonth() + 1)).slice(-2) + '.' + d.getFullYear(); }
  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function setStatus(el, msg, cls) { el.className = 'status' + (cls ? ' ' + cls : ''); el.innerHTML = msg || ''; }

  // ── Черновик (переживает перезагрузку страницы) ──────────────────────────
  var META_KEYS = ['org_name', 'date', 'order_num', 'gov_num', 'car_model', 'vin', 'odometer'];
  function getMeta() { var m = {}; META_KEYS.forEach(function (k) { m[k] = $('m-' + k).value.trim(); }); return m; }
  function saveDraft() {
    try {
      localStorage.setItem(LS.draft, JSON.stringify({ meta: getMeta(), text: $('text').value, rows: state.rows }));
      localStorage.setItem(LS.org, $('m-org_name').value.trim());
    } catch (e) { }
  }
  function loadDraft() {
    var d = null; try { d = JSON.parse(localStorage.getItem(LS.draft) || 'null'); } catch (e) { }
    var org = ''; try { org = localStorage.getItem(LS.org) || ''; } catch (e) { }
    if (d && d.meta) META_KEYS.forEach(function (k) { if (d.meta[k]) $('m-' + k).value = d.meta[k]; });
    if (!$('m-org_name').value && org) $('m-org_name').value = org;
    if (!$('m-date').value) $('m-date').value = today();
    if (!$('m-order_num').value) $('m-order_num').value = String(nextCounter());
    if (d && d.text) $('text').value = d.text;
    if (d && Array.isArray(d.rows)) state.rows = d.rows;
  }
  function nextCounter() { var c = 0; try { c = parseInt(localStorage.getItem(LS.counter) || '0', 10) || 0; } catch (e) { } return c + 1; }

  // ── 1. Шаблон ───────────────────────────────────────────────────────────
  function loadBuiltin() {
    return fetch('template.xlsx', { cache: 'no-cache' }).then(function (r) {
      if (!r.ok) throw new Error('HTTP ' + r.status);
      return r.arrayBuffer();
    }).then(function (b) { state.builtinBuffer = b; return b; });
  }
  function currentTemplate() {
    var custom = document.querySelector('input[name=tpl]:checked').value === 'custom';
    return custom && state.tplBuffer ? state.tplBuffer : state.builtinBuffer;
  }
  function describeLayout(info) {
    var L = info.layout, names = { org_name: 'организация', car_model: 'авто', date: 'дата', odometer: 'одометр', gov_num: 'гос. номер', vin: 'VIN', order_num: '№ заказа' };
    var fields = Object.keys(L.meta).map(function (k) { return '<span class="pill">' + names[k] + '</span>'; }).join('');
    return 'Лист «' + esc(info.sheet) + '»: позиции с ' + L.dataStart + '-й строки' +
      (info.totalRow ? ', «Итого» в ' + info.totalRow + '-й' : '') +
      (L.single ? ', работы и запчасти — в одной колонке' : ', работы и запчасти — в разных колонках') +
      (fields ? '<br>Поля шапки: ' + fields : '');
  }
  function onTplChange() {
    var custom = document.querySelector('input[name=tpl]:checked').value === 'custom';
    $('custom-box').hidden = !custom;
    if (!custom) setStatus($('tpl-status'), '✓ Используется встроенный дефектовочный акт', 'ok');
    else if (state.tplBuffer) setStatus($('tpl-status'), '✓ ' + esc(state.tplName), 'ok');
    else setStatus($('tpl-status'), '');
  }
  function onTplFile(e) {
    var f = e.target.files && e.target.files[0];
    if (!f) return;
    if (/\.xls$/i.test(f.name)) {
      setStatus($('tpl-status'), 'Это старый формат .xls — браузер не может его заполнить с сохранением оформления. Откройте файл в Excel или Google Таблицах и сохраните как <b>.xlsx</b>, затем загрузите снова.', 'err');
      e.target.value = ''; return;
    }
    setStatus($('tpl-status'), 'Читаю шаблон…');
    f.arrayBuffer().then(function (buf) {
      return window.AutoCalcFiller.inspect(ExcelJS, buf).then(function (info) {
        state.tplBuffer = buf; state.tplName = f.name;
        var msg = '✓ ' + esc(f.name) + '<br>' + describeLayout(info);
        if (!info.detected) msg += '<br>⚠️ Заголовки таблицы не найдены — заполню по раскладке стандартного акта (данные с 9-й строки).';
        // подставляем значения шапки из шаблона в пустые поля
        Object.keys(info.meta || {}).forEach(function (k) { var el = $('m-' + k); if (el && !el.value) el.value = info.meta[k]; });
        setStatus($('tpl-status'), msg, info.detected ? 'ok' : '');
      });
    }).catch(function (err) {
      state.tplBuffer = null;
      setStatus($('tpl-status'), 'Не удалось прочитать файл: ' + esc(err.message || err) + '. Проверьте, что это .xlsx.', 'err');
    });
  }

  // ── 3. Диктовка (Web Speech API) ────────────────────────────────────────
  var SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  var rec = null, listening = false, baseText = '';
  function appendText(t) {
    var ta = $('text'); t = t.trim(); if (!t) return;
    var cur = ta.value.replace(/\s+$/, '');
    ta.value = cur ? cur + (/[,.;]$/.test(cur) ? ' ' : ', ') + t : t.charAt(0).toUpperCase() + t.slice(1);
    saveDraft();
  }
  function setupMic() {
    var btn = $('mic');
    if (!SR) {
      btn.disabled = true;
      $('mic-label').textContent = 'Диктовка недоступна';
      $('mic-status').innerHTML = 'Этот браузер не умеет распознавать речь. Откройте сайт в Chrome, Safari или Edge — или нажмите 🎤 на клавиатуре телефона и надиктуйте в поле ниже.';
      return;
    }
    $('mic-status').textContent = 'Распознаёт браузер. Нажмите ещё раз, чтобы остановить.';
    btn.addEventListener('click', function () { listening ? stopMic() : startMic(); });
  }
  function startMic() {
    rec = new SR();
    rec.lang = 'ru-RU'; rec.continuous = true; rec.interimResults = true; rec.maxAlternatives = 1;
    baseText = $('text').value;
    var finals = '';
    rec.onresult = function (ev) {
      var interim = '';
      for (var i = ev.resultIndex; i < ev.results.length; i++) {
        var r = ev.results[i];
        if (r.isFinal) { finals += (finals ? ' ' : '') + r[0].transcript.trim(); }
        else interim += r[0].transcript;
      }
      var joined = (finals + ' ' + interim).trim();
      var cur = baseText.replace(/\s+$/, '');
      $('text').value = joined ? (cur ? cur + (/[,.;]$/.test(cur) ? ' ' : ', ') + joined : joined.charAt(0).toUpperCase() + joined.slice(1)) : baseText;
    };
    rec.onerror = function (ev) {
      var m = { 'not-allowed': 'Нет доступа к микрофону — разрешите его в настройках браузера.', 'service-not-allowed': 'Браузер запретил распознавание речи. Попробуйте Chrome или голосовой ввод клавиатуры.', 'no-speech': 'Не слышно речи — попробуйте ещё раз ближе к телефону.', 'network': 'Для распознавания речи браузеру нужен интернет.', 'audio-capture': 'Микрофон не найден.' }[ev.error];
      if (m) $('mic-status').textContent = m;
      if (ev.error === 'not-allowed' || ev.error === 'service-not-allowed' || ev.error === 'audio-capture') listening = false;
    };
    rec.onend = function () {
      // iOS/Android могут останавливать распознавание сами — продолжаем, пока кнопка включена
      if (listening) { baseText = $('text').value; finals = ''; try { rec.start(); return; } catch (e) { } }
      listening = false; uiMic(); saveDraft();
    };
    try { rec.start(); listening = true; uiMic(); $('mic-status').textContent = 'Слушаю… говорите работы и запчасти с ценами.'; }
    catch (e) { $('mic-status').textContent = 'Не удалось включить микрофон: ' + e.message; }
  }
  function stopMic() { listening = false; try { rec && rec.stop(); } catch (e) { } uiMic(); $('mic-status').textContent = 'Готово. Проверьте текст и нажмите «Распознать позиции».'; }
  function uiMic() { var b = $('mic'); b.classList.toggle('on', listening); b.setAttribute('aria-pressed', listening); $('mic-label').textContent = listening ? 'Остановить' : 'Начать диктовку'; }

  // ── Аудио через сервер (если он подключён) ──────────────────────────────
  var mediaRec = null, chunks = [];
  function setupAudio() {
    if (!state.ai.stt) return;
    $('audio-box').hidden = false;
    $('audio-file').addEventListener('change', function (e) { var f = e.target.files[0]; if (f) transcribe(f); e.target.value = ''; });
    $('rec').addEventListener('click', function () {
      if (mediaRec && mediaRec.state === 'recording') { mediaRec.stop(); return; }
      if (!navigator.mediaDevices || !window.MediaRecorder) { $('audio-status').textContent = 'Запись аудио не поддерживается этим браузером.'; return; }
      navigator.mediaDevices.getUserMedia({ audio: true }).then(function (stream) {
        chunks = []; mediaRec = new MediaRecorder(stream);
        mediaRec.ondataavailable = function (e) { if (e.data.size) chunks.push(e.data); };
        mediaRec.onstop = function () {
          stream.getTracks().forEach(function (t) { t.stop(); });
          $('rec').textContent = '⏺ Записать аудио';
          transcribe(new Blob(chunks, { type: mediaRec.mimeType || 'audio/webm' }));
        };
        mediaRec.start(); $('rec').textContent = '⏹ Остановить запись'; $('audio-status').textContent = 'Идёт запись…';
      }).catch(function () { $('audio-status').textContent = 'Нет доступа к микрофону.'; });
    });
  }
  function transcribe(blob) {
    $('audio-status').textContent = 'Распознаю аудио…';
    var fd = new FormData(); fd.append('file', blob, blob.name || 'voice.webm');
    fetch(AI_URL + '?action=transcribe', { method: 'POST', body: fd }).then(function (r) { return r.json(); }).then(function (j) {
      if (!j.text) throw new Error(j.error || 'пустой ответ');
      appendText(j.text); $('audio-status').textContent = '✓ Текст добавлен — проверьте его.';
    }).catch(function (e) { $('audio-status').textContent = 'Не удалось распознать аудио: ' + e.message; });
  }

  // ── Разбор текста ───────────────────────────────────────────────────────
  function cleanRows(rows) {
    return (rows || []).map(function (r) {
      var q = num(r.part_qty) || 1; if (q > 100) q = 1;
      return { work_name: String(r.work_name || '').trim(), work_price: num(r.work_price), part_name: String(r.part_name || '').trim(), part_price: num(r.part_price), part_qty: q };
    }).filter(function (r) { return r.work_name || r.part_name || r.work_price || r.part_price; });
  }
  function parseText() {
    var text = $('text').value.trim();
    if (!text) { setStatus($('parse-status'), 'Сначала надиктуйте или напишите заказ.', 'err'); return; }
    if (listening) stopMic();
    var btn = $('parse'); btn.disabled = true;
    var p = state.ai.ai
      ? fetch(AI_URL + '?action=parse', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ text: text }) })
        .then(function (r) { return r.json(); }).then(function (j) { if (!Array.isArray(j.rows)) throw new Error('bad'); return { rows: cleanRows(j.rows), via: 'ИИ' }; })
        .catch(function () { return { rows: cleanRows(window.AutoCalcParser.parse(text)), via: 'локально' }; })
      : Promise.resolve({ rows: cleanRows(window.AutoCalcParser.parse(text)), via: '' });
    p.then(function (res) {
      btn.disabled = false;
      if (!res.rows.length) { setStatus($('parse-status'), 'Не нашёл позиций. Назовите работу или запчасть и цену: «замена масла полторы тысячи».', 'err'); return; }
      if (state.rows.length && !confirm('Заменить текущий список позиций?\nОК — заменить, Отмена — добавить в конец.')) state.rows = state.rows.concat(res.rows);
      else state.rows = res.rows;
      renderRows(); saveDraft();
      setStatus($('parse-status'), '✓ Найдено позиций: ' + res.rows.length + '. Проверьте их ниже.', 'ok');
      $('step-rows').scrollIntoView({ behavior: 'smooth', block: 'start' });
    });
  }

  // ── 4. Позиции ──────────────────────────────────────────────────────────
  function renderRows() {
    var box = $('rows'); box.innerHTML = '';
    $('rows-empty').hidden = state.rows.length > 0;
    state.rows.forEach(function (r, i) {
      var el = document.createElement('div'); el.className = 'rw';
      var w = r.work_name || r.work_price
        ? '<button type="button" class="cell" data-i="' + i + '" data-k="w"><span class="nm"><span class="i">' + (i + 1) + '.</span>' + esc(r.work_name || 'Работа') + '</span><span class="pr">' + fmt(r.work_price) + '</span></button>'
        : '<button type="button" class="cell empty-cell" data-i="' + i + '" data-k="w">＋ работа</button>';
      var ps = r.part_price * (r.part_qty || 1);
      var p = r.part_name || r.part_price
        ? '<button type="button" class="cell" data-i="' + i + '" data-k="p"><span class="nm">' + esc(r.part_name || 'Запчасть') + '</span><span class="pr">' + fmt(r.part_price) + (r.part_qty !== 1 ? ' × ' + r.part_qty + ' = ' + fmt(ps) : '') + '</span></button>'
        : '<button type="button" class="cell empty-cell" data-i="' + i + '" data-k="p">＋ запчасть</button>';
      el.innerHTML = w + p; box.appendChild(el);
    });
    renderTotals();
  }
  function renderTotals() {
    var el = $('totals');
    if (!state.rows.length) { el.innerHTML = ''; return; }
    var T = window.AutoCalcParser.totals;
    var base = T(state.rows, 1);
    var html = MARKUPS.map(function (m, i) { return '<div class="tt' + (i === 0 ? ' base' : '') + '"><div class="l">' + m[0] + '</div><div class="v">' + fmt(T(state.rows, m[1]).total) + '</div></div>'; }).join('');
    html += '<div class="tsplit">База: работы ' + fmt(base.work) + ' · запчасти ' + fmt(base.parts) + '</div>';
    el.innerHTML = html;
  }
  var editing = null;
  function openEdit(i, k, isNew) {
    var r = state.rows[i]; editing = { i: i, k: k, isNew: !!isNew };
    $('edit-title').textContent = k === 'w' ? '🔧 Работа' : '🔩 Запчасть';
    $('e-name').value = k === 'w' ? r.work_name : r.part_name;
    var pr = k === 'w' ? r.work_price : r.part_price;
    $('e-price').value = pr ? String(pr) : '';
    $('e-qty-wrap').hidden = k === 'w';
    $('e-qty').value = k === 'p' ? String(r.part_qty || 1) : '';
    $('e-del').hidden = !(k === 'w' ? (r.work_name || r.work_price) : (r.part_name || r.part_price));
    var d = $('edit'); d.returnValue = '';
    if (d.showModal) d.showModal(); else d.setAttribute('open', '');
    setTimeout(function () { $('e-name').focus(); }, 50);
  }
  function closeEdit(action) {
    if (!editing) return;
    var r = state.rows[editing.i], k = editing.k;
    if (action === 'save') {
      var name = $('e-name').value.trim(), price = num($('e-price').value);
      // цену можно написать словами: «полторы тысячи»
      if (!price && $('e-price').value.trim()) { var pr = window.AutoCalcParser.parse('x ' + $('e-price').value); if (pr[0]) price = pr[0].part_price || pr[0].work_price; }
      if (k === 'w') { r.work_name = name; r.work_price = price; }
      else { r.part_name = name; r.part_price = price; var q = num($('e-qty').value) || 1; r.part_qty = q > 100 ? 1 : q; }
    } else if (action === 'delete') {
      if (k === 'w') { r.work_name = ''; r.work_price = 0; } else { r.part_name = ''; r.part_price = 0; r.part_qty = 1; }
    }
    if (action !== 'save' && editing.isNew) { r.work_name = r.work_name || ''; }
    if (!r.work_name && !r.work_price && !r.part_name && !r.part_price) state.rows.splice(editing.i, 1);
    editing = null; renderRows(); saveDraft();
  }
  function addRow(k) {
    state.rows.push({ work_name: '', work_price: 0, part_name: '', part_price: 0, part_qty: 1 });
    renderRows(); openEdit(state.rows.length - 1, k, true);
  }

  // ── 5. Excel ────────────────────────────────────────────────────────────
  var lastFile = null;
  function buildFile() {
    var rows = cleanRows(state.rows);
    if (!rows.length) return Promise.reject(new Error('Добавьте хотя бы одну позицию.'));
    var tpl = currentTemplate();
    var custom = document.querySelector('input[name=tpl]:checked').value === 'custom';
    if (custom && !state.tplBuffer) return Promise.reject(new Error('Загрузите свой шаблон .xlsx или выберите встроенный.'));
    if (!tpl) return Promise.reject(new Error('Шаблон ещё загружается, попробуйте через секунду.'));
    if (typeof ExcelJS === 'undefined') return Promise.reject(new Error('Не загрузилась библиотека Excel — проверьте интернет и обновите страницу.'));
    var meta = getMeta();
    return window.AutoCalcFiller.fill(ExcelJS, tpl.slice(0), meta, rows).then(function (res) {
      var n = (meta.order_num || String(nextCounter())).replace(/[^\wА-Яа-яЁё-]+/g, '_');
      var name = 'Akt_' + n + '.xlsx';
      var blob = new Blob([res.buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      lastFile = { blob: blob, name: name, res: res };
      return lastFile;
    });
  }
  function bumpCounter() {
    var n = parseInt($('m-order_num').value, 10);
    try { if (n && n >= nextCounter() - 1) localStorage.setItem(LS.counter, String(n)); } catch (e) { }
  }
  function download() {
    var btn = $('download'); btn.disabled = true;
    setStatus($('dl-status'), 'Формирую файл…');
    buildFile().then(function (f) {
      var a = document.createElement('a'); a.href = URL.createObjectURL(f.blob); a.download = f.name;
      document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
      bumpCounter();
      var s = f.res.sheets.map(function (x) { return x.sheet + ': <b>' + fmt(x.sums.total) + '</b>'; }).join(' · ');
      setStatus($('dl-status'), '✓ ' + esc(f.name) + ' скачан. ' + s, 'ok');
      btn.disabled = false;
    }).catch(function (e) { btn.disabled = false; setStatus($('dl-status'), esc(e.message || e), 'err'); });
  }
  function share() {
    buildFile().then(function (f) {
      var file = new File([f.blob], f.name, { type: f.blob.type });
      return navigator.share({ files: [file], title: f.name }).then(bumpCounter);
    }).catch(function (e) { if (e && e.name !== 'AbortError') setStatus($('dl-status'), esc(e.message || e), 'err'); });
  }
  function newAct() {
    if (state.rows.length && !confirm('Очистить позиции и начать новый акт? Шапка с организацией сохранится.')) return;
    state.rows = []; $('text').value = '';
    ['gov_num', 'car_model', 'vin', 'odometer'].forEach(function (k) { $('m-' + k).value = ''; });
    $('m-date').value = today();
    $('m-order_num').value = String(nextCounter());
    renderRows(); saveDraft(); setStatus($('dl-status'), ''); setStatus($('parse-status'), '');
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  // ── Запуск ──────────────────────────────────────────────────────────────
  function init() {
    loadDraft();
    document.querySelectorAll('input[name=tpl]').forEach(function (r) { r.addEventListener('change', onTplChange); });
    $('tpl-file').addEventListener('change', onTplFile);
    loadBuiltin().then(onTplChange).catch(function () { setStatus($('tpl-status'), 'Не удалось загрузить встроенный шаблон — обновите страницу.', 'err'); });
    META_KEYS.forEach(function (k) { $('m-' + k).addEventListener('input', saveDraft); });
    $('text').addEventListener('input', saveDraft);
    setupMic();
    $('parse').addEventListener('click', parseText);
    $('example').addEventListener('click', function () { $('text').value = 'Замена колодок четыре тысячи, колодки передние семь тысяч, замена масла полторы, масло 5W30 три тысячи'; saveDraft(); });
    $('clear-text').addEventListener('click', function () { $('text').value = ''; saveDraft(); });
    $('rows').addEventListener('click', function (e) { var b = e.target.closest('.cell'); if (b) openEdit(+b.dataset.i, b.dataset.k); });
    $('add-work').addEventListener('click', function () { addRow('w'); });
    $('add-part').addEventListener('click', function () { addRow('p'); });
    $('clear-rows').addEventListener('click', function () { if (!state.rows.length || confirm('Удалить все позиции?')) { state.rows = []; renderRows(); saveDraft(); } });
    $('edit').addEventListener('close', function () { closeEdit($('edit').returnValue); });
    $('edit-form').addEventListener('submit', function (e) { if (!$('edit').showModal) { e.preventDefault(); $('edit').removeAttribute('open'); closeEdit(e.submitter ? e.submitter.value : 'save'); } });
    $('download').addEventListener('click', download);
    if (navigator.canShare && window.File) {
      try { if (navigator.canShare({ files: [new File(['x'], 'a.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })] })) { $('share').hidden = false; $('share').addEventListener('click', share); } } catch (e) { }
    }
    $('new-act').addEventListener('click', newAct);
    renderRows();
    if (AI_URL) {
      fetch(AI_URL, { method: 'GET' }).then(function (r) { return r.json(); }).then(function (j) {
        state.ai = { ai: !!j.ai, stt: !!j.stt }; setupAudio();
      }).catch(function () { });
    }
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
})();
