/* PhotoEditor: редагування фото для фототаблиці.
   Поворот (90° і нахил), кадрування (вільно або з пропорціями), яскравість/контраст/авто/Ч-Б,
   масштаб і накладання лінійки, вимірювання відстаней. Працює на canvas, без бібліотек.
   PhotoEditor.open({ buf, hasOrig }) -> Promise<null | { buf, w, h } | { restore: true }> */
(function (root) {
  'use strict';

  var PREV_MAX = 1400;          // розмір робочої копії для швидкого перегляду
  var OUT_QUALITY = 0.92;
  var M = 22;                   // відступ навколо зображення (зручно тягнути краї рамки)
  var RATIOS = [
    ['free', 'Вільно', 0], ['orig', 'Як оригінал', -1], ['1:1', '1:1', 1], ['4:3', '4:3', 4 / 3], ['3:4', '3:4', 3 / 4],
    ['3:2', '3:2', 3 / 2], ['2:3', '2:3', 2 / 3], ['16:9', '16:9', 16 / 9], ['9:16', '9:16', 9 / 16]
  ];
  var RULER_LENS = [[10, '1 см'], [20, '2 см'], [50, '5 см'], [100, '10 см'], [200, '20 см']];
  var busyNow = false;

  /* ---------- допоміжне ---------- */
  function el(tag, cls, text) { var e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; }
  function btn(text, cls, onClick) { var b = el('button', cls, text); b.type = 'button'; if (onClick) b.addEventListener('click', onClick); return b; }
  function mkCanvas(w, h) { var c = document.createElement('canvas'); c.width = Math.max(1, Math.round(w)); c.height = Math.max(1, Math.round(h)); return c; }
  function clamp(v, a, b) { return v < a ? a : (v > b ? b : v); }
  function loadImage(url) {
    return new Promise(function (resolve, reject) {
      var img = new Image();
      img.onload = function () { resolve(img); };
      img.onerror = function () { reject(new Error('не вдалося прочитати зображення')); };
      img.src = url;
    });
  }
  function bufToCanvas(buf) {
    var url = URL.createObjectURL(new Blob([buf], { type: 'image/jpeg' }));
    return loadImage(url).then(function (img) {
      var c = mkCanvas(img.naturalWidth, img.naturalHeight);
      c.getContext('2d').drawImage(img, 0, 0);
      URL.revokeObjectURL(url);
      return c;
    });
  }
  function scaledCopy(c, maxSide) {
    var k = Math.min(1, maxSide / Math.max(c.width, c.height));
    if (k >= 1) return c;
    var o = mkCanvas(c.width * k, c.height * k), g = o.getContext('2d');
    g.imageSmoothingQuality = 'high';
    g.drawImage(c, 0, 0, o.width, o.height);
    return o;
  }
  function canvasToBuf(c) {
    return new Promise(function (resolve, reject) {
      c.toBlob(function (blob) {
        if (!blob) { reject(new Error('не вдалося зберегти зображення')); return; }
        if (blob.arrayBuffer) { blob.arrayBuffer().then(resolve, reject); return; }
        var fr = new FileReader();
        fr.onload = function () { resolve(fr.result); };
        fr.onerror = function () { reject(fr.error); };
        fr.readAsArrayBuffer(blob);
      }, 'image/jpeg', OUT_QUALITY);
    });
  }

  /* ---------- геометрія ---------- */
  /* Поворот на rot90*90° + тонкий нахил ang°; полотно не збільшується (кути заливаються білим). */
  function makeGeo(src, rot90, ang) {
    var odd = rot90 % 2 === 1;
    var w1 = odd ? src.height : src.width, h1 = odd ? src.width : src.height;
    var c = mkCanvas(w1, h1), g = c.getContext('2d');
    g.fillStyle = '#fff';
    g.fillRect(0, 0, w1, h1);
    g.imageSmoothingQuality = 'high';
    g.translate(w1 / 2, h1 / 2);
    g.rotate((rot90 * 90 + ang) * Math.PI / 180);
    g.drawImage(src, -src.width / 2, -src.height / 2);
    return c;
  }
  /* Найбільший прямокутник без білих кутів після нахилу на ang° */
  function inscribed(w, h, angDeg) {
    var a = Math.abs(angDeg) * Math.PI / 180;
    if (a < 1e-6) return { l: 0, t: 0, r: w, b: h };
    var sa = Math.sin(a), ca = Math.cos(a), longW = w >= h;
    var sideL = longW ? w : h, sideS = longW ? h : w, wr, hr;
    if (sideS <= 2 * sa * ca * sideL || Math.abs(sa - ca) < 1e-10) {
      var x = 0.5 * sideS;
      wr = longW ? x / sa : x / ca;
      hr = longW ? x / ca : x / sa;
    } else {
      var c2 = ca * ca - sa * sa;
      wr = (w * ca - h * sa) / c2;
      hr = (h * ca - w * sa) / c2;
    }
    wr = Math.min(wr, w); hr = Math.min(hr, h);
    return { l: (w - wr) / 2, t: (h - hr) / 2, r: (w + wr) / 2, b: (h + hr) / 2 };
  }
  function cropCanvas(geo, crop, k) {
    var sx = crop.l * k, sy = crop.t * k, sw = (crop.r - crop.l) * k, sh = (crop.b - crop.t) * k;
    var c = mkCanvas(sw, sh), g = c.getContext('2d');
    g.imageSmoothingQuality = 'high';
    g.drawImage(geo, sx, sy, sw, sh, 0, 0, c.width, c.height);
    return c;
  }

  /* ---------- тон: яскравість, контраст, авто-рівні, Ч/Б ---------- */
  function toneIsDefault(t) { return !t.auto && !t.gray && t.b === 0 && t.c === 0; }
  function applyTone(c, t) {
    if (toneIsDefault(t)) return;
    var g = c.getContext('2d'), id = g.getImageData(0, 0, c.width, c.height), d = id.data, n = d.length, i;
    var lo = 0, hi = 255;
    if (t.auto) {
      var hist = new Uint32Array(256), cnt = 0;
      for (i = 0; i < n; i += 4) { hist[((d[i] * 299 + d[i + 1] * 587 + d[i + 2] * 114) / 1000) | 0]++; cnt++; }
      var cut = cnt * 0.005, acc = 0;
      for (lo = 0; lo < 255; lo++) { acc += hist[lo]; if (acc > cut) break; }
      acc = 0;
      for (hi = 255; hi > 0; hi--) { acc += hist[hi]; if (acc > cut) break; }
      if (hi - lo < 16) { lo = 0; hi = 255; }
    }
    var C = t.c * 2.0, f = (259 * (C + 255)) / (255 * (259 - C)), add = t.b * 1.28;
    var lut = new Uint8ClampedArray(256);
    for (var v = 0; v < 256; v++) {
      var x = t.auto ? (v - lo) * 255 / (hi - lo) : v;
      lut[v] = (x - 128) * f + 128 + add;
    }
    for (i = 0; i < n; i += 4) {
      var r = lut[d[i]], gg = lut[d[i + 1]], b = lut[d[i + 2]];
      if (t.gray) { r = gg = b = (r * 299 + gg * 587 + b * 114) / 1000; }
      d[i] = r; d[i + 1] = gg; d[i + 2] = b;
    }
    g.putImageData(id, 0, 0);
  }

  /* ---------- лінійка та виміри (координати в частках ширини кадру: u = px / W) ---------- */
  function fmtLen(mm) {
    if (mm >= 100) return (mm / 10).toFixed(1).replace('.', ',') + ' см';
    return mm.toFixed(1).replace('.', ',') + ' мм';
  }
  function rulerLabel(mm) {
    if (mm >= 10) {
      var cm = mm / 10;
      return (Math.abs(cm - Math.round(cm)) < 1e-6 ? String(Math.round(cm)) : cm.toFixed(1).replace('.', ',')) + ' см';
    }
    return String(mm).replace('.', ',') + ' мм';
  }
  function metrics(W, o) {
    var lw = Math.max(o && o.minLw || 0, W / 450), fs = Math.max(o && o.minFs || 0, W / 40);
    return { lw: lw, fs: fs };
  }
  function outlinedText(g, s, x, y, fs, align, base) {
    g.font = 'bold ' + fs + 'px -apple-system, "Segoe UI", Roboto, Arial, sans-serif';
    g.textAlign = align || 'center';
    g.textBaseline = base || 'alphabetic';
    g.lineJoin = 'round';
    g.miterLimit = 2;
    g.lineWidth = fs * 0.28;
    g.strokeStyle = '#fff';
    g.strokeText(s, x, y);
    g.fillStyle = '#000';
    g.fillText(s, x, y);
  }
  function rulerDims(r, cal, W, m) {
    var ppm = cal * W, L = r.lenMm * ppm, th = Math.max(m.lw * 7, m.fs * 0.8), tH = th * 0.9, pad = m.lw * 3;
    return { ppm: ppm, L: L, th: th, tH: tH, pad: pad, top: tH + m.fs * 1.45 + pad, bottom: th + m.fs * 1.5 + pad };
  }
  /* Прямокутник лінійки в координатах кадру (для вибору/перетягування) */
  function rulerBox(r, cal, W, m) {
    var d = rulerDims(r, cal, W, m), ax = r.x * W, ay = r.y * W;
    if (!r.vert) return { x: ax - d.pad, y: ay - d.top, w: d.L + 2 * d.pad, h: d.top + d.bottom };
    return { x: ax - d.bottom, y: ay - d.pad, w: d.top + d.bottom, h: d.L + 2 * d.pad };
  }
  function drawRuler(g, r, cal, W, m) {
    var d = rulerDims(r, cal, W, m), ppm = d.ppm, L = d.L, th = d.th, tH = d.tH, pad = d.pad, fs = m.fs, lw = m.lw;
    g.save();
    g.translate(r.x * W, r.y * W);
    if (r.vert) g.rotate(Math.PI / 2);
    g.fillStyle = 'rgba(255,255,255,0.9)';
    g.fillRect(-pad, -d.top, L + 2 * pad, d.top + d.bottom);
    var seg = r.lenMm <= 20 ? 1 : 10, nseg = Math.ceil(r.lenMm / seg - 1e-9);
    for (var s = 0; s < nseg; s++) {
      var x0 = s * seg * ppm, x1 = Math.min((s + 1) * seg * ppm, L);
      g.fillStyle = s % 2 === 0 ? '#000' : '#fff';
      g.fillRect(x0, 0, x1 - x0, th);
    }
    g.strokeStyle = '#000'; g.lineWidth = lw;
    g.strokeRect(0, 0, L, th);
    var t1 = ppm >= 3, t5 = ppm * 5 >= 4;
    g.lineWidth = Math.max(1, lw * 0.8);
    for (var mm = 0; mm <= r.lenMm + 1e-6; mm++) {
      var isCm = mm % 10 === 0, is5 = mm % 5 === 0;
      if (!(isCm || (is5 && t5) || t1)) continue;
      var tx = mm * ppm, len = isCm ? tH : (is5 ? tH * 0.65 : tH * 0.4);
      g.beginPath(); g.moveTo(tx, 0); g.lineTo(tx, -len); g.stroke();
    }
    g.beginPath(); g.moveTo(L, 0); g.lineTo(L, -tH); g.stroke();
    if (r.lenMm >= 10) {
      var steps = [1, 2, 5, 10, 20, 50], step = 50, k;
      for (k = 0; k < steps.length; k++) { if (steps[k] * 10 * ppm >= fs * 2.4) { step = steps[k]; break; } }
      for (var cm = 0; cm * 10 <= r.lenMm + 1e-6; cm += step) outlinedText(g, String(cm), cm * 10 * ppm, -tH - fs * 0.25, fs * 0.95, 'center');
    } else {
      outlinedText(g, '0', 0, -tH - fs * 0.25, fs * 0.95, 'center');
      outlinedText(g, String(r.lenMm).replace('.', ','), L, -tH - fs * 0.25, fs * 0.95, 'center');
    }
    outlinedText(g, 'Масштаб: ' + rulerLabel(r.lenMm), 0, th + fs * 1.2, fs, 'left');
    g.restore();
  }
  function drawMeasure(g, mm, cal, W, m) {
    var x1 = mm.x1 * W, y1 = mm.y1 * W, x2 = mm.x2 * W, y2 = mm.y2 * W;
    var dist = Math.hypot(x2 - x1, y2 - y1), val = dist / (cal * W), lw = m.lw, fs = m.fs;
    var ang = Math.atan2(y2 - y1, x2 - x1), nx = -Math.sin(ang) * fs * 0.5, ny = Math.cos(ang) * fs * 0.5;
    g.save();
    g.lineCap = 'round';
    [['#fff', 3.4], ['#e53935', 1.6]].forEach(function (st) {
      g.strokeStyle = st[0]; g.lineWidth = lw * st[1];
      g.beginPath(); g.moveTo(x1, y1); g.lineTo(x2, y2); g.stroke();
      g.beginPath(); g.moveTo(x1 - nx, y1 - ny); g.lineTo(x1 + nx, y1 + ny); g.stroke();
      g.beginPath(); g.moveTo(x2 - nx, y2 - ny); g.lineTo(x2 + nx, y2 + ny); g.stroke();
    });
    var s = fmtLen(val), cx = (x1 + x2) / 2, cy = (y1 + y2) / 2 - fs * 0.6;
    g.font = 'bold ' + fs + 'px -apple-system, "Segoe UI", Roboto, Arial, sans-serif';
    g.textAlign = 'center'; g.textBaseline = 'alphabetic';
    g.lineJoin = 'round'; g.miterLimit = 2;
    g.lineWidth = fs * 0.3; g.strokeStyle = '#fff'; g.strokeText(s, cx, cy);
    g.fillStyle = '#c62828'; g.fillText(s, cx, cy);
    g.restore();
  }
  function hasOverlays(ov) { return ov.rulers.length > 0 || ov.measures.length > 0; }
  /* ui: показувати виділення та кінці вимірів (лише в редакторі) */
  function drawOverlays(g, ox, oy, W, ov, opts) {
    if (!ov.cal) return;
    var m = metrics(W, opts);
    g.save();
    g.translate(ox, oy);
    ov.rulers.forEach(function (r) { drawRuler(g, r, ov.cal, W, m); });
    ov.measures.forEach(function (q) { drawMeasure(g, q, ov.cal, W, m); });
    if (opts && opts.ui) {
      g.lineWidth = 2; g.setLineDash([6, 4]); g.strokeStyle = '#1e88e5';
      ov.rulers.forEach(function (r, i) {
        if (ov.sel !== 'r' + i) return;
        var b = rulerBox(r, ov.cal, W, m);
        g.strokeRect(b.x, b.y, b.w, b.h);
      });
      g.setLineDash([]);
      ov.measures.forEach(function (q, i) {
        var sel = ov.sel === 'm' + i;
        [[q.x1, q.y1], [q.x2, q.y2]].forEach(function (p) {
          g.beginPath(); g.arc(p[0] * W, p[1] * W, sel ? 9 : 6, 0, Math.PI * 2);
          g.fillStyle = sel ? '#1e88e5' : 'rgba(229,57,53,.85)'; g.fill();
          g.lineWidth = 2; g.strokeStyle = '#fff'; g.stroke();
        });
      });
    }
    g.restore();
  }

  /* ---------- редактор ---------- */
  function open(opts) {
    if (busyNow) return Promise.resolve(null);
    busyNow = true;
    return new Promise(function (resolve) {
      var S = {
        src: null, prev: null, k: 1, rot: 0, ang: 0, geoPrev: null, geoTone: null, finalPrev: null,
        geoToneDirty: true, finalDirty: true, crop: null, ratioId: 'free',
        tone: { b: 0, c: 0, auto: false, gray: false }, tab: 'crop', scale: 1, ready: false,
        ov: { cal: null, rulers: [], measures: [], sel: null }, mode: null, pts: [], drag: null, exporting: false
      };
      var root_ = el('div', 'ed');
      var top = el('div', 'ed-top');
      var xBtn = btn('✕', 'ed-x', function () { finish(null); });
      xBtn.setAttribute('aria-label', 'Скасувати');
      var title = el('span', 'ed-title', 'Редагування фото');
      var origBtn = btn('Оригінал', 'ed-link', function () {
        dialog('Відновити оригінал?', 'Усі зміни цього фото буде скасовано.', [
          { label: 'Відновити', cls: 'primary', on: function () { finish({ restore: true }); } }, { label: 'Скасувати' }]);
      });
      origBtn.hidden = !opts.hasOrig;
      var doneBtn = btn('Готово', 'ed-done', function () { save(); });
      top.appendChild(xBtn); top.appendChild(title); top.appendChild(origBtn); top.appendChild(doneBtn);
      var stage = el('div', 'ed-stage');
      var view = document.createElement('canvas');
      view.className = 'ed-view';
      stage.appendChild(view);
      var toastEl = el('div', 'ed-toast');
      toastEl.hidden = true;
      stage.appendChild(toastEl);
      var panel = el('div', 'ed-panel');
      var tabs = el('div', 'ed-tabs');
      var body = el('div', 'ed-body');
      panel.appendChild(tabs); panel.appendChild(body);
      root_.appendChild(top); root_.appendChild(stage); root_.appendChild(panel);
      document.body.appendChild(root_);
      var ctx = view.getContext('2d');
      var raf = 0;

      /* --- утиліти інтерфейсу --- */
      var toastTimer = 0;
      function toast(t) {
        toastEl.textContent = t; toastEl.hidden = false;
        clearTimeout(toastTimer);
        toastTimer = setTimeout(function () { toastEl.hidden = true; }, 2600);
      }
      function dialog(titleText, content, buttons) {
        var ov = el('div', 'ed-dlg');
        var box = el('div', 'ed-dlg-box');
        box.appendChild(el('h4', null, titleText));
        if (typeof content === 'string') box.appendChild(el('p', null, content));
        else content.forEach(function (c) { box.appendChild(c); });
        var row = el('div', 'ed-dlg-btns');
        buttons.forEach(function (b) {
          row.appendChild(btn(b.label, 'btn ' + (b.cls || 'outline'), function () {
            var keep = b.on ? b.on() === false : false;
            if (!keep && ov.parentNode) ov.parentNode.removeChild(ov);
          }));
        });
        box.appendChild(row); ov.appendChild(box); root_.appendChild(ov);
        return ov;
      }
      function askLength(titleText, onOk) {
        var inp = el('input'); inp.type = 'text'; inp.setAttribute('inputmode', 'decimal'); inp.placeholder = 'напр. 10';
        var sel = el('select');
        [['см', 'см'], ['мм', 'мм']].forEach(function (o) { var op = el('option', null, o[1]); op.value = o[0]; sel.appendChild(op); });
        var wrap = el('div', 'ed-len'); wrap.appendChild(inp); wrap.appendChild(sel);
        var d = dialog(titleText, [wrap], [
          { label: 'OK', cls: 'primary', on: function () {
            var v = parseFloat(String(inp.value).replace(',', '.'));
            if (!(v > 0)) { inp.focus(); return false; }
            onOk(sel.value === 'см' ? v * 10 : v);
          } }, { label: 'Скасувати', on: function () { S.pts = []; S.mode = null; buildPanel(); schedule(); } }]);
        setTimeout(function () { inp.focus(); }, 50);
        return d;
      }

      /* --- обчислення зображень --- */
      function recomputeGeo(resetCrop) {
        S.geoPrev = makeGeo(S.prev, S.rot, S.ang);
        if (resetCrop) { S.crop = inscribed(S.geoPrev.width, S.geoPrev.height, S.ang); fitRatio(); }
        S.geoToneDirty = true; S.finalDirty = true;
      }
      function ensureGeoTone() {
        if (!S.geoToneDirty) return;
        var c = mkCanvas(S.geoPrev.width, S.geoPrev.height);
        c.getContext('2d').drawImage(S.geoPrev, 0, 0);
        applyTone(c, S.tone);
        S.geoTone = c; S.geoToneDirty = false;
      }
      function ensureFinal() {
        if (!S.finalDirty) return;
        var c = cropCanvas(S.geoPrev, S.crop, 1);
        applyTone(c, S.tone);
        S.finalPrev = c; S.finalDirty = false;
      }
      function ratioValue() {
        var id = S.ratioId, i;
        for (i = 0; i < RATIOS.length; i++) {
          if (RATIOS[i][0] === id) return RATIOS[i][2] === -1 ? S.geoPrev.width / S.geoPrev.height : RATIOS[i][2];
        }
        return 0;
      }
      function fitRatio() {
        var r = ratioValue();
        if (!r || !S.crop) return;
        var c = S.crop, w = c.r - c.l, h = c.b - c.t, cx = (c.l + c.r) / 2, cy = (c.t + c.b) / 2;
        if (w / h > r) w = h * r; else h = w / r;
        S.crop = clampRect({ l: cx - w / 2, t: cy - h / 2, r: cx + w / 2, b: cy + h / 2 });
      }
      function clampRect(c) {
        var W = S.geoPrev.width, H = S.geoPrev.height, w = c.r - c.l, h = c.b - c.t;
        var l = clamp(c.l, 0, Math.max(0, W - w)), t = clamp(c.t, 0, Math.max(0, H - h));
        return { l: l, t: t, r: l + w, b: t + h };
      }
      function overlaysClear(msg) {
        if (S.ov.cal || hasOverlays(S.ov)) {
          S.ov = { cal: null, rulers: [], measures: [], sel: null }; S.pts = []; S.mode = null;
          if (msg) toast('Кадр змінено — масштаб, лінійку та виміри скинуто');
        }
      }
      function isChanged() {
        var full = S.crop.l < 0.5 && S.crop.t < 0.5 && S.crop.r > S.geoPrev.width - 0.5 && S.crop.b > S.geoPrev.height - 0.5;
        return S.rot !== 0 || Math.abs(S.ang) > 0.0001 || !full || !toneIsDefault(S.tone) || hasOverlays(S.ov);
      }

      /* --- відображення --- */
      function schedule() { if (!raf) raf = requestAnimationFrame(function () { raf = 0; render(); }); }
      function displayImage() {
        if (S.tab === 'crop') { ensureGeoTone(); return S.geoTone; }
        ensureFinal(); return S.finalPrev;
      }
      function layout(disp) {
        var sw = stage.clientWidth, sh = stage.clientHeight;
        var sc = Math.max(0.01, Math.min((sw - 2 * M) / disp.width, (sh - 2 * M) / disp.height));
        S.scale = sc;
        var cw = disp.width * sc + 2 * M, ch = disp.height * sc + 2 * M, dpr = window.devicePixelRatio || 1;
        if (view._cw !== cw || view._ch !== ch || view._dpr !== dpr) {
          view.style.width = cw + 'px'; view.style.height = ch + 'px';
          view.width = Math.round(cw * dpr); view.height = Math.round(ch * dpr);
          view._cw = cw; view._ch = ch; view._dpr = dpr;
        }
        ctx.setTransform(view.width / cw, 0, 0, view.height / ch, 0, 0);
      }
      function cropView() {
        var c = S.crop, s = S.scale;
        return { l: M + c.l * s, t: M + c.t * s, r: M + c.r * s, b: M + c.b * s };
      }
      function render() {
        if (!S.ready) return;
        var disp = displayImage();
        layout(disp);
        var cw = view._cw, ch = view._ch, s = S.scale, iw = disp.width * s, ih = disp.height * s;
        ctx.clearRect(0, 0, cw, ch);
        ctx.imageSmoothingQuality = 'high';
        ctx.drawImage(disp, M, M, iw, ih);
        if (S.tab === 'crop') {
          var r = cropView();
          ctx.fillStyle = 'rgba(0,0,0,.55)';
          ctx.fillRect(M, M, iw, r.t - M);
          ctx.fillRect(M, r.b, iw, M + ih - r.b);
          ctx.fillRect(M, r.t, r.l - M, r.b - r.t);
          ctx.fillRect(r.r, r.t, M + iw - r.r, r.b - r.t);
          ctx.strokeStyle = 'rgba(255,255,255,.35)'; ctx.lineWidth = 1;
          for (var i = 1; i < 3; i++) {
            ctx.beginPath(); ctx.moveTo(r.l + (r.r - r.l) * i / 3, r.t); ctx.lineTo(r.l + (r.r - r.l) * i / 3, r.b); ctx.stroke();
            ctx.beginPath(); ctx.moveTo(r.l, r.t + (r.b - r.t) * i / 3); ctx.lineTo(r.r, r.t + (r.b - r.t) * i / 3); ctx.stroke();
          }
          ctx.strokeStyle = '#fff'; ctx.lineWidth = 2; ctx.strokeRect(r.l, r.t, r.r - r.l, r.b - r.t);
          ctx.lineWidth = 4; ctx.lineCap = 'square';
          var a = 22;
          [[r.l, r.t, 1, 1], [r.r, r.t, -1, 1], [r.l, r.b, 1, -1], [r.r, r.b, -1, -1]].forEach(function (p) {
            ctx.beginPath(); ctx.moveTo(p[0], p[1] + p[3] * a); ctx.lineTo(p[0], p[1]); ctx.lineTo(p[0] + p[2] * a, p[1]); ctx.stroke();
          });
          if (!ratioValue()) {
            var mx = (r.l + r.r) / 2, my = (r.t + r.b) / 2;
            [[mx - 14, r.t, mx + 14, r.t], [mx - 14, r.b, mx + 14, r.b], [r.l, my - 14, r.l, my + 14], [r.r, my - 14, r.r, my + 14]].forEach(function (p) {
              ctx.beginPath(); ctx.moveTo(p[0], p[1]); ctx.lineTo(p[2], p[3]); ctx.stroke();
            });
          }
        } else if (S.tab === 'ruler') {
          drawOverlays(ctx, M, M, iw, S.ov, { ui: true, minLw: 1.4, minFs: 10 });
          S.pts.forEach(function (p) {
            ctx.beginPath(); ctx.arc(M + p[0] * iw, M + p[1] * iw, 8, 0, Math.PI * 2);
            ctx.fillStyle = '#1e88e5'; ctx.fill(); ctx.lineWidth = 2; ctx.strokeStyle = '#fff'; ctx.stroke();
          });
        }
      }

      /* --- панелі --- */
      function row() { return el('div', 'ed-row'); }
      function slider(label, min, max, step, value, onInput, fmt) {
        var wrap = el('label', 'ed-sl');
        var cap = el('span', 'ed-sl-cap'), val = el('span', 'ed-sl-val');
        cap.textContent = label;
        var inp = el('input'); inp.type = 'range'; inp.min = min; inp.max = max; inp.step = step; inp.value = value;
        function show() { val.textContent = fmt ? fmt(parseFloat(inp.value)) : inp.value; }
        inp.addEventListener('input', function () { show(); onInput(parseFloat(inp.value)); });
        show();
        wrap.appendChild(cap); wrap.appendChild(inp); wrap.appendChild(val);
        wrap._inp = inp; wrap._show = show;
        return wrap;
      }
      function buildTabs() {
        tabs.innerHTML = '';
        [['crop', 'Кадр'], ['tone', 'Тон'], ['ruler', 'Лінійка']].forEach(function (t) {
          var b = btn(t[1], S.tab === t[0] ? 'on' : '', function () {
            S.tab = t[0]; S.mode = null; S.pts = []; buildTabs(); buildPanel(); schedule();
          });
          tabs.appendChild(b);
        });
      }
      function rotate(dir) {
        overlaysClear(true);
        S.rot = (S.rot + dir + 4) % 4;
        recomputeGeo(true); buildPanel(); schedule();
      }
      function buildPanel() {
        body.innerHTML = '';
        if (S.tab === 'crop') {
          var r1 = row();
          r1.appendChild(btn('⟲ 90°', 'ed-b', function () { rotate(-1); }));
          r1.appendChild(btn('⟳ 90°', 'ed-b', function () { rotate(1); }));
          var sl = slider('Нахил', -15, 15, 0.1, S.ang, function (v) {
            overlaysClear(true); S.ang = v; recomputeGeo(true); schedule();
          }, function (v) { return (v > 0 ? '+' : '') + v.toFixed(1) + '°'; });
          r1.appendChild(sl);
          r1.appendChild(btn('0°', 'ed-b', function () { overlaysClear(true); S.ang = 0; recomputeGeo(true); buildPanel(); schedule(); }));
          body.appendChild(r1);
          var chips = el('div', 'ed-chips');
          RATIOS.forEach(function (rt) {
            chips.appendChild(btn(rt[1], 'ed-chip' + (S.ratioId === rt[0] ? ' on' : ''), function () {
              S.ratioId = rt[0]; overlaysClear(true); fitRatio(); S.finalDirty = true; buildPanel(); schedule();
            }));
          });
          body.appendChild(chips);
          body.appendChild(el('div', 'ed-hint', 'Перетягуйте кути рамки, щоб вирізати фрагмент. Рамку можна пересувати.'));
        } else if (S.tab === 'tone') {
          body.appendChild(slider('Яскравість', -100, 100, 1, S.tone.b, function (v) { S.tone.b = v; S.geoToneDirty = true; S.finalDirty = true; schedule(); }));
          body.appendChild(slider('Контраст', -100, 100, 1, S.tone.c, function (v) { S.tone.c = v; S.geoToneDirty = true; S.finalDirty = true; schedule(); }));
          var r2 = row();
          r2.appendChild(btn('Авто', 'ed-b' + (S.tone.auto ? ' on' : ''), function () { S.tone.auto = !S.tone.auto; S.geoToneDirty = true; S.finalDirty = true; buildPanel(); schedule(); }));
          r2.appendChild(btn('Ч/Б', 'ed-b' + (S.tone.gray ? ' on' : ''), function () { S.tone.gray = !S.tone.gray; S.geoToneDirty = true; S.finalDirty = true; buildPanel(); schedule(); }));
          r2.appendChild(btn('Скинути тон', 'ed-b', function () { S.tone = { b: 0, c: 0, auto: false, gray: false }; S.geoToneDirty = true; S.finalDirty = true; buildPanel(); schedule(); }));
          body.appendChild(r2);
        } else {
          buildRulerPanel();
        }
      }
      function buildRulerPanel() {
        var st = el('div', 'ed-hint');
        if (S.mode === 'cal') st.textContent = S.pts.length === 0 ? 'Торкніться першої точки на предметі відомої довжини.' : 'Торкніться другої точки.';
        else if (S.mode === 'measure') st.textContent = S.pts.length === 0 ? 'Торкніться початку вимірюваного відрізка.' : 'Торкніться кінця відрізка.';
        else if (!S.ov.cal) st.textContent = 'Спочатку задайте масштаб: торкніться двох точок на предметі відомої довжини (наприклад, на масштабній лінійці в кадрі) і введіть цю довжину.';
        else st.textContent = 'Масштаб задано. Додайте лінійку або виміряйте відстань. Лінійки та виміри можна перетягувати.';
        body.appendChild(st);
        var r1 = row();
        r1.appendChild(btn(S.ov.cal ? 'Новий масштаб' : 'Задати масштаб', 'ed-b' + (S.mode === 'cal' ? ' on' : ''), function () {
          S.mode = S.mode === 'cal' ? null : 'cal'; S.pts = []; buildPanel(); schedule();
        }));
        if (S.ov.cal) {
          r1.appendChild(btn('Виміряти', 'ed-b' + (S.mode === 'measure' ? ' on' : ''), function () {
            S.mode = S.mode === 'measure' ? null : 'measure'; S.pts = []; buildPanel(); schedule();
          }));
        }
        body.appendChild(r1);
        if (S.ov.cal) {
          var chips = el('div', 'ed-chips');
          chips.appendChild(el('span', 'ed-chips-cap', 'Лінійка:'));
          RULER_LENS.forEach(function (l) { chips.appendChild(btn(l[1], 'ed-chip', function () { addRuler(l[0]); })); });
          chips.appendChild(btn('Інша…', 'ed-chip', function () { askLength('Довжина лінійки', function (mm) { addRuler(mm); }); }));
          body.appendChild(chips);
          var r3 = row();
          r3.appendChild(btn('Повернути лінійку', 'ed-b', function () {
            var i = selIndex('r'); if (i < 0) { toast('Спочатку виберіть лінійку'); return; }
            var rr = S.ov.rulers[i]; rr.vert = !rr.vert; schedule();
          }));
          r3.appendChild(btn('Видалити вибране', 'ed-b', function () {
            var s = S.ov.sel;
            if (!s) { toast('Нічого не вибрано'); return; }
            var i = parseInt(s.slice(1), 10);
            if (s.charAt(0) === 'r') S.ov.rulers.splice(i, 1); else S.ov.measures.splice(i, 1);
            S.ov.sel = null; schedule();
          }));
          body.appendChild(r3);
        }
      }
      function selIndex(kind) {
        var s = S.ov.sel;
        return (s && s.charAt(0) === kind) ? parseInt(s.slice(1), 10) : -1;
      }
      function addRuler(mm) {
        ensureFinal();
        var W = S.finalPrev.width, H = S.finalPrev.height;
        var L = mm * S.ov.cal * W;                         // довжина в пікселях кадру
        if (L > W * 0.98) { toast('Лінійка не вміщується в кадр — оберіть коротшу'); return; }
        var vert = false;
        var y = Math.max(0.1, H / W - 0.09);
        S.ov.rulers.push({ x: 0.04, y: y, lenMm: mm, vert: vert });
        S.ov.sel = 'r' + (S.ov.rulers.length - 1);
        schedule();
      }

      /* --- жести --- */
      function localPt(ev) {
        var b = view.getBoundingClientRect();
        return { x: ev.clientX - b.left, y: ev.clientY - b.top };
      }
      function cropHit(p) {
        var r = cropView(), hs = 28, free = !ratioValue();
        function near(a, b) { return Math.abs(a - b) <= hs; }
        if (near(p.x, r.l) && near(p.y, r.t)) return 'nw';
        if (near(p.x, r.r) && near(p.y, r.t)) return 'ne';
        if (near(p.x, r.l) && near(p.y, r.b)) return 'sw';
        if (near(p.x, r.r) && near(p.y, r.b)) return 'se';
        if (free) {
          if (near(p.y, r.t) && p.x > r.l && p.x < r.r) return 'n';
          if (near(p.y, r.b) && p.x > r.l && p.x < r.r) return 's';
          if (near(p.x, r.l) && p.y > r.t && p.y < r.b) return 'w';
          if (near(p.x, r.r) && p.y > r.t && p.y < r.b) return 'e';
        }
        if (p.x > r.l && p.x < r.r && p.y > r.t && p.y < r.b) return 'move';
        return null;
      }
      function dragCrop(mode, g) {            // g — точка у координатах геометрії (px робочої копії)
        var s = S.drag.start, W = S.geoPrev.width, H = S.geoPrev.height, MIN = 30, ratio = ratioValue();
        var gx = clamp(g.x, 0, W), gy = clamp(g.y, 0, H), c;
        if (mode === 'move') {
          var dx = g.x - S.drag.g0.x, dy = g.y - S.drag.g0.y;
          S.crop = clampRect({ l: s.l + dx, t: s.t + dy, r: s.r + dx, b: s.b + dy });
          return;
        }
        if (mode.length === 2) {
          var ax = mode.indexOf('w') >= 0 ? s.r : s.l, ay = mode.indexOf('n') >= 0 ? s.b : s.t;
          var dxx = Math.abs(gx - ax), dyy = Math.abs(gy - ay), sx = gx >= ax ? 1 : -1, sy = gy >= ay ? 1 : -1;
          if (ratio) {
            if (dxx / ratio > dyy) dyy = dxx / ratio; else dxx = dyy * ratio;
            var maxX = sx > 0 ? W - ax : ax, maxY = sy > 0 ? H - ay : ay;
            if (dxx > maxX) { dxx = maxX; dyy = dxx / ratio; }
            if (dyy > maxY) { dyy = maxY; dxx = dyy * ratio; }
          }
          if (dxx < MIN || dyy < MIN) return;
          var x2 = ax + sx * dxx, y2 = ay + sy * dyy;
          S.crop = { l: Math.min(ax, x2), t: Math.min(ay, y2), r: Math.max(ax, x2), b: Math.max(ay, y2) };
          return;
        }
        c = { l: s.l, t: s.t, r: s.r, b: s.b };
        if (mode === 'n') c.t = clamp(gy, 0, s.b - MIN);
        if (mode === 's') c.b = clamp(gy, s.t + MIN, H);
        if (mode === 'w') c.l = clamp(gx, 0, s.r - MIN);
        if (mode === 'e') c.r = clamp(gx, s.l + MIN, W);
        S.crop = c;
      }
      function rulerHit(p, iw) {
        var m = metrics(iw, { minLw: 1.4, minFs: 10 }), i, q, d;
        var rx = p.x - M, ry = p.y - M;
        for (i = S.ov.measures.length - 1; i >= 0; i--) {
          q = S.ov.measures[i];
          if (Math.hypot(rx - q.x1 * iw, ry - q.y1 * iw) <= 26) return { kind: 'm', i: i, part: 1 };
          if (Math.hypot(rx - q.x2 * iw, ry - q.y2 * iw) <= 26) return { kind: 'm', i: i, part: 2 };
        }
        for (i = S.ov.rulers.length - 1; i >= 0; i--) {
          var b = rulerBox(S.ov.rulers[i], S.ov.cal, iw, m);
          if (rx >= b.x && rx <= b.x + b.w && ry >= b.y && ry <= b.y + b.h) return { kind: 'r', i: i };
        }
        for (i = S.ov.measures.length - 1; i >= 0; i--) {
          q = S.ov.measures[i];
          var vx = q.x2 * iw - q.x1 * iw, vy = q.y2 * iw - q.y1 * iw, len2 = vx * vx + vy * vy || 1;
          var t = clamp(((rx - q.x1 * iw) * vx + (ry - q.y1 * iw) * vy) / len2, 0, 1);
          d = Math.hypot(rx - (q.x1 * iw + t * vx), ry - (q.y1 * iw + t * vy));
          if (d <= 18) return { kind: 'm', i: i, part: 0 };
        }
        return null;
      }
      view.addEventListener('pointerdown', function (ev) {
        if (!S.ready || S.exporting) return;
        var p = localPt(ev);
        if (S.tab === 'crop') {
          var mode = cropHit(p);
          if (!mode) return;
          view.setPointerCapture(ev.pointerId);
          S.drag = { mode: mode, start: { l: S.crop.l, t: S.crop.t, r: S.crop.r, b: S.crop.b },
            g0: { x: (p.x - M) / S.scale, y: (p.y - M) / S.scale }, moved: false };
          ev.preventDefault();
        } else if (S.tab === 'ruler') {
          var iw = S.finalPrev.width * S.scale;
          var u = { x: (p.x - M) / iw, y: (p.y - M) / iw };
          if (S.mode === 'cal' || S.mode === 'measure') {
            if (u.x < 0 || u.x > 1 || u.y < 0 || u.y > S.finalPrev.height / S.finalPrev.width) return;
            S.pts.push([u.x, u.y]);
            if (S.pts.length === 2) {
              var a = S.pts[0], b = S.pts[1];
              if (S.mode === 'cal') {
                var distU = Math.hypot(b[0] - a[0], b[1] - a[1]);
                if (distU < 0.01) { toast('Точки надто близько'); S.pts = []; buildPanel(); schedule(); return; }
                askLength('Яка реальна довжина між точками?', function (mm) {
                  S.ov.cal = distU / mm; S.mode = null; S.pts = []; buildPanel(); schedule();
                  toast('Масштаб задано');
                });
              } else {
                S.ov.measures.push({ x1: a[0], y1: a[1], x2: b[0], y2: b[1] });
                S.ov.sel = 'm' + (S.ov.measures.length - 1); S.mode = null; S.pts = []; buildPanel();
              }
            } else buildPanel();
            schedule(); ev.preventDefault();
            return;
          }
          if (!S.ov.cal) return;
          var h = rulerHit(p, iw);
          if (!h) { S.ov.sel = null; schedule(); return; }
          S.ov.sel = h.kind + h.i;
          view.setPointerCapture(ev.pointerId);
          var src = h.kind === 'r' ? S.ov.rulers[h.i] : S.ov.measures[h.i];
          S.drag = { kind: h.kind, i: h.i, part: h.part, u0: u, o: JSON.parse(JSON.stringify(src)) };
          schedule(); ev.preventDefault();
        }
      });
      view.addEventListener('pointermove', function (ev) {
        if (!S.drag) return;
        var p = localPt(ev);
        if (S.tab === 'crop') {
          S.drag.moved = true;
          dragCrop(S.drag.mode, { x: (p.x - M) / S.scale, y: (p.y - M) / S.scale });
        } else {
          var iw = S.finalPrev.width * S.scale, du = (p.x - M) / iw - S.drag.u0.x, dv = (p.y - M) / iw - S.drag.u0.y, o = S.drag.o;
          if (S.drag.kind === 'r') {
            var rr = S.ov.rulers[S.drag.i]; rr.x = o.x + du; rr.y = o.y + dv;
          } else {
            var q = S.ov.measures[S.drag.i];
            if (S.drag.part === 1) { q.x1 = o.x1 + du; q.y1 = o.y1 + dv; }
            else if (S.drag.part === 2) { q.x2 = o.x2 + du; q.y2 = o.y2 + dv; }
            else { q.x1 = o.x1 + du; q.y1 = o.y1 + dv; q.x2 = o.x2 + du; q.y2 = o.y2 + dv; }
          }
        }
        schedule();
      });
      function endDrag() {
        if (!S.drag) return;
        if (S.tab === 'crop' && S.drag.moved) { overlaysClear(true); S.finalDirty = true; }
        S.drag = null; schedule();
      }
      view.addEventListener('pointerup', endDrag);
      view.addEventListener('pointercancel', endDrag);
      view.addEventListener('touchmove', function (e) { e.preventDefault(); }, { passive: false });

      /* --- завершення --- */
      var resizeHandler = function () { schedule(); };
      window.addEventListener('resize', resizeHandler);
      function cleanup() {
        window.removeEventListener('resize', resizeHandler);
        cancelAnimationFrame(raf);
        if (root_.parentNode) root_.parentNode.removeChild(root_);
        busyNow = false;
      }
      function finish(result) { cleanup(); resolve(result); }
      function save() {
        if (!S.ready || S.exporting) return;
        if (!isChanged()) { finish(null); return; }
        S.exporting = true; doneBtn.disabled = true; doneBtn.textContent = 'Збереження…';
        setTimeout(function () {
          try {
            var geo = makeGeo(S.src, S.rot, S.ang), k = geo.width / S.geoPrev.width;
            var fin = cropCanvas(geo, S.crop, k);
            applyTone(fin, S.tone);
            if (S.ov.cal && hasOverlays(S.ov)) drawOverlays(fin.getContext('2d'), 0, 0, fin.width, S.ov, { ui: false });
            canvasToBuf(fin).then(function (buf) { finish({ buf: buf, w: fin.width, h: fin.height }); }, function (e) {
              S.exporting = false; doneBtn.disabled = false; doneBtn.textContent = 'Готово'; toast('Помилка: ' + e.message);
            });
          } catch (e) {
            S.exporting = false; doneBtn.disabled = false; doneBtn.textContent = 'Готово'; toast('Помилка: ' + e.message);
          }
        }, 30);
      }

      /* --- запуск --- */
      buildTabs();
      bufToCanvas(opts.buf).then(function (c) {
        S.src = c; S.prev = scaledCopy(c, PREV_MAX);
        recomputeGeo(true);
        S.ready = true;
        buildPanel(); render();
      }, function (e) { toast('Не вдалося відкрити фото: ' + e.message); setTimeout(function () { finish(null); }, 1500); });

      /* для автоматичних перевірок */
      root.PhotoEditor._state = function () { return { S: S, view: view, M: M, cropView: cropView }; };
    });
  }

  root.PhotoEditor = { open: open };
})(window);
