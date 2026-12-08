/* =========================================================================
   PDFCTM · Firma digital: dibujar con dedo/mouse/lápiz o digitalizar una
   foto de una firma en papel (quita el fondo y los bordes).
   App.Signature.open() → Promise<{ dataUrl, aspectRatio } | null>
   ========================================================================= */
(function () {
  'use strict';
  const App = window.App;

  /** Recorte ajustado a los píxeles con tinta */
  function trimCanvas(src, padding) {
    const w = src.width, h = src.height;
    const data = src.getContext('2d').getImageData(0, 0, w, h).data;
    let minX = w, minY = h, maxX = -1, maxY = -1;
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        if (data[(y * w + x) * 4 + 3] > 20) {
          if (x < minX) minX = x;
          if (x > maxX) maxX = x;
          if (y < minY) minY = y;
          if (y > maxY) maxY = y;
        }
      }
    }
    if (maxX < minX || maxY < minY) return null;
    const p = padding || 2;
    const cx = Math.max(0, minX - p), cy = Math.max(0, minY - p);
    const cw = Math.min(w - cx, maxX - minX + 1 + p * 2), ch = Math.min(h - cy, maxY - minY + 1 + p * 2);
    const out = document.createElement('canvas');
    out.width = cw; out.height = ch;
    out.getContext('2d').drawImage(src, cx, cy, cw, ch, 0, 0, cw, ch);
    return { dataUrl: out.toDataURL('image/png'), aspectRatio: cw / Math.max(1, ch) };
  }

  /** Digitalización adaptativa (algoritmo original de PDFCTM) */
  function digitize(img, sensitivity, tint) {
    const maxDim = 1000;
    let w = img.naturalWidth, h = img.naturalHeight;
    if (w > maxDim || h > maxDim) {
      const r = Math.min(maxDim / w, maxDim / h);
      w = Math.round(w * r); h = Math.round(h * r);
    }
    const c = document.createElement('canvas');
    c.width = w; c.height = h;
    const ctx = c.getContext('2d');
    ctx.drawImage(img, 0, 0, w, h);
    const imgData = ctx.getImageData(0, 0, w, h);
    const data = imgData.data;
    const lum = new Float32Array(w * h);
    for (let i = 0, p = 0; i < data.length; i += 4, p++) lum[p] = 0.299 * data[i] + 0.587 * data[i + 1] + 0.114 * data[i + 2];

    const bs = Math.max(24, Math.round(Math.min(w, h) / 14));
    const gc = Math.ceil(w / bs), gr = Math.ceil(h / bs);
    const bg = new Float32Array(gc * gr);
    for (let gy = 0; gy < gr; gy++) {
      for (let gx = 0; gx < gc; gx++) {
        const samples = [];
        for (let y = gy * bs; y < Math.min(h, gy * bs + bs); y += 2) {
          for (let x = gx * bs; x < Math.min(w, gx * bs + bs); x += 2) samples.push(lum[y * w + x]);
        }
        samples.sort((a, b) => a - b);
        bg[gy * gc + gx] = samples.length ? samples[Math.min(samples.length - 1, Math.floor(samples.length * 0.82))] : 245;
      }
    }
    const thr = Math.max(14, Math.round(92 - sensitivity * 0.32));
    const feather = 16;
    const mx = Math.floor(w * 0.03), my = Math.floor(h * 0.03);
    const alpha = new Uint8ClampedArray(w * h);
    for (let y = my; y < h - my; y++) {
      const fy = Math.min(gr - 1.001, Math.max(0, (y - bs * 0.5) / bs));
      const gy0 = Math.floor(fy), gy1 = Math.min(gr - 1, gy0 + 1), wy = fy - gy0;
      for (let x = mx; x < w - mx; x++) {
        const fx = Math.min(gc - 1.001, Math.max(0, (x - bs * 0.5) / bs));
        const gx0 = Math.floor(fx), gx1 = Math.min(gc - 1, gx0 + 1), wx = fx - gx0;
        const top = bg[gy0 * gc + gx0] * (1 - wx) + bg[gy0 * gc + gx1] * wx;
        const bot = bg[gy1 * gc + gx0] * (1 - wx) + bg[gy1 * gc + gx1] * wx;
        const ink = (top * (1 - wy) + bot * wy) - lum[y * w + x];
        if (ink > thr) {
          const ex = ink - thr;
          alpha[y * w + x] = Math.round(255 * Math.pow(ex >= feather ? 1 : ex / feather, 0.75));
        }
      }
    }
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        const p = y * w + x, i = p * 4;
        const a = alpha[p];
        if (!a || x === 0 || y === 0 || x === w - 1 || y === h - 1) { data[i + 3] = 0; continue; }
        let n = 0;
        for (let dy = -1; dy <= 1; dy++) for (let dx = -1; dx <= 1; dx++) if ((dx || dy) && alpha[(y + dy) * w + x + dx] > 35) n++;
        if (n < 2) { data[i + 3] = 0; continue; }
        data[i + 3] = a;
        if (tint === 'black') { data[i] = 15; data[i + 1] = 23; data[i + 2] = 42; }
        else if (tint === 'blue') { data[i] = 29; data[i + 1] = 78; data[i + 2] = 216; }
        else { data[i] = Math.round(data[i] * 0.8); data[i + 1] = Math.round(data[i + 1] * 0.8); data[i + 2] = Math.round(data[i + 2] * 0.8); }
      }
    }
    ctx.putImageData(imgData, 0, 0);
    return trimCanvas(c, 2) || { dataUrl: c.toDataURL('image/png'), aspectRatio: w / Math.max(1, h) };
  }

  function open() {
    const body = App.el('div', { class: 'sig-body' });
    let result = null;
    let closeDialog;

    // ---------- Pestaña dibujar
    const drawPanel = App.el('div', { class: 'sig-panel' });
    drawPanel.innerHTML = `
      <div class="sig-row">
        <div class="sig-opts" data-group="color">
          <button type="button" class="sig-opt active" data-v="#0f172a"><span class="sig-dot" style="background:#0f172a"></span>Negro</button>
          <button type="button" class="sig-opt" data-v="#1d4ed8"><span class="sig-dot" style="background:#1d4ed8"></span>Azul</button>
        </div>
        <div class="sig-opts" data-group="width">
          <button type="button" class="sig-opt" data-v="1.8">Fino</button>
          <button type="button" class="sig-opt active" data-v="2.8">Medio</button>
          <button type="button" class="sig-opt" data-v="4.4">Grueso</button>
        </div>
      </div>
      <div class="sig-canvas-wrap">
        <canvas class="sig-canvas"></canvas>
        <div class="sig-placeholder">Firma aquí con el dedo, lápiz o mouse</div>
        <div class="sig-baseline"></div>
      </div>
      <div class="sig-actions">
        <button type="button" class="btn btn-ghost sig-clear">Limpiar</button>
        <button type="button" class="btn btn-primary sig-insert-draw">Insertar firma</button>
      </div>`;

    // ---------- Pestaña foto
    const photoPanel = App.el('div', { class: 'sig-panel', hidden: true });
    photoPanel.innerHTML = `
      <button type="button" class="sig-pick">
        ${App.icon('image', 26)}
        <strong>Subir o tomar foto de una firma en papel</strong>
        <small>Se eliminan sombras, el fondo del papel y los bordes automáticamente</small>
      </button>
      <div class="sig-digitize" hidden>
        <label class="sig-range">Limpieza del fondo <span class="sig-thr-val">175</span>
          <input type="range" min="70" max="240" value="175" class="sig-thr"></label>
        <div class="sig-opts" data-group="tint">
          <button type="button" class="sig-opt active" data-v="original">Original</button>
          <button type="button" class="sig-opt" data-v="black">Negro intenso</button>
          <button type="button" class="sig-opt" data-v="blue">Azul</button>
        </div>
        <div class="sig-preview checkerboard"><img alt="Vista previa de la firma"></div>
      </div>
      <div class="sig-actions"><span></span><button type="button" class="btn btn-primary sig-insert-photo" disabled>Insertar firma</button></div>`;

    body.appendChild(App.ui.tabs([{ id: 'draw', label: 'Dibujar' }, { id: 'photo', label: 'Desde foto' }], (id) => {
      drawPanel.hidden = id !== 'draw';
      photoPanel.hidden = id !== 'photo';
      if (id === 'draw') requestAnimationFrame(resize);
    }));
    body.appendChild(drawPanel);
    body.appendChild(photoPanel);

    // Lógica de dibujo
    const canvas = drawPanel.querySelector('.sig-canvas');
    const placeholder = drawPanel.querySelector('.sig-placeholder');
    let color = '#0f172a', width = 2.8, drawing = false, hasInk = false, last = null;
    function resize() {
      const r = canvas.getBoundingClientRect();
      const dpr = window.devicePixelRatio || 1;
      canvas.width = Math.max(300, Math.floor(r.width * dpr));
      canvas.height = Math.max(160, Math.floor(r.height * dpr));
      const ctx = canvas.getContext('2d');
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      ctx.lineCap = 'round'; ctx.lineJoin = 'round';
      hasInk = false;
      placeholder.hidden = false;
    }
    const pt = (e) => { const r = canvas.getBoundingClientRect(); return { x: e.clientX - r.left, y: e.clientY - r.top }; };
    canvas.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      canvas.setPointerCapture(e.pointerId);
      drawing = true; hasInk = true; placeholder.hidden = true;
      last = pt(e);
      const ctx = canvas.getContext('2d');
      ctx.strokeStyle = color; ctx.fillStyle = color;
      ctx.beginPath(); ctx.arc(last.x, last.y, width / 2, 0, Math.PI * 2); ctx.fill();
    });
    canvas.addEventListener('pointermove', (e) => {
      if (!drawing) return;
      e.preventDefault();
      const p = pt(e);
      const ctx = canvas.getContext('2d');
      const pressure = e.pressure && e.pointerType === 'pen' ? 0.6 + e.pressure * 0.8 : 1;
      ctx.lineWidth = width * pressure;
      ctx.beginPath();
      ctx.moveTo(last.x, last.y);
      const mid = { x: (last.x + p.x) / 2, y: (last.y + p.y) / 2 };
      ctx.quadraticCurveTo(last.x, last.y, mid.x, mid.y);
      ctx.lineTo(p.x, p.y);
      ctx.stroke();
      last = p;
    });
    const stop = () => { drawing = false; };
    canvas.addEventListener('pointerup', stop);
    canvas.addEventListener('pointercancel', stop);

    body.addEventListener('click', (e) => {
      const opt = e.target.closest('.sig-opt');
      if (opt) {
        const group = opt.parentElement;
        group.querySelectorAll('.sig-opt').forEach((b) => b.classList.toggle('active', b === opt));
        const g = group.dataset.group;
        if (g === 'color') color = opt.dataset.v;
        if (g === 'width') width = parseFloat(opt.dataset.v);
        if (g === 'tint') { tint = opt.dataset.v; process(); }
      }
    });
    drawPanel.querySelector('.sig-clear').addEventListener('click', resize);
    drawPanel.querySelector('.sig-insert-draw').addEventListener('click', () => {
      if (!hasInk) { App.toast('Dibuja tu firma antes de insertarla.', 'warning'); return; }
      const t = trimCanvas(canvas, 2);
      if (!t) { App.toast('No se detectaron trazos.', 'warning'); return; }
      result = t;
      closeDialog(t);
    });

    // Lógica de foto
    let srcImg = null, tint = 'original', photoResult = null;
    const thr = photoPanel.querySelector('.sig-thr');
    const thrVal = photoPanel.querySelector('.sig-thr-val');
    const preview = photoPanel.querySelector('.sig-preview img');
    const insertPhoto = photoPanel.querySelector('.sig-insert-photo');
    function process() {
      if (!srcImg) return;
      thrVal.textContent = thr.value;
      photoResult = digitize(srcImg, parseInt(thr.value, 10), tint);
      preview.src = photoResult.dataUrl;
      insertPhoto.disabled = false;
    }
    thr.addEventListener('input', process);
    photoPanel.querySelector('.sig-pick').addEventListener('click', async () => {
      const files = await App.pickFiles('image/*');
      if (!files.length) return;
      srcImg = await App.loadImage(await App.readAsDataURL(files[0]));
      photoPanel.querySelector('.sig-digitize').hidden = false;
      process();
    });
    insertPhoto.addEventListener('click', () => { if (photoResult) closeDialog(photoResult); });

    return App.dialog({
      title: 'Agregar firma',
      body,
      onOpen: (_b, close) => {
        closeDialog = close;
        requestAnimationFrame(resize);
      }
    }).then((v) => v || result || null);
  }

  App.Signature = { open, trimCanvas };
})();
