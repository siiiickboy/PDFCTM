/* =========================================================================
   PDFCTM · Editor de PDF
   - Editar textos existentes, agregar cuadros de texto, tapar zonas
   - Firmas (dibujadas o desde foto) e imágenes, movibles y redimensionables
   - Páginas: rotar, eliminar, insertar en blanco, mover, extraer, unir PDF
   - Funciona con mouse, dedo y lápiz (eventos de puntero)
   ========================================================================= */
(function () {
  'use strict';
  const App = window.App;
  const Conv = window.Conv;

  const state = {
    bytes: null,
    doc: null,
    fileName: 'documento.pdf',
    page: 1,
    total: 0,
    scale: 1,
    fitMode: true,
    guides: true,
    dirty: false,
    selected: null,
    pages: {},
    history: [],
    style: { fontFamily: 'Helvetica', fontSizePt: 11, bold: false, italic: false, color: '#111827', bgColor: '#ffffff', bgTransparent: false }
  };

  let root, tb, workspace, sheet, canvas, overlay, emptyBox, pageLabel, zoomLabel;

  /* -------------------------------------------------------------- Interfaz */
  function mount(el) {
    root = el;
    tb = App.ui.toolbar([
      { id: 'add-text', icon: 'textBox', text: 'Texto', label: 'Agregar cuadro de texto', onClick: addTextAtCenter, cls: 'tb-accent' },
      { id: 'patch', icon: 'patch', text: 'Tapar', label: 'Tapar una zona con un parche blanco', onClick: addPatch },
      { id: 'sign', icon: 'sign', text: 'Firmar', label: 'Agregar firma', onClick: addSignature },
      { id: 'image', icon: 'image', text: 'Imagen', label: 'Insertar imagen', onClick: addImage },
      { type: 'sep' },
      { type: 'select', id: 'font', label: 'Fuente', options: [{ value: 'Helvetica', label: 'Helvetica / Arial' }, { value: 'Times', label: 'Times New Roman' }, { value: 'Courier', label: 'Courier' }], onChange: (v) => format((b) => { b.fontFamily = v; }) },
      { type: 'number', id: 'size', label: 'Tamaño', value: 11, min: 6, max: 96, step: 1, onChange: (v) => format((b) => { b.fontSizePt = v; }) },
      { id: 'bold', icon: 'bold', label: 'Negrita', onClick: () => format((b) => { b.bold = !b.bold; }) },
      { id: 'italic', icon: 'italic', label: 'Cursiva', onClick: () => format((b) => { b.italic = !b.italic; }) },
      { type: 'color', id: 'color', icon: 'textColor', label: 'Color del texto', value: '#111827', onChange: (v) => format((b) => { b.color = v; }) },
      { type: 'color', id: 'bg', icon: 'fill', label: 'Color de fondo del bloque', value: '#ffffff', onChange: (v) => format((b) => { b.bgColor = v; b.bgTransparent = false; }) },
      { id: 'transp', icon: 'grid', label: 'Fondo transparente', onClick: () => format((b) => { b.bgTransparent = !b.bgTransparent; }) },
      { type: 'sep' },
      { id: 'guides', icon: 'guides', label: 'Mostrar u ocultar bordes editables', onClick: toggleGuides },
      { id: 'delete', icon: 'trash', label: 'Eliminar elemento seleccionado', onClick: deleteSelected, cls: 'tb-danger' }
    ]);
    tb.setActive('guides', true);
    tb.setDisabled('delete', true);

    workspace = App.el('div', { class: 'pdf-workspace' });
    const stage = App.el('div', { class: 'pdf-stage' });
    sheet = App.el('div', { class: 'pdf-sheet show-guides' });
    canvas = App.el('canvas');
    overlay = App.el('div', { class: 'pdf-overlay' });
    sheet.appendChild(canvas);
    sheet.appendChild(overlay);
    stage.appendChild(sheet);
    workspace.appendChild(stage);

    emptyBox = App.ui.emptyState({
      icon: 'filePdf', color: '#dc2626', title: 'Abre un PDF para editarlo',
      text: 'Toca un texto para cambiarlo, agrega cuadros de texto, firma, tapa zonas, inserta imágenes y organiza páginas.',
      actions: [
        { label: 'Abrir PDF', icon: 'open', primary: true, onClick: pickPdf },
        { label: 'Crear PDF en blanco', icon: 'plus', onClick: newBlank }
      ]
    });
    workspace.appendChild(emptyBox);

    const status = App.el('div', { class: 'statusbar' });
    const pg = App.el('div', { class: 'sb-group' });
    const btnPrev = App.el('button', { type: 'button', class: 'tb-btn', 'aria-label': 'Página anterior', html: App.icon('chevLeft', 18), onclick: () => gotoPage(state.page - 1) });
    pageLabel = App.el('span', { class: 'sb-label', text: '—' });
    const btnNext = App.el('button', { type: 'button', class: 'tb-btn', 'aria-label': 'Página siguiente', html: App.icon('chevRight', 18), onclick: () => gotoPage(state.page + 1) });
    pg.append(btnPrev, pageLabel, btnNext);
    const zm = App.el('div', { class: 'sb-group' });
    zoomLabel = App.el('span', { class: 'sb-label', text: '100%' });
    zm.append(
      App.el('button', { type: 'button', class: 'tb-btn', 'aria-label': 'Alejar', html: App.icon('zoomOut', 18), onclick: () => zoom(-0.15) }),
      zoomLabel,
      App.el('button', { type: 'button', class: 'tb-btn', 'aria-label': 'Acercar', html: App.icon('zoomIn', 18), onclick: () => zoom(0.15) }),
      App.el('button', { type: 'button', class: 'tb-btn', 'aria-label': 'Ajustar al ancho', html: App.icon('fit', 18), onclick: () => { state.fitMode = true; render(); } })
    );
    status.append(pg, zm);

    root.append(tb, workspace, status);

    // Interacción con la hoja
    workspace.addEventListener('pointerdown', (e) => {
      if (!sheet.contains(e.target)) clearSelection();
    });
    sheet.addEventListener('pointerdown', (e) => {
      if (e.target === sheet || e.target === canvas || e.target === overlay) clearSelection();
    });
    sheet.addEventListener('dblclick', (e) => {
      if (e.target === sheet || e.target === canvas || e.target === overlay) {
        const r = sheet.getBoundingClientRect();
        createTextBlock(Math.max(4, (e.clientX - r.left) / state.scale), Math.max(4, (e.clientY - r.top) / state.scale));
      }
    });
    document.addEventListener('keydown', (e) => {
      if (App.currentView() !== 'pdf') return;
      if (e.key !== 'Delete' && e.key !== 'Backspace') return;
      const a = document.activeElement;
      if (a && (a.isContentEditable || /INPUT|TEXTAREA|SELECT/.test(a.tagName))) return;
      const s = selectedEntity();
      if (s && (s.stamp || s.patch)) { e.preventDefault(); deleteSelected(); }
    });
    let resizeTimer;
    window.addEventListener('resize', () => {
      if (App.currentView() !== 'pdf' || !state.doc || !state.fitMode) return;
      clearTimeout(resizeTimer);
      resizeTimer = setTimeout(render, 200);
    });
    updateUi();
  }

  function setActions() {
    App.setActions([
      { icon: 'open', label: 'Abrir PDF', short: 'Abrir', onClick: pickPdf },
      { icon: 'pages', label: 'Páginas y más opciones', short: 'Más', onClick: moreMenu },
      { icon: 'download', label: 'Descargar PDF editado', short: 'Descargar', primary: true, onClick: download }
    ]);
    App.setDocName(state.doc ? state.fileName : 'Editor PDF');
    App.setDirtyBadge(state.dirty);
  }

  function updateUi() {
    const has = !!state.doc;
    emptyBox.hidden = has;
    sheet.parentElement.hidden = !has;
    pageLabel.textContent = has ? `Pág. ${state.page} de ${state.total}` : '—';
    zoomLabel.textContent = Math.round(state.scale * 100) + '%';
    App.$$('button, select, input, label', tb).forEach((b) => { if (b.tagName !== 'LABEL') b.disabled = !has; });
    tb.setDisabled('delete', !state.selected);
  }

  function markDirty() {
    state.dirty = true;
    App.setDirtyBadge(true);
  }

  /* -------------------------------------------------------------- Abrir */
  async function pickPdf() {
    const files = await App.pickFiles('application/pdf,.pdf');
    if (files[0]) await openFile(files[0]);
  }

  async function openFile(file) {
    if (App.fileKind(file) !== 'pdf') {
      App.toast('Ese archivo no es PDF. Lo abro en el editor que corresponde.', 'info');
      App.openFileInEditor(file);
      return;
    }
    if (state.dirty && !(await App.confirm('Tienes cambios sin descargar en el PDF actual. ¿Abrir otro de todas formas?', 'Abrir otro'))) return;
    await App.task('Abriendo PDF…', async () => {
      const buf = new Uint8Array(await file.arrayBuffer());
      await loadBytes(buf, file.name, true);
      App.toast('PDF listo. Toca cualquier texto para editarlo.', 'success');
    });
  }

  async function loadBytes(bytes, name, resetHistory) {
    await App.lib('pdfjs', 'pdflib');
    if (state.doc) { try { state.doc.destroy(); } catch (_) { /* nada */ } }
    state.bytes = bytes;
    state.fileName = name || state.fileName;
    state.doc = await window.pdfjsLib.getDocument({ data: bytes.slice() }).promise;
    state.total = state.doc.numPages;
    state.page = App.clamp(state.page, 1, state.total);
    if (resetHistory) { state.page = 1; state.history = []; state.dirty = false; state.fitMode = true; }
    state.pages = {};
    state.selected = null;
    setActions();
    updateUi();
    await render();
  }

  async function newBlank() {
    const v = await App.form('PDF en blanco', [
      { name: 'size', label: 'Tamaño de página', type: 'select', value: 'letter', options: Object.entries(Conv.PAGE_SIZES).map(([k, s]) => ({ value: k, label: s.label })) },
      { name: 'pages', label: 'Número de páginas', type: 'number', value: 1, min: 1, max: 50 }
    ], 'Crear');
    if (!v) return;
    await App.task('Creando PDF…', async () => {
      await App.lib('pdflib');
      const pdf = await window.PDFLib.PDFDocument.create();
      const s = Conv.PAGE_SIZES[v.size] || Conv.PAGE_SIZES.letter;
      for (let i = 0; i < App.clamp(v.pages || 1, 1, 50); i++) pdf.addPage([s.w, s.h]);
      await loadBytes(await pdf.save(), 'documento-nuevo.pdf', true);
    });
  }

  /* -------------------------------------------------------------- Render */
  async function render() {
    if (!state.doc) return;
    const page = await state.doc.getPage(state.page);
    const base = page.getViewport({ scale: 1 });
    if (state.fitMode) {
      const avail = workspace.clientWidth - (App.isSmall() ? 16 : 48);
      state.scale = App.clamp(avail / base.width, 0.35, 2.2);
    }
    const vp = page.getViewport({ scale: state.scale });
    const dpr = Math.min(window.devicePixelRatio || 1, 3);
    sheet.style.width = vp.width + 'px';
    sheet.style.height = vp.height + 'px';
    canvas.width = Math.floor(vp.width * dpr);
    canvas.height = Math.floor(vp.height * dpr);
    canvas.style.width = vp.width + 'px';
    canvas.style.height = vp.height + 'px';
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, vp.width, vp.height);
    if (state.renderTask) { try { state.renderTask.cancel(); } catch (_) { /* nada */ } }
    state.renderTask = page.render({ canvasContext: ctx, viewport: vp, annotationMode: window.pdfjsLib.AnnotationMode.ENABLE });
    try { await state.renderTask.promise; } catch (err) { if (err && err.name === 'RenderingCancelledException') return; throw err; }
    const data = await extractPage(page, state.page);
    renderOverlay(data);
    updateUi();
  }

  async function gotoPage(n) {
    if (!state.doc || n < 1 || n > state.total) return;
    clearSelection();
    state.page = n;
    workspace.scrollTop = 0;
    await render();
  }

  function zoom(delta) {
    if (!state.doc) return;
    state.fitMode = false;
    state.scale = App.clamp(Math.round((state.scale + delta) * 100) / 100, 0.35, 3);
    render();
  }

  function toggleGuides() {
    state.guides = !state.guides;
    sheet.classList.toggle('show-guides', state.guides);
    tb.setActive('guides', state.guides);
  }

  /* -------------------------------------------- Extracción de textos (pdf.js) */
  async function extractPage(page, num) {
    if (state.pages[num]) return state.pages[num];
    const vp = page.getViewport({ scale: 1 });
    // Si la página está rotada, el texto se transforma con la vista
    const tc = await page.getTextContent();
    const frags = [];
    for (const it of tc.items) {
      if (!it.str) continue;
      if (/^[_\-\s]+$/.test(it.str)) continue;
      const clean = it.str.replace(/^_+|_+$/g, '').trim();
      if (!clean) continue;
      const t = window.pdfjsLib.Util.transform(vp.transform, it.transform);
      if (Math.abs(t[1]) > Math.abs(t[0]) + 0.01) continue; // texto vertical: no se edita
      const fh = Math.hypot(t[2], t[3]) || 11;
      const lower = (it.fontName || '').toLowerCase();
      let fontObj = null;
      try { fontObj = page.commonObjs.has(it.fontName) ? page.commonObjs.get(it.fontName) : null; } catch (_) { fontObj = null; }
      const fname = ((fontObj && fontObj.name) || lower).toLowerCase();
      let family = 'Helvetica';
      if (/times|serif|georgia|garamond|cambria|caladea|book|palatino|minion|baskerville|didot|bodoni|century|constantia|tinos|roman|charter|cochin|perpetua|rockwell|bookman|schoolbook/.test(fname) && !/sans/.test(fname)) family = 'Times';
      else if (/courier|mono/.test(fname)) family = 'Courier';
      frags.push({
        text: clean, xPt: t[4], topPt: Math.max(0, t[5] - fh * 0.85),
        widthPt: it.width > 0 ? it.width : clean.length * fh * 0.52, heightPt: fh * 1.25,
        fontSizePt: Math.max(6, Math.round(fh * 10) / 10), fontFamily: family,
        bold: /bold|black|heavy/.test(fname), italic: /italic|oblique/.test(fname)
      });
    }
    frags.sort((a, b) => (Math.abs(a.topPt - b.topPt) <= 3.5 ? a.xPt - b.xPt : a.topPt - b.topPt));
    const lines = [];
    for (const f of frags) {
      const last = lines[lines.length - 1];
      if (last && Math.abs(last.topPt - f.topPt) <= 4.2) {
        const gap = f.xPt - (last.xPt + last.widthPt);
        if (gap <= 18) {
          last.text += (gap > 2.2 ? ' ' : '') + f.text;
          last.widthPt = Math.max(last.widthPt, f.xPt + f.widthPt - last.xPt);
          last.heightPt = Math.max(last.heightPt, f.heightPt);
          continue;
        }
      }
      lines.push(Object.assign({}, f));
    }
    const blocks = [];
    for (const l of lines) {
      const prev = blocks[blocks.length - 1];
      if (prev) {
        const step = l.topPt - (prev.topPt + prev.heightPt);
        if (Math.abs(prev.xPt - l.xPt) <= 10 && Math.abs(prev.fontSizePt - l.fontSizePt) <= 1.2 && step >= -3 && step <= prev.fontSizePt * 0.9 && prev.widthPt > 160) {
          prev.text += ' ' + l.text;
          prev.widthPt = Math.max(prev.widthPt, l.widthPt);
          prev.heightPt = l.topPt + l.heightPt - prev.topPt;
          prev.origWidthPt = prev.widthPt;
          prev.origHeightPt = prev.heightPt;
          continue;
        }
      }
      blocks.push({
        id: App.uid('txt'), isOriginal: true, isAnnotation: false, annotRect: null,
        origXPt: l.xPt, origTopPt: l.topPt, origWidthPt: l.widthPt, origHeightPt: l.heightPt,
        xPt: l.xPt, topPt: l.topPt, widthPt: l.widthPt, heightPt: l.heightPt,
        text: l.text, fontSizePt: l.fontSizePt, fontFamily: l.fontFamily, bold: l.bold, italic: l.italic,
        color: '#111827', bgColor: '#ffffff', bgTransparent: false, modified: false
      });
    }
    // Campos de formulario y anotaciones de texto
    const anns = await page.getAnnotations({ intent: 'display' });
    for (const a of anns) {
      const editable = a.subtype === 'FreeText' || a.subtype === 'Text' || (a.subtype === 'Widget' && a.fieldType === 'Tx');
      if (!editable || !a.rect) continue;
      const raw = (a.contentsObj && a.contentsObj.str) || a.contents || a.fieldValue || '';
      const txt = String(raw).replace(/^_+|_+$/g, '').trim();
      const isField = a.subtype === 'Widget';
      if (!txt && !isField) continue;
      const r = vp.convertToViewportRectangle(a.rect);
      const x = Math.min(r[0], r[2]), y = Math.min(r[1], r[3]);
      const w = Math.max(30, Math.abs(r[2] - r[0])), h = Math.max(14, Math.abs(r[3] - r[1]));
      blocks.push({
        id: App.uid('ann'), isOriginal: true, isAnnotation: true, annotRect: a.rect.slice(),
        origXPt: x, origTopPt: y, origWidthPt: w, origHeightPt: h, xPt: x, topPt: y, widthPt: w, heightPt: h,
        text: txt, fontSizePt: Math.min(14, Math.max(9, Math.round(h * 0.65))), fontFamily: 'Helvetica',
        bold: false, italic: false, color: '#111827', bgColor: '#ffffff', bgTransparent: false, modified: false, isField
      });
    }
    state.pages[num] = { blocks, patches: [], stamps: [], deletedOriginal: [], deletedAnnots: [], viewW: vp.width, viewH: vp.height };
    return state.pages[num];
  }

  /* -------------------------------------------------------- Capa editable */
  const fontCss = (f) => (f === 'Times' ? '"Times New Roman", Times, serif' : f === 'Courier' ? '"Courier New", Courier, monospace' : 'Helvetica, Arial, sans-serif');

  function renderOverlay(data) {
    overlay.innerHTML = '';
    const s = state.scale;

    data.patches.forEach((p) => {
      const el = App.el('div', { class: 'pdf-patch' + (state.selected === p.id ? ' is-selected' : ''), 'data-id': p.id });
      place(el, p);
      const handle = App.el('div', { class: 'pdf-resize', title: 'Cambiar tamaño' });
      el.appendChild(handle);
      el.addEventListener('pointerdown', (e) => {
        if (e.target === handle) return;
        e.preventDefault(); e.stopPropagation();
        select(p.id);
        drag(e, p, el);
      });
      handle.addEventListener('pointerdown', (e) => {
        e.preventDefault(); e.stopPropagation();
        select(p.id);
        resize(e, p, el, false);
      });
      overlay.appendChild(el);
    });

    data.stamps.forEach((st) => {
      const el = App.el('div', { class: 'pdf-stamp' + (state.selected === st.id ? ' is-selected' : ''), 'data-id': st.id });
      place(el, st);
      el.appendChild(App.el('img', { src: st.dataUrl, alt: st.kind === 'sig' ? 'Firma' : 'Imagen', draggable: 'false' }));
      const handle = App.el('div', { class: 'pdf-resize', title: 'Cambiar tamaño' });
      el.appendChild(handle);
      el.addEventListener('pointerdown', (e) => {
        if (e.target === handle) return;
        e.preventDefault(); e.stopPropagation();
        select(st.id);
        drag(e, st, el);
      });
      handle.addEventListener('pointerdown', (e) => {
        e.preventDefault(); e.stopPropagation();
        select(st.id);
        resize(e, st, el, true);
      });
      overlay.appendChild(el);
    });

    // Máscaras: tapan el texto original (con el color real del fondo) cuando se edita
    data.deletedOriginal.forEach((b) => {
      if (b.isAnnotation) return;
      const m = App.el('div', { class: 'pdf-mask' });
      const mr = maskRect(b);
      m.style.left = mr.x * s + 'px';
      m.style.top = mr.top * s + 'px';
      m.style.width = mr.w * s + 'px';
      m.style.height = mr.h * s + 'px';
      m.style.background = b.maskColor || '#ffffff';
      overlay.appendChild(m);
    });
    data.blocks.forEach((b) => {
      if (!b.isOriginal) return;
      if (!b.sampled) sampleColors(b);
      const m = App.el('div', { class: 'pdf-mask' });
      const mr = maskRect(b);
      m.style.left = mr.x * s + 'px';
      m.style.top = mr.top * s + 'px';
      m.style.width = mr.w * s + 'px';
      m.style.height = mr.h * s + 'px';
      m.style.background = b.maskColor || '#ffffff';
      m.hidden = !b.modified;
      b._mask = m;
      overlay.appendChild(m);
    });

    data.blocks.forEach((b) => {
      const el = App.el('div', { class: 'pdf-text' + (b.modified ? ' is-modified' : '') + (state.selected === b.id ? ' is-selected' : ''), 'data-id': b.id });
      el.style.left = b.xPt * s + 'px';
      el.style.top = b.topPt * s + 'px';
      el.style.minWidth = Math.max(20, b.widthPt * s) + 'px';
      if (b.boxW) { el.style.width = b.boxW * s + 'px'; el.style.minWidth = '0'; }
      else if (wrapsByWidth(b)) el.style.maxWidth = (b.widthPt + 12) * s + 'px';
      if (b.isAnnotation) el.style.minHeight = b.heightPt * s + 'px';
      applyBlockStyle(el, b, false);
      const handle = App.el('div', { class: 'pdf-handle', contenteditable: 'false', html: App.icon('grid', 12), title: 'Arrastra para mover' });
      const textEl = App.el('div', { class: 'pdf-text-content', contenteditable: 'true', spellcheck: 'false', text: b.text });
      // Manija para estirar o achicar el ancho del cuadro de texto
      const stretch = App.el('div', { class: 'pdf-stretch', contenteditable: 'false', title: 'Arrastra para cambiar el ancho' });
      el.append(handle, textEl, stretch);
      stretch.addEventListener('pointerdown', (e) => {
        e.preventDefault(); e.stopPropagation();
        select(b.id);
        const startW = b.boxW || el.offsetWidth / state.scale;
        App.ui.drag(e, (dx) => {
          b.boxW = Math.max(16, startW + dx / state.scale);
          el.style.width = b.boxW * state.scale + 'px';
          el.style.minWidth = '0';
          el.style.maxWidth = 'none';
          if (b.isOriginal && !b.modified) { b.modified = true; el.classList.add('is-modified'); applyBlockStyle(el, b, true); }
          markDirty();
        });
      });
      textEl.addEventListener('focus', () => {
        select(b.id);
        el.classList.add('is-editing');
        applyBlockStyle(el, b, true);
      });
      textEl.addEventListener('blur', () => {
        el.classList.remove('is-editing');
        applyBlockStyle(el, b, false);
      });
      textEl.addEventListener('input', () => {
        b.text = textEl.innerText.replace(/\n$/, '');
        b.modified = true;
        el.classList.add('is-modified');
        applyBlockStyle(el, b, true);
        markDirty();
      });
      textEl.addEventListener('paste', (e) => {
        e.preventDefault();
        const t = (e.clipboardData || window.clipboardData).getData('text/plain');
        document.execCommand('insertText', false, t);
      });
      el.addEventListener('pointerdown', (e) => { e.stopPropagation(); if (state.selected !== b.id) select(b.id); });
      handle.addEventListener('pointerdown', (e) => {
        e.preventDefault(); e.stopPropagation();
        select(b.id);
        drag(e, b, el);
      });
      overlay.appendChild(el);
    });
  }

  /** Los párrafos de varias líneas mantienen su ancho; las líneas sueltas pueden crecer hacia la derecha */
  function wrapsByWidth(b) {
    if (!b.isOriginal) return false;
    return b.widthPt > 160 && b.origHeightPt > b.fontSizePt * 1.25 * 1.6;
  }

  function place(el, it) {
    const s = state.scale;
    el.style.left = it.xPt * s + 'px';
    el.style.top = it.topPt * s + 'px';
    el.style.width = it.widthPt * s + 'px';
    el.style.height = it.heightPt * s + 'px';
  }

  /** Zona que ocupa el texto original (ajustada a las letras para no tapar líneas de tablas) */
  function maskRect(b) {
    const fh = b.origHeightPt / 1.25;
    return { x: b.origXPt - 1, top: b.origTopPt + fh * 0.04, w: b.origWidthPt + 2, h: b.origHeightPt - fh * 0.2 };
  }

  /** Lee del dibujo de la página el color de fondo y el color de la letra de un bloque */
  function sampleColors(b) {
    b.sampled = true;
    try {
      const ctx = canvas.getContext('2d', { willReadFrequently: true });
      const k = canvas.width / (parseFloat(canvas.style.width) || canvas.width) * state.scale;
      const mr = maskRect(b);
      const x = Math.max(0, Math.floor(mr.x * k));
      const y = Math.max(0, Math.floor(mr.top * k));
      const w = Math.min(canvas.width - x, Math.ceil(mr.w * k));
      const h = Math.min(canvas.height - y, Math.ceil(mr.h * k));
      if (w < 2 || h < 2) return;
      const d = ctx.getImageData(x, y, w, h).data;
      const bins = {};
      const step = Math.max(1, Math.floor((w * h) / 6000)) * 4;
      for (let i = 0; i < d.length; i += step) {
        let r = d[i], g = d[i + 1], bl = d[i + 2];
        if (d[i + 3] < 128) { r = 255; g = 255; bl = 255; }
        const key = (r >> 4) + ',' + (g >> 4) + ',' + (bl >> 4);
        const e = bins[key] || (bins[key] = { n: 0, r: 0, g: 0, b: 0 });
        e.n++; e.r += r; e.g += g; e.b += bl;
      }
      const list = Object.values(bins).map((e) => ({ n: e.n, c: [e.r / e.n, e.g / e.n, e.b / e.n] })).sort((a, c) => c.n - a.n);
      if (!list.length) return;
      const bg = list[0].c;
      const dist = (a, c) => Math.hypot(a[0] - c[0], a[1] - c[1], a[2] - c[2]);
      const fg = list.find((e) => dist(e.c, bg) > 120);
      const hex = (c) => '#' + c.map((v) => Math.round(v).toString(16).padStart(2, '0')).join('');
      b.maskColor = hex(bg);
      if (!b.modified) {
        b.bgColor = hex(bg);
        if (fg) b.color = hex(fg.c);
      }
    } catch (_) { /* página sin acceso a píxeles: se usa blanco */ }
  }

  function applyBlockStyle(el, b, editing) {
    el.style.fontFamily = fontCss(b.fontFamily);
    el.style.fontSize = b.fontSizePt * state.scale + 'px';
    el.style.fontWeight = b.bold ? '700' : '400';
    el.style.fontStyle = b.italic ? 'italic' : 'normal';
    const visible = editing || b.modified || !b.isOriginal;
    el.style.color = visible ? b.color : 'transparent';
    el.style.backgroundColor = visible ? (b.bgTransparent ? 'transparent' : (b.bgColor || '#ffffff')) : 'transparent';
    if (b._mask) b._mask.hidden = !(editing || b.modified);
  }

  function drag(e, item, el) {
    const ox = item.xPt, oy = item.topPt;
    App.ui.drag(e, (dx, dy) => {
      item.xPt = Math.max(0, ox + dx / state.scale);
      item.topPt = Math.max(0, oy + dy / state.scale);
      el.style.left = item.xPt * state.scale + 'px';
      el.style.top = item.topPt * state.scale + 'px';
      if ('modified' in item) item.modified = true;
      markDirty();
    });
  }

  function resize(e, item, el, keepRatio) {
    const ow = item.widthPt, oh = item.heightPt;
    const ratio = item.aspectRatio || ow / Math.max(1, oh);
    App.ui.drag(e, (dx, dy) => {
      item.widthPt = Math.max(12, ow + dx / state.scale);
      item.heightPt = keepRatio ? Math.max(8, item.widthPt / ratio) : Math.max(8, oh + dy / state.scale);
      el.style.width = item.widthPt * state.scale + 'px';
      el.style.height = item.heightPt * state.scale + 'px';
      markDirty();
    });
  }

  /* ------------------------------------------------------- Selección */
  function selectedEntity() {
    const d = state.pages[state.page];
    if (!d || !state.selected) return null;
    return {
      data: d,
      text: d.blocks.find((b) => b.id === state.selected),
      patch: d.patches.find((p) => p.id === state.selected),
      stamp: d.stamps.find((s) => s.id === state.selected),
      el: overlay.querySelector(`[data-id="${state.selected}"]`)
    };
  }

  function select(id) {
    state.selected = id;
    App.$$('.is-selected', overlay).forEach((n) => n.classList.remove('is-selected'));
    const s = selectedEntity();
    if (s && s.el) s.el.classList.add('is-selected');
    syncToolbar(s && s.text);
    tb.setDisabled('delete', false);
  }

  function clearSelection() {
    state.selected = null;
    const a = document.activeElement;
    if (a && overlay.contains(a)) a.blur();
    App.$$('.is-selected, .is-editing', overlay).forEach((n) => n.classList.remove('is-selected', 'is-editing'));
    syncToolbar(null);
    tb.setDisabled('delete', true);
  }

  function syncToolbar(b) {
    const st = b || state.style;
    tb.refs.font.value = st.fontFamily;
    tb.refs.size.setValue(Math.round(st.fontSizePt));
    tb.refs.color.setColor(st.color);
    tb.refs.bg.setColor(st.bgColor || '#ffffff');
    tb.setActive('bold', st.bold);
    tb.setActive('italic', st.italic);
    tb.setActive('transp', st.bgTransparent);
  }

  function format(fn) {
    const s = selectedEntity();
    if (s && s.text && s.el) {
      fn(s.text);
      s.text.modified = true;
      if (s.text.isOriginal) s.text.bgTransparent = s.text.bgTransparent && true;
      s.el.classList.add('is-modified');
      applyBlockStyle(s.el, s.text, true);
      syncToolbar(s.text);
      markDirty();
    } else {
      fn(state.style);
      syncToolbar(null);
      App.toast('Estilo aplicado a los próximos cuadros de texto.', 'info');
    }
  }

  /* ------------------------------------------------------- Agregar */
  function visibleCenterPt() {
    const r = sheet.getBoundingClientRect();
    const wr = workspace.getBoundingClientRect();
    const cx = (Math.max(r.left, wr.left) + Math.min(r.right, wr.right)) / 2 - r.left;
    const cy = (Math.max(r.top, wr.top) + Math.min(r.bottom, wr.bottom)) / 2 - r.top;
    return { x: Math.max(10, cx / state.scale), y: Math.max(10, cy / state.scale) };
  }

  function addTextAtCenter() {
    if (!state.doc) return;
    const c = visibleCenterPt();
    createTextBlock(Math.max(10, c.x - 70), c.y);
  }

  function createTextBlock(x, y) {
    const d = state.pages[state.page];
    if (!d) return;
    const st = state.style;
    const b = {
      id: App.uid('new'), isOriginal: false, isAnnotation: false, annotRect: null,
      origXPt: x, origTopPt: y, origWidthPt: 140, origHeightPt: 20, xPt: x, topPt: y, widthPt: 140, heightPt: 20,
      text: 'Escribe aquí…', fontSizePt: st.fontSizePt, fontFamily: st.fontFamily, bold: st.bold, italic: st.italic,
      color: st.color, bgColor: st.bgColor, bgTransparent: st.bgTransparent, modified: true
    };
    d.blocks.push(b);
    state.selected = b.id;
    markDirty();
    renderOverlay(d);
    const el = overlay.querySelector(`[data-id="${b.id}"] .pdf-text-content`);
    if (el) {
      el.focus();
      const range = document.createRange();
      range.selectNodeContents(el);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
    }
    syncToolbar(b);
    tb.setDisabled('delete', false);
  }

  function addPatch() {
    const d = state.pages[state.page];
    if (!d) return;
    const c = visibleCenterPt();
    const p = { id: App.uid('patch'), xPt: c.x - 80, topPt: c.y - 13, widthPt: 160, heightPt: 26 };
    d.patches.push(p);
    state.selected = p.id;
    markDirty();
    renderOverlay(d);
    select(p.id);
    App.toast('Parche blanco agregado. Muévelo y ajusta su tamaño desde la esquina.', 'info');
  }

  async function addSignature() {
    if (!state.doc) return;
    const sig = await App.Signature.open();
    if (!sig) return;
    addStamp(sig.dataUrl, sig.aspectRatio, 'sig', 140);
    App.toast('Firma agregada. Arrástrala a su lugar y ajusta el tamaño desde la esquina.', 'success');
  }

  async function addImage() {
    if (!state.doc) return;
    const files = await App.pickFiles('image/*');
    if (!files[0]) return;
    const norm = await App.normalizeImage(await App.readAsDataURL(files[0]), 2000, false);
    addStamp(norm.dataUrl, norm.width / norm.height, 'img', 200);
  }

  function addStamp(dataUrl, ratio, kind, widthPt) {
    const d = state.pages[state.page];
    const c = visibleCenterPt();
    const w = Math.min(widthPt, d.viewW * 0.6);
    const h = Math.max(12, w / Math.max(0.2, ratio));
    const st = { id: App.uid(kind), kind, dataUrl, aspectRatio: ratio, xPt: Math.max(4, c.x - w / 2), topPt: Math.max(4, c.y - h / 2), widthPt: w, heightPt: h };
    d.stamps.push(st);
    markDirty();
    renderOverlay(d);
    select(st.id);
  }

  function deleteSelected() {
    const s = selectedEntity();
    if (!s) return;
    const d = s.data;
    if (s.text) {
      if (s.text.isOriginal) {
        if (s.text.isAnnotation && s.text.annotRect) d.deletedAnnots.push(s.text.annotRect);
        else d.deletedOriginal.push(s.text);
      }
      d.blocks = d.blocks.filter((b) => b.id !== s.text.id);
    } else if (s.patch) d.patches = d.patches.filter((p) => p.id !== s.patch.id);
    else if (s.stamp) d.stamps = d.stamps.filter((p) => p.id !== s.stamp.id);
    clearSelection();
    markDirty();
    renderOverlay(d);
  }

  /* ------------------------------------------- Aplicar ediciones (pdf-lib) */
  function hexRgb(h) {
    const n = parseInt((h || '#111827').replace('#', ''), 16);
    return window.PDFLib.rgb(((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255);
  }

  function wrap(text, font, size, maxW) {
    const out = [];
    text.split('\n').forEach((para) => {
      if (!para.trim()) { out.push(''); return; }
      let cur = '';
      para.split(/\s+/).forEach((w) => {
        const cand = cur ? cur + ' ' + w : w;
        if (font.widthOfTextAtSize(cand, size) <= maxW || !cur) cur = cand;
        else { out.push(cur); cur = w; }
      });
      if (cur) out.push(cur);
    });
    return out;
  }

  /** Devuelve los bytes del PDF con todas las ediciones aplicadas */
  async function bake() {
    await App.lib('pdflib');
    const { PDFDocument, StandardFonts, PDFName, PDFArray, rgb } = window.PDFLib;
    const pdf = await PDFDocument.load(state.bytes, { ignoreEncryption: true });
    const F = {};
    const fontsFor = async (fam) => {
      if (F[fam]) return F[fam];
      const map = {
        Helvetica: [StandardFonts.Helvetica, StandardFonts.HelveticaBold, StandardFonts.HelveticaOblique, StandardFonts.HelveticaBoldOblique],
        Times: [StandardFonts.TimesRoman, StandardFonts.TimesRomanBold, StandardFonts.TimesRomanItalic, StandardFonts.TimesRomanBoldItalic],
        Courier: [StandardFonts.Courier, StandardFonts.CourierBold, StandardFonts.CourierOblique, StandardFonts.CourierBoldOblique]
      }[fam] || null;
      const m = map || [StandardFonts.Helvetica, StandardFonts.HelveticaBold, StandardFonts.HelveticaOblique, StandardFonts.HelveticaBoldOblique];
      F[fam] = { normal: await pdf.embedFont(m[0]), bold: await pdf.embedFont(m[1]), italic: await pdf.embedFont(m[2]), boldItalic: await pdf.embedFont(m[3]) };
      return F[fam];
    };
    const pages = pdf.getPages();
    for (let i = 0; i < pages.length; i++) {
      const d = state.pages[i + 1];
      if (!d) continue;
      const page = pages[i];
      const rotation = page.getRotation().angle % 360;
      const { width: pw, height: ph } = page.getSize();
      // Conversión de coordenadas de la vista (arriba-izquierda) a PDF según rotación
      const toPdf = (x, top, w, h) => {
        if (rotation === 90) return { x: top, y: x, w: h, h: w, rot: 90 };
        if (rotation === 180) return { x: pw - x - w, y: top, w, h, rot: 180 };
        if (rotation === 270) return { x: pw - top - h, y: ph - x - w, w: h, h: w, rot: 270 };
        return { x, y: ph - top - h, w, h, rot: 0 };
      };

      // Quitar anotaciones de texto editadas o eliminadas
      const targets = d.deletedAnnots.slice();
      d.blocks.forEach((b) => { if (b.isAnnotation && b.modified && b.annotRect) targets.push(b.annotRect); });
      if (targets.length) {
        const annots = page.node.lookup(PDFName.of('Annots'));
        if (annots instanceof PDFArray) {
          const keep = [];
          for (let k = 0; k < annots.size(); k++) {
            const ref = annots.get(k);
            const dict = pdf.context.lookup(ref);
            if (!dict || typeof dict.lookup !== 'function') { keep.push(ref); continue; }
            const sub = String(dict.lookup(PDFName.of('Subtype')) || '');
            let ft = dict.lookup(PDFName.of('FT'));
            if (!ft) { const par = dict.lookup(PDFName.of('Parent')); if (par && par.lookup) ft = par.lookup(PDFName.of('FT')); }
            const isText = sub === '/FreeText' || sub === '/Text' || (sub === '/Widget' && String(ft || '') === '/Tx');
            if (!isText) { keep.push(ref); continue; }
            const rect = dict.lookup(PDFName.of('Rect'));
            let hit = false;
            if (rect instanceof PDFArray && rect.size() === 4) {
              const r = [0, 1, 2, 3].map((q) => rect.get(q).asNumber());
              hit = targets.some((t) => t.every((v, q) => Math.abs(v - r[q]) < 3));
            }
            if (!hit) keep.push(ref);
          }
          const arr = PDFArray.withContext(pdf.context);
          keep.forEach((r) => arr.push(r));
          page.node.set(PDFName.of('Annots'), arr);
        }
      }

      const white = (x, top, w, h, color) => {
        const r = toPdf(x, top, w, h);
        page.drawRectangle({ x: r.x, y: r.y, width: r.w, height: r.h, color: color ? hexRgb(color) : rgb(1, 1, 1) });
      };
      const cover = (b) => { const m = maskRect(b); white(m.x, m.top, m.w, m.h, b.maskColor); };
      d.deletedOriginal.forEach((b) => { if (!b.isAnnotation) cover(b); });
      d.blocks.forEach((b) => { if (b.isOriginal && b.modified && !b.isAnnotation) cover(b); });
      d.patches.forEach((p) => white(p.xPt, p.topPt, p.widthPt, p.heightPt));

      for (const b of d.blocks) {
        if (!b.modified && b.isOriginal) continue;
        const text = Conv.winAnsi(b.text || '');
        if (!text.trim()) continue;
        const fam = await fontsFor(b.fontFamily);
        const font = b.bold && b.italic ? fam.boldItalic : b.bold ? fam.bold : b.italic ? fam.italic : fam.normal;
        const size = b.fontSizePt;
        const lh = size * 1.22;
        const maxW = b.boxW ? Math.max(10, b.boxW - 6) : (wrapsByWidth(b) ? b.widthPt + 12 : Math.max(60, d.viewW - b.xPt - 8));
        const lines = wrap(text, font, size, maxW);
        if (!b.bgTransparent && (!b.isOriginal || (b.bgColor && b.maskColor && b.bgColor.toLowerCase() !== b.maskColor.toLowerCase()))) {
          const boxH = lines.length * lh + 2;
          const boxW = Math.max(b.isOriginal ? 0 : b.widthPt, ...lines.map((l) => font.widthOfTextAtSize(l, size) + 6));
          const r = toPdf(b.xPt - 1, b.topPt, boxW, boxH);
          page.drawRectangle({ x: r.x, y: r.y, width: r.w, height: r.h, color: hexRgb(b.bgColor || '#ffffff') });
        }
        lines.forEach((ln, k) => {
          const baseTop = b.topPt + size * 0.95 + k * lh; // línea base en coordenadas de vista
          const left = b.xPt + 2;
          let x, y;
          if (rotation === 90) { x = baseTop; y = left; }
          else if (rotation === 180) { x = pw - left; y = baseTop; }
          else if (rotation === 270) { x = pw - baseTop; y = ph - left; }
          else { x = left; y = ph - baseTop; }
          page.drawText(ln, { x, y, size, font, color: hexRgb(b.color), rotate: window.PDFLib.degrees(rotation) });
        });
      }

      for (const st of d.stamps) {
        const bytes = App.dataUrlToBytes(st.dataUrl);
        const img = /^data:image\/png/i.test(st.dataUrl) ? await pdf.embedPng(bytes) : await pdf.embedJpg(bytes);
        const r = toPdf(st.xPt, st.topPt, st.widthPt, st.heightPt);
        if (rotation === 0) page.drawImage(img, { x: r.x, y: r.y, width: st.widthPt, height: st.heightPt });
        else {
          // Ubica la esquina de origen según la rotación de la página
          // (esquina inferior izquierda de la imagen tal como se ve en pantalla)
          const bottom = st.topPt + st.heightPt;
          let x = r.x, y = r.y;
          if (rotation === 90) { x = bottom; y = st.xPt; }
          else if (rotation === 180) { x = pw - st.xPt; y = bottom; }
          else if (rotation === 270) { x = pw - bottom; y = ph - st.xPt; }
          page.drawImage(img, { x, y, width: st.widthPt, height: st.heightPt, rotate: window.PDFLib.degrees(rotation) });
        }
      }
    }
    return pdf.save();
  }

  async function download() {
    if (!state.doc) { App.toast('Primero abre un PDF.', 'warning'); return; }
    await App.task('Generando PDF…', async () => {
      const bytes = await bake();
      const name = App.safeFileName(App.baseName(state.fileName)) + (state.dirty ? '-editado' : '') + '.pdf';
      App.download(bytes, name, App.MIME.pdf);
      App.toast('¡Listo! PDF descargado. Si PDFCTM te ayudó, puedes apoyar el proyecto.', 'success', { label: 'Apoyar', onClick: App.openDonate });
    });
  }

  /* -------------------------------------------- Operaciones de páginas */
  async function pageOp(label, fn) {
    if (!state.doc) return;
    await App.task(label, async () => {
      const baked = await bake();
      state.history.push({ bytes: state.bytes, page: state.page });
      if (state.history.length > 10) state.history.shift();
      const pdf = await window.PDFLib.PDFDocument.load(baked, { ignoreEncryption: true });
      const result = await fn(pdf);
      const out = await pdf.save();
      if (result && result.page) state.page = result.page;
      await loadBytes(out, state.fileName, false);
      markDirty();
    });
  }

  function moreMenu() {
    const has = !!state.doc;
    App.actionSheet('Opciones del PDF', [
      { header: 'Páginas' },
      { icon: 'rotate', label: 'Rotar página actual', sub: '90° a la derecha', disabled: !has, onClick: () => pageOp('Rotando…', (pdf) => { const p = pdf.getPage(state.page - 1); p.setRotation(window.PDFLib.degrees((p.getRotation().angle + 90) % 360)); }) },
      { icon: 'plus', label: 'Insertar página en blanco', sub: 'Después de la actual', disabled: !has, onClick: () => pageOp('Insertando…', (pdf) => { const p = pdf.getPage(state.page - 1); const { width, height } = p.getSize(); pdf.insertPage(state.page, [width, height]); return { page: state.page + 1 }; }) },
      { icon: 'chevLeft', label: 'Mover página antes', disabled: !has || state.page <= 1, onClick: () => pageOp('Moviendo…', async (pdf) => movePage(pdf, state.page - 1, state.page - 2)) },
      { icon: 'chevRight', label: 'Mover página después', disabled: !has || state.page >= state.total, onClick: () => pageOp('Moviendo…', async (pdf) => movePage(pdf, state.page - 1, state.page)) },
      { icon: 'trash', label: 'Eliminar página actual', danger: true, disabled: !has || state.total <= 1, onClick: async () => { if (await App.confirm(`¿Eliminar la página ${state.page}?`, 'Eliminar', true)) pageOp('Eliminando…', (pdf) => { pdf.removePage(state.page - 1); return { page: Math.max(1, state.page - 1) }; }); } },
      { icon: 'download', label: 'Extraer página actual', sub: 'Descarga solo esta página como PDF', disabled: !has, onClick: extractCurrent },
      { icon: 'merge', label: 'Unir con otros PDF', sub: 'Se agregan al final', disabled: !has, onClick: mergeOthers },
      { icon: 'undo', label: 'Deshacer última operación de páginas', disabled: !state.history.length, onClick: undoPages },
      { header: 'Convertir este PDF' },
      { icon: 'fileText', label: 'A Word (.docx)', disabled: !has, onClick: () => convertTo('docx') },
      { icon: 'fileSheet', label: 'A Excel (.xlsx)', disabled: !has, onClick: () => convertTo('xlsx') },
      { icon: 'fileSlides', label: 'A PowerPoint (.pptx)', disabled: !has, onClick: () => convertTo('pptx') },
      { icon: 'image', label: 'A imágenes PNG (.zip)', disabled: !has, onClick: () => convertTo('png') },
      { icon: 'fileText', label: 'Abrir como documento editable', sub: 'Lo pasa al editor de documentos', disabled: !has, onClick: openInWord }
    ]);
  }

  async function movePage(pdf, from, to) {
    const [copy] = await pdf.copyPages(pdf, [from]);
    pdf.removePage(from);
    pdf.insertPage(to, copy);
    return { page: to + 1 };
  }

  async function extractCurrent() {
    await App.task('Extrayendo…', async () => {
      const baked = await bake();
      const src = await window.PDFLib.PDFDocument.load(baked, { ignoreEncryption: true });
      const out = await window.PDFLib.PDFDocument.create();
      const [p] = await out.copyPages(src, [state.page - 1]);
      out.addPage(p);
      App.download(await out.save(), `${App.safeFileName(App.baseName(state.fileName))}-pagina-${state.page}.pdf`, App.MIME.pdf);
    });
  }

  async function mergeOthers() {
    const files = await App.pickFiles('application/pdf,.pdf', true);
    if (!files.length) return;
    await pageOp('Uniendo PDF…', async (pdf) => {
      for (const f of files) {
        const src = await window.PDFLib.PDFDocument.load(new Uint8Array(await f.arrayBuffer()), { ignoreEncryption: true });
        const pages = await pdf.copyPages(src, src.getPageIndices());
        pages.forEach((p) => pdf.addPage(p));
      }
    });
    App.toast(`Se agregaron ${files.length} PDF al final.`, 'success');
  }

  async function undoPages() {
    const last = state.history.pop();
    if (!last) return;
    await App.task('Deshaciendo…', async () => {
      state.page = last.page;
      await loadBytes(last.bytes, state.fileName, false);
    });
  }

  async function convertTo(target) {
    let pptMode = 'image';
    if (target === 'pptx') {
      const v = await App.form('PDF a PowerPoint', [{
        name: 'mode', label: 'Modo', type: 'select', value: 'image',
        options: [{ value: 'image', label: 'Idéntico (cada página como imagen)' }, { value: 'editable', label: 'Editable (textos e imágenes separados)' }]
      }], 'Convertir');
      if (!v) return;
      pptMode = v.mode;
    }
    await App.task('Convirtiendo…', async () => {
      const bytes = state.dirty ? await bake() : state.bytes;
      const bundle = { name: state.fileName, kind: 'pdf', pdfBytes: bytes };
      const r = await Conv.exportBundle(bundle, target, { pptMode, onProgress: (n, t) => App.busyText(`Procesando página ${n} de ${t}…`) });
      App.download(r.blob, r.fileName);
      App.toast('Conversión lista: ' + r.fileName, 'success');
    });
  }

  async function openInWord() {
    const bytes = state.dirty ? await App.task('Preparando…', bake) : state.bytes;
    if (!bytes) return;
    App.go('word', null, { bundle: { name: state.fileName, kind: 'pdf', pdfBytes: bytes } });
  }

  /* -------------------------------------------------------- Registro */
  App.registerView('pdf', {
    title: 'Editor PDF',
    mount,
    async show(params, payload) {
      setActions();
      if (payload && payload.file) await openFile(payload.file);
      else if (payload && payload.bytes) await App.task('Abriendo PDF…', () => loadBytes(payload.bytes, payload.name || 'documento.pdf', true));
      else if (state.doc && state.fitMode) render();
    },
    isDirty: () => state.dirty,
    unsafeToLeave: () => state.dirty,
    onDrop(files) {
      const f = files[0];
      if (App.fileKind(f) === 'pdf') { openFile(f); return true; }
      if (App.fileKind(f) === 'image' && state.doc) {
        App.readAsDataURL(f).then((u) => App.normalizeImage(u, 2000, false)).then((n) => addStamp(n.dataUrl, n.width / n.height, 'img', 200));
        return true;
      }
      return false;
    }
  });
})();
