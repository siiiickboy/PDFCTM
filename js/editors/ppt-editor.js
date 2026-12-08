/* =========================================================================
   PDFCTM · Editor de presentaciones (estilo PowerPoint)
   - Diapositivas con diseños (título, contenido, dos columnas, en blanco)
   - Cuadros de texto, formas, líneas, imágenes y tablas: mover, cambiar
     tamaño, colores, alineación, traer al frente / enviar atrás
   - Temas de color, fondo por diapositiva, notas del orador
   - Modo presentar a pantalla completa (toque, flechas o deslizar)
   - Abre .pptx, PDF, Word, Excel e imágenes — guarda .pptx y .pdf
   ========================================================================= */
(function () {
  'use strict';
  const App = window.App;
  const Conv = window.Conv;

  const THEMES = [
    { id: 'claro', name: 'Claro', bg: '#ffffff', title: '#0f172a', text: '#334155', accent: '#2563eb' },
    { id: 'oscuro', name: 'Oscuro', bg: '#0f172a', title: '#f8fafc', text: '#cbd5e1', accent: '#38bdf8' },
    { id: 'azul', name: 'Azul', bg: '#1e3a8a', title: '#ffffff', text: '#dbeafe', accent: '#fbbf24' },
    { id: 'verde', name: 'Verde', bg: '#f0fdf4', title: '#14532d', text: '#166534', accent: '#16a34a' },
    { id: 'naranjo', name: 'Naranjo', bg: '#fff7ed', title: '#7c2d12', text: '#9a3412', accent: '#ea580c' },
    { id: 'grafito', name: 'Grafito', bg: '#27272a', title: '#fafafa', text: '#d4d4d8', accent: '#f43f5e' }
  ];

  const state = {
    deck: null, name: 'Presentación sin título', cur: 0, sel: null, editing: null, dirty: false, loaded: false,
    theme: THEMES[0], undo: [], redo: []
  };
  let root, tb, stageWrap, slideEl, thumbs, notesBox, emptyBox, saveTimer, thumbTimer;

  /* ------------------------------------------------------------ Interfaz */
  function mount(el) {
    root = el;
    tb = App.ui.toolbar([
      { id: 'undo', icon: 'undo', label: 'Deshacer', onClick: undo },
      { id: 'redo', icon: 'redo', label: 'Rehacer', onClick: redo },
      { type: 'sep' },
      { id: 'newslide', icon: 'plus', text: 'Diapositiva', label: 'Nueva diapositiva', onClick: newSlideMenu, cls: 'tb-accent' },
      { id: 'text', icon: 'textBox', label: 'Cuadro de texto', onClick: () => addText() },
      { id: 'shape', icon: 'square', label: 'Forma', onClick: shapeMenu },
      { id: 'image', icon: 'image', label: 'Imagen', onClick: addImage },
      { id: 'table', icon: 'table', label: 'Tabla', onClick: addTable },
      { type: 'sep' },
      { type: 'number', id: 'size', label: 'Tamaño de letra', value: 20, min: 6, max: 160, step: 2, onChange: (v) => setStyle('size', v) },
      { id: 'bold', icon: 'bold', label: 'Negrita', onClick: () => toggle('bold') },
      { id: 'italic', icon: 'italic', label: 'Cursiva', onClick: () => toggle('italic') },
      { id: 'underline', icon: 'underline', label: 'Subrayado', onClick: () => toggle('underline') },
      { type: 'color', id: 'color', icon: 'textColor', label: 'Color de texto', value: '#0f172a', onChange: (v) => setStyle('color', v) },
      { id: 'left', icon: 'alignLeft', label: 'Alinear a la izquierda', onClick: () => setStyle('align', 'left') },
      { id: 'center', icon: 'alignCenter', label: 'Centrar', onClick: () => setStyle('align', 'center') },
      { id: 'right', icon: 'alignRight', label: 'Alinear a la derecha', onClick: () => setStyle('align', 'right') },
      { type: 'color', id: 'fill', icon: 'fill', label: 'Relleno de la forma', value: '#2563eb', onChange: (v) => setProp('fill', v) },
      { type: 'color', id: 'stroke', icon: 'square', label: 'Color del borde', value: '#0f172a', onChange: (v) => setLine(v) },
      { id: 'front', icon: 'front', label: 'Traer al frente', onClick: () => reorder(1) },
      { id: 'back', icon: 'back2', label: 'Enviar atrás', onClick: () => reorder(-1) },
      { id: 'dup', icon: 'duplicate', label: 'Duplicar elemento', onClick: duplicateEl },
      { id: 'del', icon: 'trash', label: 'Eliminar elemento', onClick: deleteEl, cls: 'tb-danger' },
      { type: 'sep' },
      { type: 'color', id: 'bg', icon: 'palette', label: 'Fondo de la diapositiva', value: '#ffffff', onChange: (v) => { snapshot(); slide().bg = v; renderSlide(); markDirty(); } },
      { id: 'theme', icon: 'layers', text: 'Tema', label: 'Aplicar tema de colores', onClick: themeMenu },
      { id: 'notes', icon: 'notes', label: 'Notas del orador', onClick: () => { notesBox.hidden = !notesBox.hidden; tb.setActive('notes', !notesBox.hidden); fit(); } },
      { id: 'play', icon: 'play', text: 'Presentar', label: 'Presentar a pantalla completa', onClick: () => present(state.cur) }
    ]);

    const main = App.el('div', { class: 'ppt-main' });
    thumbs = App.el('div', { class: 'ppt-thumbs' });
    const center = App.el('div', { class: 'ppt-center' });
    stageWrap = App.el('div', { class: 'ppt-stage' });
    slideEl = App.el('div', { class: 'ppt-slide' });
    stageWrap.appendChild(slideEl);
    notesBox = App.el('textarea', { class: 'ppt-notes', placeholder: 'Notas del orador para esta diapositiva…', hidden: true });
    notesBox.addEventListener('input', () => { if (slide()) { slide().notes = notesBox.value; markDirty(); } });
    center.append(stageWrap, notesBox);
    emptyBox = App.ui.emptyState({
      icon: 'fileSlides', color: '#ea580c', title: 'Presentación',
      text: 'Crea una presentación nueva o abre un PowerPoint (.pptx). También puedes convertir un PDF, Word o Excel en diapositivas.',
      actions: [
        { label: 'Presentación en blanco', icon: 'plus', primary: true, onClick: () => newDeck() },
        { label: 'Abrir archivo', icon: 'open', onClick: pickFile }
      ]
    });
    center.appendChild(emptyBox);
    main.append(thumbs, center);
    root.append(tb, main);

    slideEl.addEventListener('pointerdown', (e) => {
      if (e.target === slideEl) { select(null); }
    });
    document.addEventListener('keydown', onKey);
    let rt;
    window.addEventListener('resize', () => { clearTimeout(rt); rt = setTimeout(fit, 120); });
    new ResizeObserver(() => fit()).observe(stageWrap);
    showEmpty(true);
  }

  function setActions() {
    App.setActions([
      { icon: 'open', label: 'Abrir archivo', short: 'Abrir', onClick: pickFile },
      { icon: 'menu', label: 'Archivo: nuevo, exportar, convertir', short: 'Archivo', onClick: fileMenu },
      { icon: 'download', label: 'Guardar como PowerPoint (.pptx)', short: 'Guardar', primary: true, onClick: savePptx }
    ]);
    App.setDocName(state.loaded ? state.name : 'Presentación');
    App.setDirtyBadge(state.dirty);
  }

  function showEmpty(on) {
    emptyBox.hidden = !on;
    stageWrap.hidden = on;
    thumbs.hidden = on;
    tb.classList.toggle('is-disabled', on);
  }

  const slide = () => (state.deck ? state.deck.slides[state.cur] : null);
  const selEl = () => (slide() && state.sel ? slide().elements.find((e) => e.id === state.sel) : null);

  /* ------------------------------------------------------ Render */
  function fit() {
    if (!state.deck) return;
    const W = state.deck.width, H = state.deck.height;
    const availW = stageWrap.clientWidth - (App.isSmall() ? 16 : 40);
    const availH = stageWrap.clientHeight - (App.isSmall() ? 16 : 40);
    const w = Math.max(120, Math.min(availW, availH * W / H));
    slideEl.style.width = w + 'px';
    slideEl.style.height = (w * H / W) + 'px';
    slideEl.style.setProperty('--k', w / (W * 72));
  }

  function shapeSvg(e, kPx) {
    const fill = e.fill || 'none';
    const stroke = e.line ? e.line.color : 'none';
    const sw = e.line ? Math.max(0.5, (e.line.width || 1) * kPx) : 0;
    const k = e.shape || 'rect';
    let inner;
    if (k === 'ellipse') inner = `<ellipse cx="50" cy="50" rx="50" ry="50" />`;
    else if (k === 'roundRect') inner = `<rect x="0" y="0" width="100" height="100" rx="12" ry="12" />`;
    else if (k === 'triangle') inner = `<polygon points="50,0 100,100 0,100" />`;
    else if (k === 'line') return `<svg class="el-svg" viewBox="0 0 100 100" preserveAspectRatio="none"><line x1="0" y1="${e.flip ? 100 : 0}" x2="100" y2="${e.flip ? 0 : 100}" stroke="${e.line ? e.line.color : '#000'}" stroke-width="${Math.max(1, sw)}" vector-effect="non-scaling-stroke"/></svg>`;
    else inner = `<rect x="0" y="0" width="100" height="100" />`;
    return `<svg class="el-svg" viewBox="0 0 100 100" preserveAspectRatio="none"><g fill="${fill}" stroke="${stroke}" stroke-width="${sw}" vector-effect="non-scaling-stroke" style="vector-effect:non-scaling-stroke">${inner.replace('/>', ' vector-effect="non-scaling-stroke"/>')}</g></svg>`;
  }

  /** Construye el DOM de una diapositiva dentro de un contenedor (editor o miniatura) */
  function buildSlideDom(container, s, deck, interactive) {
    container.innerHTML = '';
    container.style.background = s.bg || '#ffffff';
    const W = deck.width, H = deck.height;
    const kPx = parseFloat(getComputedStyle(container).getPropertyValue('--k')) || 1;
    s.elements.forEach((e) => {
      const d = document.createElement('div');
      d.className = 'el el-' + e.type + (interactive && state.sel === e.id ? ' selected' : '');
      d.dataset.id = e.id;
      d.style.left = (e.x / W * 100) + '%';
      d.style.top = (e.y / H * 100) + '%';
      d.style.width = (e.w / W * 100) + '%';
      d.style.height = (e.h / H * 100) + '%';
      if (e.type === 'shape') d.innerHTML = shapeSvg(e, kPx);
      else if (e.type === 'image') {
        const img = document.createElement('img');
        img.src = e.src;
        img.alt = '';
        img.draggable = false;
        img.style.objectFit = e.fit === 'contain' ? 'contain' : 'fill';
        d.appendChild(img);
      } else if (e.type === 'text') {
        if (e.fill || e.line || e.shape) d.innerHTML = shapeSvg(Object.assign({ shape: e.shape || 'rect' }, e), kPx);
        const st = e.style || {};
        const t = document.createElement('div');
        t.className = 'el-text valign-' + (st.valign || 'top');
        t.style.fontSize = `calc(${st.size || 18} * var(--k) * 1px)`;
        t.style.color = st.color || '#000';
        t.style.fontWeight = st.bold ? '700' : '400';
        t.style.fontStyle = st.italic ? 'italic' : 'normal';
        t.style.textDecoration = st.underline ? 'underline' : 'none';
        t.style.textAlign = st.align || 'left';
        if (st.font) t.style.fontFamily = `"${st.font}", Calibri, Arial, sans-serif`;
        const inner = document.createElement('div');
        inner.className = 'el-text-inner';
        inner.textContent = e.text || '';
        if (interactive && !e.text) inner.dataset.placeholder = 'Toca dos veces para escribir';
        t.appendChild(inner);
        d.appendChild(t);
      } else if (e.type === 'table') {
        const st = e.style || {};
        const tbl = document.createElement('table');
        tbl.className = 'el-table';
        tbl.style.fontSize = `calc(${st.size || 12} * var(--k) * 1px)`;
        tbl.style.color = st.color || '#111';
        (e.rows || []).forEach((r, ri) => {
          const tr = tbl.insertRow();
          r.forEach((c) => {
            const td = tr.insertCell();
            td.textContent = c;
            if (ri === 0 && e.header) td.className = 'th';
          });
        });
        d.appendChild(tbl);
      }
      if (interactive) attachHandlers(d, e);
      container.appendChild(d);
    });
  }

  function renderSlide() {
    const s = slide();
    if (!s) return;
    fit();
    buildSlideDom(slideEl, s, state.deck, true);
    notesBox.value = s.notes || '';
    tb.refs.bg.setColor(s.bg || '#ffffff');
    syncToolbar();
    scheduleThumb();
  }

  function renderThumbs() {
    thumbs.innerHTML = '';
    const deck = state.deck;
    deck.slides.forEach((s, i) => {
      const item = App.el('div', { class: 'thumb' + (i === state.cur ? ' active' : ''), 'data-i': i });
      const num = App.el('span', { class: 'thumb-num', text: String(i + 1) });
      const box = App.el('div', { class: 'thumb-slide' });
      box.style.aspectRatio = `${deck.width} / ${deck.height}`;
      item.append(num, box);
      item.addEventListener('click', () => goSlide(i));
      item.addEventListener('contextmenu', (e) => { e.preventDefault(); slideMenu(i); });
      let pressT;
      item.addEventListener('pointerdown', () => { pressT = setTimeout(() => slideMenu(i), 600); });
      item.addEventListener('pointerup', () => clearTimeout(pressT));
      item.addEventListener('pointerleave', () => clearTimeout(pressT));
      thumbs.appendChild(item);
      requestAnimationFrame(() => {
        const w = box.clientWidth || 120;
        box.style.setProperty('--k', w / (deck.width * 72));
        buildSlideDom(box, s, deck, false);
      });
    });
    thumbs.appendChild(App.el('button', { type: 'button', class: 'thumb-add', 'aria-label': 'Nueva diapositiva', html: App.icon('plus', 22), onclick: newSlideMenu }));
  }

  function scheduleThumb() {
    clearTimeout(thumbTimer);
    thumbTimer = setTimeout(() => {
      const item = thumbs.querySelector(`.thumb[data-i="${state.cur}"] .thumb-slide`);
      if (!item || !slide()) return;
      item.style.setProperty('--k', (item.clientWidth || 120) / (state.deck.width * 72));
      buildSlideDom(item, slide(), state.deck, false);
    }, 250);
  }

  function goSlide(i) {
    if (!state.deck) return;
    stopEditing();
    state.cur = App.clamp(i, 0, state.deck.slides.length - 1);
    state.sel = null;
    App.$$('.thumb', thumbs).forEach((t) => t.classList.toggle('active', +t.dataset.i === state.cur));
    const active = thumbs.querySelector('.thumb.active');
    if (active) active.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    renderSlide();
  }

  /* ---------------------------------------------- Interacción con elementos */
  function attachHandlers(d, e) {
    d.addEventListener('pointerdown', (ev) => {
      if (state.editing === e.id) return; // escribir dentro del texto
      ev.preventDefault();
      ev.stopPropagation();
      const wasSelected = state.sel === e.id;
      select(e.id);
      if (e.locked) return;
      const k = slideEl.clientWidth / state.deck.width;
      const ox = e.x, oy = e.y;
      let moved = false;
      let snapped = false;
      App.ui.drag(ev, (dx, dy) => {
        if (!moved && Math.hypot(dx, dy) < 4) return;
        if (!moved) { moved = true; if (!snapped) { snapshot(); snapped = true; } }
        e.x = ox + dx / k;
        e.y = oy + dy / k;
        d.style.left = (e.x / state.deck.width * 100) + '%';
        d.style.top = (e.y / state.deck.height * 100) + '%';
      }, () => {
        if (moved) { markDirty(); scheduleThumb(); }
        else if (wasSelected && (e.type === 'text' || e.type === 'table')) startEditing(e.id);
      });
    });
    d.addEventListener('dblclick', (ev) => { ev.stopPropagation(); if (e.type === 'text' || e.type === 'table') startEditing(e.id); });
  }

  function addHandles(d, e) {
    ['nw', 'ne', 'sw', 'se', 'e', 'w', 'n', 's'].forEach((pos) => {
      const h = App.el('div', { class: 'handle h-' + pos });
      h.addEventListener('pointerdown', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        snapshot();
        const k = slideEl.clientWidth / state.deck.width;
        const o = { x: e.x, y: e.y, w: e.w, h: e.h };
        const ratio = o.w / Math.max(0.01, o.h);
        const keep = e.type === 'image' && pos.length === 2;
        App.ui.drag(ev, (dx, dy) => {
          let { x, y, w, h: hh } = o;
          const ix = dx / k, iy = dy / k;
          if (pos.includes('e')) w = Math.max(0.1, o.w + ix);
          if (pos.includes('w')) { w = Math.max(0.1, o.w - ix); x = o.x + o.w - w; }
          if (pos.includes('s')) hh = Math.max(0.05, o.h + iy);
          if (pos.includes('n')) { hh = Math.max(0.05, o.h - iy); y = o.y + o.h - hh; }
          if (keep) {
            hh = w / ratio;
            if (pos.includes('n')) y = o.y + o.h - hh;
          }
          Object.assign(e, { x, y, w, h: hh });
          d.style.left = (x / state.deck.width * 100) + '%';
          d.style.top = (y / state.deck.height * 100) + '%';
          d.style.width = (w / state.deck.width * 100) + '%';
          d.style.height = (hh / state.deck.height * 100) + '%';
        }, () => { markDirty(); scheduleThumb(); });
      });
      d.appendChild(h);
    });
  }

  function select(id) {
    if (state.editing && state.editing !== id) stopEditing();
    state.sel = id;
    App.$$('.el', slideEl).forEach((n) => {
      const on = n.dataset.id === id;
      n.classList.toggle('selected', on);
      n.querySelectorAll('.handle').forEach((h) => h.remove());
      if (on) {
        const e = slide().elements.find((x) => x.id === id);
        if (e && !e.locked) addHandles(n, e);
      }
    });
    syncToolbar();
  }

  function startEditing(id) {
    const e = slide().elements.find((x) => x.id === id);
    const d = slideEl.querySelector(`.el[data-id="${id}"]`);
    if (!e || !d) return;
    if (e.type === 'table') { editTable(e); return; }
    snapshot();
    state.editing = id;
    d.classList.add('editing');
    const inner = d.querySelector('.el-text-inner');
    inner.contentEditable = 'true';
    inner.focus();
    const r = document.createRange();
    r.selectNodeContents(inner);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(r);
    inner.oninput = () => { e.text = inner.innerText.replace(/\n$/, ''); markDirty(); };
    inner.onpaste = (ev) => {
      ev.preventDefault();
      document.execCommand('insertText', false, (ev.clipboardData || window.clipboardData).getData('text/plain'));
    };
    inner.onblur = () => setTimeout(() => { if (state.editing === id && document.activeElement !== inner) stopEditing(); }, 100);
  }

  function stopEditing() {
    if (!state.editing) return;
    const d = slideEl.querySelector(`.el[data-id="${state.editing}"]`);
    if (d) {
      d.classList.remove('editing');
      const inner = d.querySelector('.el-text-inner');
      if (inner) { inner.contentEditable = 'false'; inner.oninput = null; inner.onblur = null; }
    }
    state.editing = null;
    scheduleThumb();
  }

  async function editTable(e) {
    const text = (e.rows || []).map((r) => r.join(' | ')).join('\n');
    const v = await App.form('Editar tabla', [
      { name: 'data', label: 'Una fila por línea; separa columnas con |', type: 'textarea', value: text, rows: 8 },
      { name: 'header', label: 'Primera fila como encabezado', type: 'checkbox', value: e.header }
    ], 'Aplicar');
    if (!v) return;
    snapshot();
    e.rows = v.data.split('\n').filter((l) => l.trim()).map((l) => l.split('|').map((c) => c.trim()));
    e.header = v.header;
    renderSlide();
    markDirty();
  }

  function onKey(ev) {
    if (App.currentView() !== 'ppt' || !state.deck) return;
    if (document.querySelector('.ppt-present')) return;
    const a = document.activeElement;
    const typing = a && (a.isContentEditable || /INPUT|TEXTAREA|SELECT/.test(a.tagName));
    if (typing) { if (ev.key === 'Escape') { stopEditing(); a.blur(); } return; }
    const e = selEl();
    if ((ev.key === 'Delete' || ev.key === 'Backspace') && e) { ev.preventDefault(); deleteEl(); }
    else if (ev.key === 'F5') { ev.preventDefault(); present(0); }
    else if ((ev.ctrlKey || ev.metaKey) && ev.key.toLowerCase() === 'z') { ev.preventDefault(); undo(); }
    else if ((ev.ctrlKey || ev.metaKey) && ev.key.toLowerCase() === 'y') { ev.preventDefault(); redo(); }
    else if ((ev.ctrlKey || ev.metaKey) && ev.key.toLowerCase() === 'd' && e) { ev.preventDefault(); duplicateEl(); }
    else if (e && ev.key.startsWith('Arrow')) {
      ev.preventDefault();
      const step = ev.shiftKey ? 0.5 : 0.05;
      if (ev.key === 'ArrowLeft') e.x -= step;
      if (ev.key === 'ArrowRight') e.x += step;
      if (ev.key === 'ArrowUp') e.y -= step;
      if (ev.key === 'ArrowDown') e.y += step;
      renderSlide(); select(e.id); markDirty();
    } else if (!e && (ev.key === 'PageDown' || ev.key === 'ArrowDown')) goSlide(state.cur + 1);
    else if (!e && (ev.key === 'PageUp' || ev.key === 'ArrowUp')) goSlide(state.cur - 1);
  }

  /* ----------------------------------------------------- Barra: formato */
  function syncToolbar() {
    const e = selEl();
    const st = e && e.style ? e.style : null;
    ['size', 'bold', 'italic', 'underline', 'color', 'left', 'center', 'right'].forEach((id) => {
      const r = tb.refs[id];
      if (r) r.classList.toggle('dim', !(e && (e.type === 'text' || e.type === 'table')));
    });
    ['fill', 'stroke', 'front', 'back', 'dup', 'del'].forEach((id) => { if (tb.refs[id]) tb.refs[id].classList.toggle('dim', !e); });
    if (st) {
      tb.refs.size.setValue(st.size || 18);
      tb.refs.color.setColor(st.color || '#000000');
      tb.setActive('bold', st.bold);
      tb.setActive('italic', st.italic);
      tb.setActive('underline', st.underline);
      tb.setActive('left', (st.align || 'left') === 'left');
      tb.setActive('center', st.align === 'center');
      tb.setActive('right', st.align === 'right');
    } else ['bold', 'italic', 'underline', 'left', 'center', 'right'].forEach((id) => tb.setActive(id, false));
    if (e && e.fill) tb.refs.fill.setColor(e.fill);
  }

  function need() {
    const e = selEl();
    if (!e) App.toast('Toca un elemento de la diapositiva para seleccionarlo.', 'info');
    return e;
  }

  function setStyle(key, value) {
    const e = need();
    if (!e) return;
    if (e.type !== 'text' && e.type !== 'table') { App.toast('Ese ajuste es para textos y tablas.', 'info'); return; }
    snapshot();
    e.style = Object.assign({}, e.style, { [key]: value });
    const id = e.id;
    const wasEditing = state.editing === id;
    stopEditing();
    renderSlide();
    select(id);
    if (wasEditing) startEditing(id);
    markDirty();
  }

  function toggle(key) {
    const e = need();
    if (!e) return;
    setStyle(key, !(e.style && e.style[key]));
  }

  function setProp(key, value) {
    const e = need();
    if (!e) return;
    if (e.type === 'image' || e.type === 'table') { App.toast('Ese ajuste es para formas y textos.', 'info'); return; }
    snapshot();
    e[key] = value;
    if (e.type === 'text' && !e.shape) e.shape = 'rect';
    renderSlide();
    select(e.id);
    markDirty();
  }

  function setLine(color) {
    const e = need();
    if (!e) return;
    snapshot();
    e.line = { color, width: (e.line && e.line.width) || 2 };
    if (e.type === 'text' && !e.shape) e.shape = 'rect';
    renderSlide();
    select(e.id);
    markDirty();
  }

  function reorder(dir) {
    const e = need();
    if (!e) return;
    snapshot();
    const arr = slide().elements;
    const i = arr.indexOf(e);
    arr.splice(i, 1);
    if (dir > 0) arr.push(e); else arr.unshift(e);
    renderSlide();
    select(e.id);
    markDirty();
  }

  function duplicateEl() {
    const e = need();
    if (!e) return;
    snapshot();
    const c = JSON.parse(JSON.stringify(e));
    c.id = App.uid('el');
    c.x += 0.25; c.y += 0.25;
    c.locked = false;
    slide().elements.push(c);
    renderSlide();
    select(c.id);
    markDirty();
  }

  function deleteEl() {
    const e = need();
    if (!e) return;
    snapshot();
    slide().elements = slide().elements.filter((x) => x.id !== e.id);
    state.sel = null;
    state.editing = null;
    renderSlide();
    markDirty();
  }

  /* ------------------------------------------------------ Insertar */
  function addText(text, style) {
    if (!slide()) return;
    snapshot();
    const W = state.deck.width, H = state.deck.height;
    const e = Conv.textEl(text || 'Escribe aquí', W * 0.2, H * 0.4, W * 0.6, H * 0.15, Object.assign({ size: 24, color: state.theme.text }, style || {}));
    slide().elements.push(e);
    renderSlide();
    select(e.id);
    startEditing(e.id);
    markDirty();
  }

  function shapeMenu() {
    if (!slide()) return;
    const add = (shape) => {
      snapshot();
      const W = state.deck.width, H = state.deck.height;
      const e = { id: App.uid('el'), type: 'shape', shape, x: W * 0.35, y: H * 0.3, w: shape === 'line' ? W * 0.3 : W * 0.25, h: shape === 'line' ? 0.01 : H * 0.35, fill: shape === 'line' ? null : state.theme.accent, line: shape === 'line' ? { color: state.theme.title, width: 3 } : null };
      if (shape === 'ellipse') e.w = e.h;
      slide().elements.push(e);
      renderSlide();
      select(e.id);
      markDirty();
    };
    App.actionSheet('Insertar forma', [
      { icon: 'square', label: 'Rectángulo', onClick: () => add('rect') },
      { icon: 'square', label: 'Rectángulo redondeado', onClick: () => add('roundRect') },
      { icon: 'circle', label: 'Círculo / elipse', onClick: () => add('ellipse') },
      { icon: 'layers', label: 'Triángulo', onClick: () => add('triangle') },
      { icon: 'line', label: 'Línea', onClick: () => add('line') }
    ]);
  }

  async function addImage() {
    if (!slide()) return;
    const files = await App.pickFiles('image/*');
    if (!files[0]) return;
    const norm = await App.normalizeImage(await App.readAsDataURL(files[0]), 2000, /jpe?g/i.test(files[0].type));
    snapshot();
    const W = state.deck.width, H = state.deck.height;
    const r = Math.min((W * 0.6) / norm.width, (H * 0.6) / norm.height);
    const w = norm.width * r, h = norm.height * r;
    const e = { id: App.uid('el'), type: 'image', x: (W - w) / 2, y: (H - h) / 2, w, h, src: norm.dataUrl };
    slide().elements.push(e);
    renderSlide();
    select(e.id);
    markDirty();
  }

  async function addTable() {
    if (!slide()) return;
    const v = await App.form('Insertar tabla', [
      { name: 'rows', label: 'Filas', type: 'number', value: 3, min: 1, max: 20 },
      { name: 'cols', label: 'Columnas', type: 'number', value: 3, min: 1, max: 10 }
    ], 'Insertar');
    if (!v) return;
    snapshot();
    const r = App.clamp(v.rows || 3, 1, 20), c = App.clamp(v.cols || 3, 1, 10);
    const rows = [];
    for (let i = 0; i < r; i++) rows.push(new Array(c).fill('').map((_, j) => (i === 0 ? 'Columna ' + (j + 1) : '')));
    const W = state.deck.width, H = state.deck.height;
    const e = { id: App.uid('el'), type: 'table', x: W * 0.08, y: H * 0.25, w: W * 0.84, h: Math.min(H * 0.65, 0.45 * r), rows, header: true, style: { size: 16, color: '#111111' } };
    slide().elements.push(e);
    renderSlide();
    select(e.id);
    markDirty();
    editTable(e);
  }

  /* ---------------------------------------------------- Diapositivas */
  function layoutSlide(kind) {
    const W = state.deck.width, H = state.deck.height;
    const t = state.theme;
    const s = { id: App.uid('s'), bg: t.bg, elements: [], notes: '' };
    if (kind === 'title') {
      s.elements.push(Conv.textEl('Título de la presentación', W * 0.08, H * 0.3, W * 0.84, H * 0.22, { size: 44, bold: true, color: t.title, align: 'center', valign: 'middle' }));
      s.elements.push(Conv.textEl('Subtítulo', W * 0.15, H * 0.56, W * 0.7, H * 0.12, { size: 22, color: t.text, align: 'center', valign: 'top' }));
    } else if (kind === 'content') {
      s.elements.push(Conv.textEl('Título', W * 0.06, H * 0.06, W * 0.88, H * 0.16, { size: 34, bold: true, color: t.title, valign: 'middle' }));
      s.elements.push({ id: App.uid('el'), type: 'shape', shape: 'rect', x: W * 0.06, y: H * 0.22, w: W * 0.12, h: 0.05, fill: t.accent, line: null });
      s.elements.push(Conv.textEl('• Primer punto\n• Segundo punto\n• Tercer punto', W * 0.06, H * 0.28, W * 0.88, H * 0.62, { size: 22, color: t.text }));
    } else if (kind === 'two') {
      s.elements.push(Conv.textEl('Título', W * 0.06, H * 0.06, W * 0.88, H * 0.16, { size: 34, bold: true, color: t.title, valign: 'middle' }));
      s.elements.push(Conv.textEl('• Columna izquierda', W * 0.06, H * 0.28, W * 0.42, H * 0.62, { size: 20, color: t.text }));
      s.elements.push(Conv.textEl('• Columna derecha', W * 0.52, H * 0.28, W * 0.42, H * 0.62, { size: 20, color: t.text }));
    } else if (kind === 'section') {
      s.bg = t.accent;
      s.elements.push(Conv.textEl('Sección', W * 0.08, H * 0.38, W * 0.84, H * 0.2, { size: 40, bold: true, color: '#ffffff', align: 'left', valign: 'middle' }));
    }
    return s;
  }

  function newSlideMenu() {
    if (!state.deck) return;
    const add = (kind) => {
      snapshot();
      state.deck.slides.splice(state.cur + 1, 0, layoutSlide(kind));
      renderThumbs();
      goSlide(state.cur + 1);
      markDirty();
    };
    App.actionSheet('Nueva diapositiva', [
      { icon: 'heading', label: 'Título', sub: 'Portada con título y subtítulo', onClick: () => add('title') },
      { icon: 'listBullet', label: 'Título y contenido', sub: 'Lista de puntos', onClick: () => add('content') },
      { icon: 'grid', label: 'Dos columnas', onClick: () => add('two') },
      { icon: 'layers', label: 'Encabezado de sección', onClick: () => add('section') },
      { icon: 'square', label: 'En blanco', onClick: () => add('blank') }
    ]);
  }

  function slideMenu(i) {
    goSlide(i);
    App.actionSheet('Diapositiva ' + (i + 1), [
      { icon: 'duplicate', label: 'Duplicar', onClick: () => { snapshot(); const c = JSON.parse(JSON.stringify(state.deck.slides[i])); c.id = App.uid('s'); c.elements.forEach((e) => { e.id = App.uid('el'); }); state.deck.slides.splice(i + 1, 0, c); renderThumbs(); goSlide(i + 1); markDirty(); } },
      { icon: 'chevLeft', label: 'Mover antes', disabled: i === 0, onClick: () => moveSlide(i, -1) },
      { icon: 'chevRight', label: 'Mover después', disabled: i === state.deck.slides.length - 1, onClick: () => moveSlide(i, 1) },
      { icon: 'play', label: 'Presentar desde aquí', onClick: () => present(i) },
      { icon: 'trash', label: 'Eliminar diapositiva', danger: true, disabled: state.deck.slides.length <= 1, onClick: () => { snapshot(); state.deck.slides.splice(i, 1); renderThumbs(); goSlide(Math.min(i, state.deck.slides.length - 1)); markDirty(); } }
    ]);
  }

  function moveSlide(i, d) {
    snapshot();
    const [s] = state.deck.slides.splice(i, 1);
    state.deck.slides.splice(i + d, 0, s);
    renderThumbs();
    goSlide(i + d);
    markDirty();
  }

  function themeMenu() {
    if (!state.deck) return;
    App.actionSheet('Tema de colores', THEMES.map((t) => ({
      icon: 'palette', label: t.name, sub: 'Aplica fondo y colores de texto a todas las diapositivas',
      onClick: () => applyTheme(t)
    })));
  }

  function applyTheme(t) {
    snapshot();
    const old = state.theme;
    state.theme = t;
    state.deck.slides.forEach((s) => {
      if (s.bg === old.bg || s.bg === '#ffffff' || THEMES.some((x) => x.bg === s.bg)) s.bg = t.bg;
      else if (THEMES.some((x) => x.accent === s.bg)) s.bg = t.accent;
      s.elements.forEach((e) => {
        if (e.type === 'text' && e.style) {
          const big = (e.style.size || 18) >= 30 || e.style.bold;
          if (e.style.color !== '#ffffff' || s.bg !== t.accent) e.style.color = big ? t.title : t.text;
        }
        if (e.type === 'shape' && e.fill && THEMES.some((x) => x.accent === e.fill)) e.fill = t.accent;
      });
    });
    renderThumbs();
    renderSlide();
    markDirty();
  }

  /* ---------------------------------------------- Deshacer / rehacer */
  function snapshot() {
    if (!state.deck) return;
    state.undo.push(JSON.stringify({ deck: state.deck, cur: state.cur }));
    if (state.undo.length > 30) state.undo.shift();
    state.redo = [];
  }
  function undo() {
    const s = state.undo.pop();
    if (!s) return;
    state.redo.push(JSON.stringify({ deck: state.deck, cur: state.cur }));
    restore(s);
  }
  function redo() {
    const s = state.redo.pop();
    if (!s) return;
    state.undo.push(JSON.stringify({ deck: state.deck, cur: state.cur }));
    restore(s);
  }
  function restore(json) {
    const o = JSON.parse(json);
    state.deck = o.deck;
    state.cur = App.clamp(o.cur, 0, state.deck.slides.length - 1);
    state.sel = null;
    state.editing = null;
    renderThumbs();
    renderSlide();
    markDirty();
  }

  /* --------------------------------------------------- Presentar */
  function present(start) {
    if (!state.deck) return;
    stopEditing();
    const deck = state.deck;
    let i = App.clamp(start || 0, 0, deck.slides.length - 1);
    const ov = App.el('div', { class: 'ppt-present', tabindex: '0' });
    const stage = App.el('div', { class: 'ppt-present-slide' });
    const counter = App.el('div', { class: 'ppt-present-counter' });
    const close = App.el('button', { type: 'button', class: 'ppt-present-close', 'aria-label': 'Salir', html: App.icon('close', 22) });
    ov.append(stage, counter, close);
    document.body.appendChild(ov);
    document.body.classList.add('presenting');
    const draw = () => {
      const vw = window.innerWidth, vh = window.innerHeight;
      const w = Math.min(vw, vh * deck.width / deck.height);
      stage.style.width = w + 'px';
      stage.style.height = (w * deck.height / deck.width) + 'px';
      stage.style.setProperty('--k', w / (deck.width * 72));
      buildSlideDom(stage, deck.slides[i], deck, false);
      counter.textContent = `${i + 1} / ${deck.slides.length}`;
    };
    const go = (d) => {
      const n = i + d;
      if (n < 0) return;
      if (n >= deck.slides.length) { exit(); return; }
      i = n;
      draw();
    };
    const onKey = (e) => {
      if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter'].includes(e.key)) { e.preventDefault(); go(1); }
      else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace'].includes(e.key)) { e.preventDefault(); go(-1); }
      else if (e.key === 'Escape') exit();
      else if (e.key === 'Home') { i = 0; draw(); }
      else if (e.key === 'End') { i = deck.slides.length - 1; draw(); }
    };
    let sx = null;
    ov.addEventListener('pointerdown', (e) => { sx = e.clientX; });
    ov.addEventListener('pointerup', (e) => {
      if (e.target.closest('.ppt-present-close')) return;
      const dx = e.clientX - (sx == null ? e.clientX : sx);
      if (Math.abs(dx) > 40) go(dx < 0 ? 1 : -1);
      else go(e.clientX > window.innerWidth / 3 ? 1 : -1);
    });
    close.addEventListener('click', (e) => { e.stopPropagation(); exit(); });
    document.addEventListener('keydown', onKey, true);
    window.addEventListener('resize', draw);
    function exit() {
      document.removeEventListener('keydown', onKey, true);
      window.removeEventListener('resize', draw);
      document.body.classList.remove('presenting');
      ov.remove();
      if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
      try { screen.orientation.unlock(); } catch (_) { /* nada */ }
      goSlide(i);
    }
    draw();
    ov.focus();
    if (ov.requestFullscreen) {
      ov.requestFullscreen().then(() => {
        if (screen.orientation && screen.orientation.lock) screen.orientation.lock('landscape').catch(() => {});
        setTimeout(draw, 200);
      }).catch(() => {});
    }
  }

  /* ---------------------------------------------------- Documento */
  function markDirty() {
    state.dirty = true;
    App.setDirtyBadge(true);
    clearTimeout(saveTimer);
    saveTimer = setTimeout(autosave, 1000);
  }

  async function autosave() {
    if (!state.loaded || !state.deck) return;
    await App.db.set('ppt:current', { deck: state.deck, name: state.name, dirty: state.dirty, theme: state.theme.id, at: Date.now() });
  }

  function setDeck(deck, name) {
    state.deck = deck;
    if (!state.deck.slides.length) state.deck.slides.push(layoutSlide('title'));
    state.name = name || 'Presentación sin título';
    state.cur = 0;
    state.sel = null;
    state.editing = null;
    state.undo = [];
    state.redo = [];
    state.loaded = true;
    state.dirty = false;
    showEmpty(false);
    setActions();
    requestAnimationFrame(() => { renderThumbs(); renderSlide(); });
    autosave();
  }

  function newDeck() {
    const deck = Conv.blankDeck();
    state.deck = deck;
    deck.slides.push(layoutSlide('title'));
    setDeck(deck, 'Presentación sin título');
  }

  async function pickFile() {
    const files = await App.pickFiles('.pptx,.pdf,.docx,.xlsx,.xls,.csv,.txt,.md,image/*', true);
    if (!files.length) return;
    if (files.length > 1 && files.every((f) => App.fileKind(f) === 'image')) {
      await App.task('Preparando imágenes…', async () => {
        const imgs = [];
        for (const f of files) imgs.push(await App.normalizeImage(await App.readAsDataURL(f), 2400, /jpe?g/i.test(f.type)));
        setDeck(Conv.imagesToDeck(imgs), 'Presentación de imágenes');
      });
      return;
    }
    await openFile(files[0]);
  }

  async function openFile(file) {
    if (state.dirty && state.loaded && !(await App.confirm('Tienes cambios sin guardar. ¿Abrir otro archivo?', 'Abrir'))) return;
    let pptMode = 'image';
    if (App.fileKind(file) === 'pdf') {
      const v = await App.form('PDF a diapositivas', [{
        name: 'mode', label: 'Modo', type: 'select', value: 'editable',
        options: [{ value: 'editable', label: 'Editable (textos e imágenes separados)' }, { value: 'image', label: 'Idéntico (cada página como imagen)' }]
      }], 'Abrir');
      if (!v) return;
      pptMode = v.mode;
    }
    await App.task('Abriendo ' + file.name + '…', async () => {
      const bundle = await Conv.importFile(file);
      await openBundle(bundle, pptMode);
    });
  }

  async function openBundle(bundle, pptMode) {
    const deck = await Conv.bundleToDeck(bundle, { pptMode: pptMode || 'editable', onProgress: (n, t) => App.busyText(`Procesando ${n} de ${t}…`) });
    setDeck(deck, App.baseName(bundle.name));
  }

  async function savePptx() {
    if (!state.loaded) { App.toast('Primero crea o abre una presentación.', 'warning'); return; }
    stopEditing();
    await App.task('Generando PowerPoint…', async () => {
      const blob = await Conv.deckToPptx(state.deck, state.name);
      App.download(blob, App.safeFileName(state.name) + '.pptx');
      state.dirty = false;
      App.setDirtyBadge(false);
      autosave();
      App.toast('Presentación guardada como PowerPoint (.pptx).', 'success');
    });
  }

  async function exportAs(target) {
    if (!state.loaded) return;
    stopEditing();
    await App.task('Exportando…', async () => {
      const r = await Conv.exportBundle({ name: state.name + '.pptx', kind: 'pptx', deck: state.deck }, target);
      App.download(r.blob, r.fileName);
      App.toast('Listo: ' + r.fileName, 'success');
    });
  }

  async function rename() {
    const v = await App.form('Nombre de la presentación', [{ name: 'name', label: 'Nombre', value: state.name }], 'Guardar');
    if (v && v.name) { state.name = v.name.trim(); App.setDocName(state.name); autosave(); }
  }

  async function pageSetup() {
    const v = await App.form('Tamaño de diapositiva', [{
      name: 'size', label: 'Proporción', type: 'select', value: Math.abs(state.deck.width / state.deck.height - 16 / 9) < 0.05 ? '169' : '43',
      options: [{ value: '169', label: 'Panorámica 16:9' }, { value: '43', label: 'Estándar 4:3' }]
    }], 'Aplicar');
    if (!v) return;
    snapshot();
    const W = v.size === '169' ? 13.333 : 10, H = 7.5;
    const sx = W / state.deck.width, sy = H / state.deck.height;
    state.deck.slides.forEach((s) => s.elements.forEach((e) => { e.x *= sx; e.w *= sx; e.y *= sy; e.h *= sy; }));
    state.deck.width = W;
    state.deck.height = H;
    renderThumbs();
    renderSlide();
    markDirty();
  }

  function fileMenu() {
    const has = state.loaded;
    App.actionSheet('Archivo', [
      { icon: 'plus', label: 'Nueva presentación', onClick: async () => { if (!state.dirty || await App.confirm('Hay cambios sin guardar. ¿Crear una nueva?', 'Crear nueva')) newDeck(); } },
      { icon: 'open', label: 'Abrir…', sub: 'PowerPoint, PDF, Word, Excel o imágenes', onClick: pickFile },
      { icon: 'text', label: 'Cambiar nombre', disabled: !has, onClick: rename },
      { icon: 'fit', label: 'Tamaño de diapositiva', sub: '16:9 o 4:3', disabled: !has, onClick: pageSetup },
      { icon: 'play', label: 'Presentar desde el inicio', disabled: !has, onClick: () => present(0) },
      { header: 'Guardar y exportar' },
      { icon: 'fileSlides', label: 'PowerPoint (.pptx)', disabled: !has, onClick: savePptx },
      { icon: 'filePdf', label: 'PDF (.pdf)', disabled: !has, onClick: () => exportAs('pdf') },
      { icon: 'image', label: 'Imágenes PNG (.zip)', disabled: !has, onClick: () => exportAs('png') },
      { header: 'Convertir' },
      { icon: 'fileText', label: 'A Word (.docx)', sub: 'Texto de cada diapositiva', disabled: !has, onClick: () => exportAs('docx') },
      { icon: 'fileSheet', label: 'A Excel (.xlsx)', sub: 'Tablas y textos', disabled: !has, onClick: () => exportAs('xlsx') }
    ]);
  }

  /* ---------------------------------------------------------- Registro */
  App.registerView('ppt', {
    title: 'Presentación',
    mount,
    async show(params, payload) {
      setActions();
      if (payload && payload.file) await openFile(payload.file);
      else if (payload && payload.bundle) await App.task('Preparando diapositivas…', () => openBundle(payload.bundle));
      else if (!state.loaded) {
        const saved = await App.db.get('ppt:current');
        if (saved && saved.deck) {
          state.theme = THEMES.find((t) => t.id === saved.theme) || THEMES[0];
          setDeck(saved.deck, saved.name);
          state.dirty = !!saved.dirty;
          App.setDirtyBadge(state.dirty);
        }
      } else requestAnimationFrame(() => { fit(); renderSlide(); });
    },
    hide() { stopEditing(); autosave(); },
    isDirty: () => state.dirty,
    unsafeToLeave: () => false,
    onDrop(files) {
      const k = App.fileKind(files[0]);
      if (k === 'image' && state.deck) {
        App.readAsDataURL(files[0]).then((u) => App.normalizeImage(u, 2000, false)).then((n) => {
          snapshot();
          const W = state.deck.width, H = state.deck.height;
          const r = Math.min((W * 0.6) / n.width, (H * 0.6) / n.height);
          slide().elements.push({ id: App.uid('el'), type: 'image', x: (W - n.width * r) / 2, y: (H - n.height * r) / 2, w: n.width * r, h: n.height * r, src: n.dataUrl });
          renderSlide();
          markDirty();
        });
        return true;
      }
      if (['pptx', 'pdf', 'docx', 'xlsx'].includes(k)) { openFile(files[0]); return true; }
      return false;
    }
  });
})();
