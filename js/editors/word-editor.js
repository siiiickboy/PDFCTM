/* =========================================================================
   PDFCTM · Editor de documentos (estilo Word)
   - Formato de texto, estilos de párrafo, listas, sangrías, interlineado
   - Tablas (agregar/eliminar filas y columnas, color de celda)
   - Imágenes (tamaño y alineación), enlaces, firmas, saltos de página
   - Buscar y reemplazar, conteo de palabras, autoguardado local
   - Abre .docx, .pdf, .txt, .md, .html — guarda .docx, .pdf, .html, .txt
   ========================================================================= */
(function () {
  'use strict';
  const App = window.App;
  const Conv = window.Conv;

  const FONTS = ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Verdana', 'Tahoma', 'Trebuchet MS', 'Garamond', 'Courier New', 'Comic Sans MS'];
  const state = { name: 'Documento sin título', pageSize: 'letter', dirty: false, savedRange: null, selectedImg: null, loaded: false, zoom: 1 };
  let root, tb, ctxBar, workspace, page, statusWords, sizeSelect, emptyBox, saveTimer;

  /* ------------------------------------------------------------ Interfaz */
  function mount(el) {
    root = el;
    tb = App.ui.toolbar([
      { id: 'undo', icon: 'undo', label: 'Deshacer (Ctrl+Z)', onClick: () => cmd('undo') },
      { id: 'redo', icon: 'redo', label: 'Rehacer (Ctrl+Y)', onClick: () => cmd('redo') },
      { type: 'sep' },
      { type: 'select', id: 'block', label: 'Estilo de párrafo', width: '112px', options: [
        { value: 'P', label: 'Normal' }, { value: 'H1', label: 'Título 1' }, { value: 'H2', label: 'Título 2' },
        { value: 'H3', label: 'Título 3' }, { value: 'H4', label: 'Título 4' }, { value: 'BLOCKQUOTE', label: 'Cita' }, { value: 'PRE', label: 'Código' }
      ], onChange: (v) => cmd('formatBlock', v) },
      { type: 'select', id: 'font', label: 'Fuente', width: '128px', options: FONTS.map((f) => ({ value: f, label: f })), onChange: setFont },
      { type: 'number', id: 'size', label: 'Tamaño de letra (pt)', value: 11, min: 6, max: 96, step: 1, onChange: setSize },
      { type: 'sep' },
      { id: 'bold', icon: 'bold', label: 'Negrita (Ctrl+B)', onClick: () => cmd('bold') },
      { id: 'italic', icon: 'italic', label: 'Cursiva (Ctrl+I)', onClick: () => cmd('italic') },
      { id: 'underline', icon: 'underline', label: 'Subrayado (Ctrl+U)', onClick: () => cmd('underline') },
      { id: 'strike', icon: 'strike', label: 'Tachado', onClick: () => cmd('strikeThrough') },
      { id: 'sup', icon: 'sup', label: 'Superíndice', onClick: () => cmd('superscript') },
      { id: 'sub', icon: 'sub', label: 'Subíndice', onClick: () => cmd('subscript') },
      { type: 'color', id: 'color', icon: 'textColor', label: 'Color de texto', value: '#c00000', onOpen: saveSel, onChange: (v) => cmd('foreColor', v, true) },
      { type: 'color', id: 'hl', icon: 'highlight', label: 'Resaltar', value: '#ffff00', onOpen: saveSel, onChange: (v) => cmd('hiliteColor', v, true) },
      { type: 'sep' },
      { id: 'left', icon: 'alignLeft', label: 'Alinear a la izquierda', onClick: () => cmd('justifyLeft') },
      { id: 'center', icon: 'alignCenter', label: 'Centrar', onClick: () => cmd('justifyCenter') },
      { id: 'right', icon: 'alignRight', label: 'Alinear a la derecha', onClick: () => cmd('justifyRight') },
      { id: 'justify', icon: 'alignJustify', label: 'Justificar', onClick: () => cmd('justifyFull') },
      { type: 'sep' },
      { id: 'ul', icon: 'listBullet', label: 'Viñetas', onClick: () => cmd('insertUnorderedList') },
      { id: 'ol', icon: 'listNumber', label: 'Numeración', onClick: () => cmd('insertOrderedList') },
      { id: 'outdent', icon: 'outdent', label: 'Disminuir sangría', onClick: () => cmd('outdent') },
      { id: 'indent', icon: 'indent', label: 'Aumentar sangría', onClick: () => cmd('indent') },
      { type: 'select', id: 'lh', label: 'Interlineado', width: '74px', options: [
        { value: '', label: '↕ 1,15' }, { value: '1', label: '↕ 1,0' }, { value: '1.15', label: '↕ 1,15' }, { value: '1.5', label: '↕ 1,5' }, { value: '2', label: '↕ 2,0' }
      ], onChange: setLineHeight },
      { type: 'sep' },
      { id: 'table', icon: 'table', label: 'Insertar tabla', onClick: insertTable },
      { id: 'image', icon: 'image', label: 'Insertar imagen', onClick: insertImage },
      { id: 'link', icon: 'link', label: 'Insertar enlace', onClick: insertLink },
      { id: 'sign', icon: 'sign', label: 'Insertar firma', onClick: insertSignature },
      { id: 'hr', icon: 'hr', label: 'Línea horizontal', onClick: () => cmd('insertHorizontalRule') },
      { id: 'pb', icon: 'pageBreak', label: 'Salto de página', onClick: insertPageBreak },
      { id: 'clear', icon: 'clear', label: 'Borrar formato', onClick: clearFormat },
      { id: 'find', icon: 'search', label: 'Buscar y reemplazar', onClick: findReplace }
    ]);

    // Barra contextual (tablas e imágenes)
    ctxBar = App.el('div', { class: 'ctx-bar', hidden: true });

    workspace = App.el('div', { class: 'doc-workspace' });
    page = App.el('div', { class: 'doc-page', contenteditable: 'true', spellcheck: 'true', lang: 'es', 'aria-label': 'Documento' });
    workspace.appendChild(page);
    emptyBox = App.ui.emptyState({
      icon: 'fileText', color: '#2563eb', title: 'Documento',
      text: 'Crea un documento nuevo o abre un Word (.docx), PDF, texto o Markdown para editarlo.',
      actions: [
        { label: 'Documento en blanco', icon: 'plus', primary: true, onClick: () => newDoc(true) },
        { label: 'Abrir archivo', icon: 'open', onClick: pickFile }
      ]
    });
    workspace.appendChild(emptyBox);

    const status = App.el('div', { class: 'statusbar' });
    statusWords = App.el('span', { text: '0 palabras' });
    sizeSelect = App.el('select', { class: 'tb-select', 'aria-label': 'Tamaño de página' });
    Object.entries(Conv.PAGE_SIZES).forEach(([k, s]) => sizeSelect.appendChild(App.el('option', { value: k, text: s.label })));
    sizeSelect.addEventListener('change', () => { state.pageSize = sizeSelect.value; applyPageSize(); markDirty(); });
    const zoomGrp = App.el('div', { class: 'sb-group doc-zoom' }, [
      App.el('button', { type: 'button', class: 'tb-btn', 'aria-label': 'Alejar', html: App.icon('zoomOut', 16), onclick: () => setZoom(state.zoom - 0.1) }),
      App.el('button', { type: 'button', class: 'tb-btn', 'aria-label': 'Acercar', html: App.icon('zoomIn', 16), onclick: () => setZoom(state.zoom + 0.1) })
    ]);
    status.append(statusWords, App.el('div', { class: 'sb-group' }, [sizeSelect, zoomGrp]));

    root.append(tb, ctxBar, workspace, status);

    // Eventos del editor
    document.addEventListener('selectionchange', () => {
      if (App.currentView() !== 'word') return;
      const sel = window.getSelection();
      if (sel.rangeCount && page.contains(sel.anchorNode)) {
        state.savedRange = sel.getRangeAt(0).cloneRange();
        syncToolbar();
      }
    });
    page.addEventListener('input', () => { markDirty(); countWords(); });
    page.addEventListener('paste', onPaste);
    page.addEventListener('drop', onDropInto);
    page.addEventListener('click', (e) => {
      if (e.target.tagName === 'IMG') selectImage(e.target);
      else if (state.selectedImg) selectImage(null);
      if (e.target.closest('a') && (e.ctrlKey || e.metaKey)) window.open(e.target.closest('a').href, '_blank', 'noopener');
      updateContextBar();
    });
    page.addEventListener('keydown', (e) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') { e.preventDefault(); saveDocx(); }
      if (e.key === 'Tab') {
        e.preventDefault();
        const inList = closestInPage('li');
        if (inList) cmd(e.shiftKey ? 'outdent' : 'indent');
        else if (closestInPage('td, th')) moveCell(e.shiftKey ? -1 : 1);
        else document.execCommand('insertHTML', false, '&emsp;');
      }
    });
    applyPageSize();
    showEmpty(true);
  }

  function setActions() {
    App.setActions([
      { icon: 'open', label: 'Abrir archivo', short: 'Abrir', onClick: pickFile },
      { icon: 'menu', label: 'Archivo: nuevo, exportar, convertir', short: 'Archivo', onClick: fileMenu },
      { icon: 'download', label: 'Guardar como Word (.docx)', short: 'Guardar', primary: true, onClick: saveDocx }
    ]);
    App.setDocName(state.loaded ? state.name : 'Documento');
    App.setDirtyBadge(state.dirty);
  }

  function showEmpty(on) {
    emptyBox.hidden = !on;
    page.hidden = on;
    tb.classList.toggle('is-disabled', on);
  }

  function applyPageSize() {
    const s = Conv.PAGE_SIZES[state.pageSize] || Conv.PAGE_SIZES.letter;
    page.style.setProperty('--page-w', Math.round(s.w / 0.75) + 'px');
    page.style.setProperty('--page-h', Math.round(s.h / 0.75) + 'px');
    sizeSelect.value = state.pageSize;
  }

  function setZoom(z) {
    state.zoom = App.clamp(Math.round(z * 10) / 10, 0.5, 2);
    page.style.zoom = state.zoom;
  }

  /* ------------------------------------------------------- Comandos */
  function saveSel() {
    const sel = window.getSelection();
    if (sel.rangeCount && page.contains(sel.anchorNode)) state.savedRange = sel.getRangeAt(0).cloneRange();
  }

  function restoreSel() {
    if (document.activeElement !== page) page.focus({ preventScroll: true });
    const sel = window.getSelection();
    if (state.savedRange && page.contains(state.savedRange.startContainer)) {
      sel.removeAllRanges();
      sel.addRange(state.savedRange);
    } else if (!sel.rangeCount || !page.contains(sel.anchorNode)) {
      const r = document.createRange();
      r.selectNodeContents(page);
      r.collapse(false);
      sel.removeAllRanges();
      sel.addRange(r);
    }
  }

  function cmd(name, value, css) {
    restoreSel();
    document.execCommand('styleWithCSS', false, !!css);
    if (name === 'formatBlock') value = `<${value}>`;
    document.execCommand(name, false, value);
    document.execCommand('styleWithCSS', false, false);
    normalizeFonts();
    saveSel();
    markDirty();
    syncToolbar();
  }

  /** Convierte <font> generados por el navegador en <span style> */
  function normalizeFonts() {
    page.querySelectorAll('font').forEach((f) => {
      const span = document.createElement('span');
      if (f.getAttribute('face')) span.style.fontFamily = f.getAttribute('face');
      if (f.getAttribute('color')) span.style.color = f.getAttribute('color');
      if (f.dataset.pt) span.style.fontSize = f.dataset.pt + 'pt';
      else if (f.getAttribute('size')) {
        const map = { 1: 8, 2: 10, 3: 12, 4: 14, 5: 18, 6: 24, 7: 36 };
        span.style.fontSize = (map[f.getAttribute('size')] || 12) + 'pt';
      }
      while (f.firstChild) span.appendChild(f.firstChild);
      f.replaceWith(span);
    });
  }

  function setFont(face) {
    cmd('fontName', face);
  }

  function setSize(pt) {
    restoreSel();
    const sel = window.getSelection();
    if (!sel.rangeCount || sel.isCollapsed) {
      // Sin selección: aplica al párrafo actual
      const block = closestInPage('p, h1, h2, h3, h4, li, td, th, blockquote, div');
      if (block && block !== page) { block.style.fontSize = pt + 'pt'; markDirty(); }
      return;
    }
    document.execCommand('styleWithCSS', false, false);
    document.execCommand('fontSize', false, '7');
    page.querySelectorAll('font[size="7"]').forEach((f) => { f.removeAttribute('size'); f.dataset.pt = pt; });
    // Quita tamaños anidados que anularían el nuevo
    page.querySelectorAll('font[data-pt] [style*="font-size"]').forEach((n) => { n.style.fontSize = ''; });
    normalizeFonts();
    saveSel();
    markDirty();
  }

  function blocksInSelection() {
    const sel = window.getSelection();
    if (!sel.rangeCount) return [];
    const range = sel.getRangeAt(0);
    const blocks = Array.from(page.querySelectorAll('p, h1, h2, h3, h4, h5, h6, li, blockquote, pre, div:not(.page-break), td, th'))
      .filter((b) => range.intersectsNode(b) && !b.querySelector('p, h1, h2, h3, h4, li, div:not(.page-break)'));
    if (!blocks.length) {
      const b = closestInPage('p, h1, h2, h3, h4, h5, h6, li, blockquote, pre, div, td, th');
      if (b && b !== page) blocks.push(b);
    }
    return blocks;
  }

  function setLineHeight(v) {
    restoreSel();
    blocksInSelection().forEach((b) => { b.style.lineHeight = v || ''; });
    markDirty();
  }

  function clearFormat() {
    restoreSel();
    document.execCommand('removeFormat');
    document.execCommand('unlink');
    blocksInSelection().forEach((b) => { b.removeAttribute('style'); });
    markDirty();
  }

  function closestInPage(selector) {
    const sel = window.getSelection();
    let n = sel.rangeCount ? sel.anchorNode : null;
    if (!n || !page.contains(n)) n = state.savedRange && state.savedRange.startContainer;
    if (!n || !page.contains(n)) return null;
    if (n.nodeType === 3) n = n.parentElement;
    const found = n.closest(selector);
    return found && page.contains(found) ? found : null;
  }

  function syncToolbar() {
    const q = (c) => { try { return document.queryCommandState(c); } catch (_) { return false; } };
    tb.setActive('bold', q('bold'));
    tb.setActive('italic', q('italic'));
    tb.setActive('underline', q('underline'));
    tb.setActive('strike', q('strikeThrough'));
    tb.setActive('sup', q('superscript'));
    tb.setActive('sub', q('subscript'));
    tb.setActive('ul', q('insertUnorderedList'));
    tb.setActive('ol', q('insertOrderedList'));
    const el = closestInPage('*');
    if (el) {
      const cs = getComputedStyle(el);
      const align = cs.textAlign;
      tb.setActive('left', align === 'left' || align === 'start');
      tb.setActive('center', align === 'center');
      tb.setActive('right', align === 'right' || align === 'end');
      tb.setActive('justify', align === 'justify');
      const pt = Math.round(parseFloat(cs.fontSize) * 0.75);
      tb.refs.size.setValue(pt);
      const fam = cs.fontFamily.split(',')[0].replace(/["']/g, '').trim();
      const match = FONTS.find((f) => f.toLowerCase() === fam.toLowerCase());
      if (match) tb.refs.font.value = match;
      const blk = el.closest('h1, h2, h3, h4, blockquote, pre, p, li, td, th, div');
      const tag = blk && page.contains(blk) ? blk.tagName : 'P';
      tb.refs.block.value = ['H1', 'H2', 'H3', 'H4', 'BLOCKQUOTE', 'PRE'].includes(tag) ? tag : 'P';
    }
    updateContextBar();
  }

  /* ---------------------------------------------- Inserciones */
  function insertHtml(html) {
    restoreSel();
    document.execCommand('insertHTML', false, html);
    normalizeFonts();
    markDirty();
  }

  async function insertTable() {
    saveSel();
    const v = await App.form('Insertar tabla', [
      { name: 'rows', label: 'Filas', type: 'number', value: 3, min: 1, max: 100 },
      { name: 'cols', label: 'Columnas', type: 'number', value: 3, min: 1, max: 20 },
      { name: 'header', label: 'Primera fila como encabezado', type: 'checkbox', value: true }
    ], 'Insertar');
    if (!v) return;
    const r = App.clamp(v.rows || 3, 1, 100), c = App.clamp(v.cols || 3, 1, 20);
    let html = '<table><tbody>';
    for (let i = 0; i < r; i++) {
      html += '<tr>' + new Array(c).fill(0).map(() => (i === 0 && v.header ? '<th><br></th>' : '<td><br></td>')).join('') + '</tr>';
    }
    html += '</tbody></table><p><br></p>';
    insertHtml(html);
  }

  async function insertImage() {
    saveSel();
    const files = await App.pickFiles('image/*');
    if (!files[0]) return;
    const norm = await App.normalizeImage(await App.readAsDataURL(files[0]), 1600, /jpe?g/i.test(files[0].type));
    const w = Math.min(norm.width, 520);
    insertHtml(`<img src="${norm.dataUrl}" width="${w}" alt="">`);
  }

  async function insertSignature() {
    saveSel();
    const sig = await App.Signature.open();
    if (!sig) return;
    insertHtml(`<img src="${sig.dataUrl}" width="180" alt="Firma">`);
  }

  async function insertLink() {
    saveSel();
    const existing = closestInPage('a');
    const v = await App.form('Enlace', [
      { name: 'url', label: 'Dirección (URL)', value: existing ? existing.getAttribute('href') : 'https://', type: 'url' },
      { name: 'text', label: 'Texto (si no hay texto seleccionado)', value: '' }
    ], 'Aplicar');
    if (!v || !v.url) return;
    const url = /^(https?:|mailto:|tel:|#)/i.test(v.url) ? v.url : 'https://' + v.url;
    restoreSel();
    const sel = window.getSelection();
    if (sel.isCollapsed) insertHtml(`<a href="${App.escapeHtml(url)}">${App.escapeHtml(v.text || url)}</a>&nbsp;`);
    else cmd('createLink', url);
  }

  function insertPageBreak() {
    insertHtml('<div class="page-break" contenteditable="false"></div><p><br></p>');
  }

  /* --------------------------------------------- Pegar y soltar */
  const KEEP_CSS = ['color', 'background-color', 'font-weight', 'font-style', 'text-decoration', 'text-decoration-line', 'font-size', 'font-family', 'text-align', 'line-height', 'margin-left', 'vertical-align'];
  function cleanPasted(html) {
    const doc = new DOMParser().parseFromString(Conv.sanitizeHtml(html), 'text/html');
    doc.querySelectorAll('o\\:p, xml, meta, style, title').forEach((n) => n.remove());
    doc.querySelectorAll('*').forEach((n) => {
      n.removeAttribute('class');
      n.removeAttribute('id');
      if (n.style && n.getAttribute('style')) {
        const keep = [];
        KEEP_CSS.forEach((p) => { const v = n.style.getPropertyValue(p); if (v) keep.push(`${p}:${v}`); });
        if (keep.length) n.setAttribute('style', keep.join(';')); else n.removeAttribute('style');
      }
    });
    return doc.body.innerHTML;
  }

  async function onPaste(e) {
    const cd = e.clipboardData;
    if (!cd) return;
    const imgItem = Array.from(cd.items || []).find((i) => i.type.startsWith('image/'));
    const html = cd.getData('text/html');
    if (imgItem && !html) {
      e.preventDefault();
      const file = imgItem.getAsFile();
      const norm = await App.normalizeImage(await App.readAsDataURL(file), 1600, false);
      insertHtml(`<img src="${norm.dataUrl}" width="${Math.min(norm.width, 520)}" alt="">`);
      return;
    }
    if (html) {
      e.preventDefault();
      document.execCommand('insertHTML', false, cleanPasted(html));
      normalizeFonts();
      markDirty();
    }
  }

  async function onDropInto(e) {
    const files = Array.from((e.dataTransfer && e.dataTransfer.files) || []);
    const img = files.find((f) => f.type.startsWith('image/'));
    if (!img) return;
    e.preventDefault();
    e.stopPropagation();
    if (document.caretRangeFromPoint) {
      const r = document.caretRangeFromPoint(e.clientX, e.clientY);
      if (r) { state.savedRange = r; }
    }
    const norm = await App.normalizeImage(await App.readAsDataURL(img), 1600, false);
    insertHtml(`<img src="${norm.dataUrl}" width="${Math.min(norm.width, 520)}" alt="">`);
  }

  /* ------------------------------------- Barra contextual: tablas e imágenes */
  function selectImage(img) {
    if (state.selectedImg) state.selectedImg.classList.remove('img-selected');
    state.selectedImg = img;
    if (img) img.classList.add('img-selected');
    updateContextBar();
  }

  function updateContextBar() {
    const img = state.selectedImg && page.contains(state.selectedImg) ? state.selectedImg : null;
    const cell = closestInPage('td, th');
    ctxBar.innerHTML = '';
    if (img) {
      ctxBar.hidden = false;
      const mk = (label, fn, icon) => App.el('button', { type: 'button', class: 'tb-btn tb-btn-text', html: (icon ? App.icon(icon, 16) : '') + `<span>${label}</span>`, onclick: () => { fn(); markDirty(); } });
      const natural = () => img.naturalWidth || 400;
      ctxBar.append(
        App.el('span', { class: 'ctx-title', text: 'Imagen' }),
        mk('25%', () => { img.width = Math.round(natural() * 0.25); img.removeAttribute('height'); }),
        mk('50%', () => { img.width = Math.round(natural() * 0.5); img.removeAttribute('height'); }),
        mk('100%', () => { img.width = Math.min(natural(), 640); img.removeAttribute('height'); }),
        mk('Ancho', () => { img.width = Math.min(640, page.clientWidth - 40); img.removeAttribute('height'); }),
        mk('−', () => { img.width = Math.max(30, Math.round(img.width * 0.9)); img.removeAttribute('height'); }),
        mk('+', () => { img.width = Math.round(img.width * 1.1); img.removeAttribute('height'); }),
        mk('Izq.', () => alignImg(img, 'left'), 'alignLeft'),
        mk('Centro', () => alignImg(img, 'center'), 'alignCenter'),
        mk('Der.', () => alignImg(img, 'right'), 'alignRight'),
        mk('Eliminar', () => { img.remove(); selectImage(null); }, 'trash')
      );
      return;
    }
    if (cell) {
      ctxBar.hidden = false;
      const table = cell.closest('table');
      const mk = (label, icon, fn) => App.el('button', {
        type: 'button', class: 'tb-btn tb-btn-text', html: App.icon(icon, 16) + `<span>${label}</span>`,
        onpointerdown: (e) => e.preventDefault(),
        onclick: () => { fn(cell, table); markDirty(); updateContextBar(); }
      });
      const color = App.el('label', { class: 'tb-btn tb-btn-text tb-color', title: 'Color de celda' }, [
        App.el('span', { html: App.icon('fill', 16) }), App.el('span', { text: 'Color' })
      ]);
      const inp = App.el('input', { type: 'color', value: '#dbeafe' });
      inp.addEventListener('input', () => { cell.style.backgroundColor = inp.value; markDirty(); });
      color.appendChild(inp);
      ctxBar.append(
        App.el('span', { class: 'ctx-title', text: 'Tabla' }),
        mk('Fila arriba', 'rowAdd', (c) => addRow(c, false)),
        mk('Fila abajo', 'rowAdd', (c) => addRow(c, true)),
        mk('Col. izq.', 'colAdd', (c) => addCol(c, false)),
        mk('Col. der.', 'colAdd', (c) => addCol(c, true)),
        mk('Borrar fila', 'rowDel', (c) => { const tr = c.parentElement; if (tr.parentElement.rows.length > 1 || table.rows.length > 1) tr.remove(); else table.remove(); }),
        mk('Borrar col.', 'colDel', (c) => delCol(c)),
        color,
        mk('Borrar tabla', 'trash', (_c, t) => { t.remove(); })
      );
      return;
    }
    ctxBar.hidden = true;
  }

  function alignImg(img, where) {
    let p = img.parentElement;
    if (p === page || p.tagName !== 'P' || p.childNodes.length > 1) {
      const np = document.createElement('p');
      img.replaceWith(np);
      np.appendChild(img);
      p = np;
    }
    p.style.textAlign = where;
  }

  function addRow(cell, after) {
    const tr = cell.parentElement;
    const n = Array.from(tr.cells).reduce((s, c) => s + (c.colSpan || 1), 0);
    const nr = document.createElement('tr');
    for (let i = 0; i < n; i++) nr.appendChild(Object.assign(document.createElement('td'), { innerHTML: '<br>' }));
    tr.parentElement.insertBefore(nr, after ? tr.nextSibling : tr);
  }

  function addCol(cell, after) {
    const table = cell.closest('table');
    const idx = cell.cellIndex;
    Array.from(table.rows).forEach((tr) => {
      const ref = tr.cells[Math.min(idx, tr.cells.length - 1)];
      const nc = document.createElement(ref && ref.tagName === 'TH' ? 'th' : 'td');
      nc.innerHTML = '<br>';
      if (!ref) tr.appendChild(nc);
      else tr.insertBefore(nc, after ? ref.nextSibling : ref);
    });
  }

  function delCol(cell) {
    const table = cell.closest('table');
    const idx = cell.cellIndex;
    Array.from(table.rows).forEach((tr) => { if (tr.cells[idx]) tr.cells[idx].remove(); });
    if (!table.rows[0] || !table.rows[0].cells.length) table.remove();
  }

  function moveCell(dir) {
    const cell = closestInPage('td, th');
    if (!cell) return;
    const cells = Array.from(cell.closest('table').querySelectorAll('td, th'));
    let i = cells.indexOf(cell) + dir;
    if (i >= cells.length) { addRow(cell, true); i = cells.indexOf(cell) + 1; }
    const target = cell.closest('table').querySelectorAll('td, th')[Math.max(0, i)];
    if (!target) return;
    const r = document.createRange();
    r.selectNodeContents(target);
    r.collapse(false);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(r);
  }

  /* ---------------------------------------------- Buscar y reemplazar */
  async function findReplace() {
    const v = await App.form('Buscar y reemplazar', [
      { name: 'find', label: 'Buscar', value: window.getSelection().toString() },
      { name: 'replace', label: 'Reemplazar por (opcional)', value: '' },
      { name: 'case', label: 'Distinguir mayúsculas', type: 'checkbox', value: false }
    ], 'Buscar / Reemplazar');
    if (!v || !v.find) return;
    const flags = v.case ? 'g' : 'gi';
    const re = new RegExp(v.find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), flags);
    let count = 0;
    let first = null;
    const walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT);
    const nodes = [];
    while (walker.nextNode()) nodes.push(walker.currentNode);
    const onlyFind = v.replace === '';
    nodes.forEach((n) => {
      const m = n.nodeValue.match(re);
      if (!m) return;
      count += m.length;
      if (onlyFind) {
        if (!first) { re.lastIndex = 0; const mm = re.exec(n.nodeValue); first = { node: n, index: mm.index, len: mm[0].length }; }
      } else n.nodeValue = n.nodeValue.replace(re, v.replace);
    });
    if (!count) { App.toast('No se encontraron coincidencias.', 'info'); return; }
    if (onlyFind) {
      const r = document.createRange();
      r.setStart(first.node, first.index);
      r.setEnd(first.node, first.index + first.len);
      page.focus({ preventScroll: true });
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(r);
      (first.node.parentElement || page).scrollIntoView({ block: 'center', behavior: 'smooth' });
      App.toast(`${count} coincidencia(s). Para reemplazar, escribe el texto nuevo.`, 'info');
    } else {
      markDirty();
      App.toast(`${count} coincidencia(s) reemplazada(s).`, 'success');
    }
  }

  /* ----------------------------------------------------- Documento */
  function markDirty() {
    state.dirty = true;
    App.setDirtyBadge(true);
    clearTimeout(saveTimer);
    saveTimer = setTimeout(autosave, 800);
  }

  function countWords() {
    const t = page.innerText || '';
    const words = (t.match(/[\p{L}\p{N}]+/gu) || []).length;
    statusWords.textContent = `${words} palabra${words === 1 ? '' : 's'} · ${t.replace(/\s/g, '').length} caracteres`;
  }

  async function autosave() {
    if (!state.loaded) return;
    await App.db.set('word:current', { html: page.innerHTML, name: state.name, pageSize: state.pageSize, dirty: state.dirty, at: Date.now() });
  }

  function setContent(html, name, pageSize) {
    page.innerHTML = html && html.trim() ? html : '<p><br></p>';
    page.querySelectorAll('.page-break').forEach((d) => d.setAttribute('contenteditable', 'false'));
    state.name = name || 'Documento sin título';
    if (pageSize) state.pageSize = pageSize;
    state.loaded = true;
    state.dirty = false;
    applyPageSize();
    showEmpty(false);
    countWords();
    setActions();
    workspace.scrollTop = 0;
    autosave();
  }

  function newDoc(focus) {
    setContent('<p><br></p>', 'Documento sin título', state.pageSize);
    if (focus) setTimeout(() => page.focus(), 50);
  }

  async function pickFile() {
    const files = await App.pickFiles('.docx,.pdf,.txt,.md,.markdown,.html,.htm,.rtf,.xlsx,.pptx,image/*');
    if (files[0]) await openFile(files[0]);
  }

  async function openFile(file) {
    if (state.dirty && state.loaded && !(await App.confirm('Tienes cambios sin guardar. ¿Abrir otro archivo de todas formas?', 'Abrir'))) return;
    await App.task('Abriendo ' + file.name + '…', async () => {
      const bundle = await Conv.importFile(file);
      await openBundle(bundle);
    });
  }

  async function openBundle(bundle) {
    const html = await Conv.bundleToHtml(bundle, { onProgress: (n, t) => App.busyText(`Leyendo página ${n} de ${t}…`) });
    setContent(html, App.baseName(bundle.name), bundle.meta && bundle.meta.pageSize);
    if (bundle.kind === 'pdf') App.toast('PDF convertido a documento editable. Revisa el formato: tablas y columnas complejas pueden variar.', 'info');
  }

  function currentHtml() {
    const clone = page.cloneNode(true);
    clone.querySelectorAll('.img-selected').forEach((i) => i.classList.remove('img-selected'));
    clone.querySelectorAll('[contenteditable]').forEach((n) => n.removeAttribute('contenteditable'));
    return clone.innerHTML;
  }

  async function saveDocx() {
    if (!state.loaded) { App.toast('Primero crea o abre un documento.', 'warning'); return; }
    await App.task('Generando Word…', async () => {
      const blob = await Conv.htmlToDocx(currentHtml(), { title: state.name, pageSize: state.pageSize });
      App.download(blob, App.safeFileName(state.name) + '.docx');
      state.dirty = false;
      App.setDirtyBadge(false);
      autosave();
      App.toast('Documento guardado como Word (.docx).', 'success');
    });
  }

  async function exportAs(target) {
    if (!state.loaded) return;
    const bundle = { name: state.name + '.docx', kind: 'docx', html: currentHtml(), meta: { pageSize: state.pageSize } };
    await App.task('Exportando…', async () => {
      const r = await Conv.exportBundle(bundle, target, { pageSize: state.pageSize });
      App.download(r.blob, r.fileName);
      App.toast('Listo: ' + r.fileName, 'success');
    });
  }

  function printDoc() {
    if (!state.loaded) return;
    const s = Conv.PAGE_SIZES[state.pageSize] || Conv.PAGE_SIZES.letter;
    const style = document.getElementById('print-page-size') || document.head.appendChild(App.el('style', { id: 'print-page-size' }));
    style.textContent = `@page { size: ${s.w}pt ${s.h}pt; margin: 2cm; }`;
    document.body.classList.add('printing-doc');
    setTimeout(() => {
      window.print();
      setTimeout(() => document.body.classList.remove('printing-doc'), 500);
    }, 50);
  }

  async function rename() {
    const v = await App.form('Nombre del documento', [{ name: 'name', label: 'Nombre', value: state.name }], 'Guardar');
    if (v && v.name) { state.name = v.name.trim(); App.setDocName(state.name); autosave(); }
  }

  function fileMenu() {
    const has = state.loaded;
    App.actionSheet('Archivo', [
      { icon: 'plus', label: 'Nuevo documento', onClick: async () => { if (!state.dirty || await App.confirm('Hay cambios sin guardar. ¿Crear uno nuevo?', 'Crear nuevo')) newDoc(true); } },
      { icon: 'open', label: 'Abrir…', sub: 'Word, PDF, texto, Markdown o HTML', onClick: pickFile },
      { icon: 'text', label: 'Cambiar nombre', disabled: !has, onClick: rename },
      { header: 'Guardar y exportar' },
      { icon: 'fileText', label: 'Word (.docx)', disabled: !has, onClick: saveDocx },
      { icon: 'filePdf', label: 'PDF (.pdf)', sub: 'Texto seleccionable', disabled: !has, onClick: () => exportAs('pdf') },
      { icon: 'print', label: 'Imprimir o guardar PDF exacto', sub: 'Usa la impresión del navegador', disabled: !has, onClick: printDoc },
      { icon: 'file', label: 'Página web (.html)', disabled: !has, onClick: () => exportAs('html') },
      { icon: 'text', label: 'Texto plano (.txt)', disabled: !has, onClick: () => exportAs('txt') },
      { header: 'Convertir' },
      { icon: 'fileSlides', label: 'A PowerPoint (.pptx)', sub: 'Una diapositiva por título', disabled: !has, onClick: () => exportAs('pptx') },
      { icon: 'fileSheet', label: 'A Excel (.xlsx)', sub: 'Las tablas pasan a hojas', disabled: !has, onClick: () => exportAs('xlsx') },
      { icon: 'fileSlides', label: 'Abrir en el editor de presentaciones', disabled: !has, onClick: () => App.go('ppt', null, { bundle: { name: state.name, kind: 'docx', html: currentHtml() } }) }
    ]);
  }

  /* ---------------------------------------------------------- Registro */
  App.registerView('word', {
    title: 'Documento',
    mount,
    async show(params, payload) {
      setActions();
      if (payload && payload.file) await openFile(payload.file);
      else if (payload && payload.bundle) await App.task('Preparando documento…', () => openBundle(payload.bundle));
      else if (!state.loaded) {
        const saved = await App.db.get('word:current');
        if (saved && saved.html) {
          setContent(saved.html, saved.name, saved.pageSize);
          state.dirty = !!saved.dirty;
          App.setDirtyBadge(state.dirty);
        }
      }
    },
    hide() { autosave(); },
    isDirty: () => state.dirty,
    unsafeToLeave: () => false,
    onDrop(files) {
      const k = App.fileKind(files[0]);
      if (['docx', 'pdf', 'txt', 'html'].includes(k)) { openFile(files[0]); return true; }
      return false;
    }
  });
})();
