/* =========================================================================
   PDFCTM · Hoja de cálculo (estilo Excel), basada en Jspreadsheet CE
   - Varias hojas con pestañas, barra de fórmulas, más de 400 funciones
   - Acepta nombres de funciones en español (SUMA, PROMEDIO, SI, BUSCARV…)
     y punto y coma como separador; se guardan en formato estándar de Excel
   - Formato: negrita, cursiva, subrayado, tamaño, colores, alineación,
     moneda, porcentaje, decimales; combinar celdas; ordenar; autosuma
   - Abre .xlsx, .xls, .ods, .csv, PDF y tablas de Word; guarda .xlsx/.csv/.pdf
   ========================================================================= */
(function () {
  'use strict';
  const App = window.App;
  const Conv = window.Conv;

  const ES_FUNCS = {
    'SUMA': 'SUM', 'PROMEDIO': 'AVERAGE', 'CONTAR': 'COUNT', 'CONTARA': 'COUNTA', 'CONTAR.BLANCO': 'COUNTBLANK',
    'SI': 'IF', 'SI.ERROR': 'IFERROR', 'Y': 'AND', 'O': 'OR', 'NO': 'NOT', 'MAX': 'MAX', 'MIN': 'MIN',
    'REDONDEAR': 'ROUND', 'REDONDEAR.MAS': 'ROUNDUP', 'REDONDEAR.MENOS': 'ROUNDDOWN', 'ENTERO': 'INT', 'ABS': 'ABS',
    'RAIZ': 'SQRT', 'POTENCIA': 'POWER', 'PRODUCTO': 'PRODUCT', 'RESIDUO': 'MOD', 'MEDIANA': 'MEDIAN', 'MODA': 'MODE',
    'SUMAR.SI': 'SUMIF', 'SUMAR.SI.CONJUNTO': 'SUMIFS', 'CONTAR.SI': 'COUNTIF', 'CONTAR.SI.CONJUNTO': 'COUNTIFS',
    'PROMEDIO.SI': 'AVERAGEIF', 'BUSCARV': 'VLOOKUP', 'BUSCARH': 'HLOOKUP', 'COINCIDIR': 'MATCH', 'INDICE': 'INDEX',
    'CONCATENAR': 'CONCATENATE', 'IZQUIERDA': 'LEFT', 'DERECHA': 'RIGHT', 'EXTRAE': 'MID', 'LARGO': 'LEN',
    'MAYUSC': 'UPPER', 'MINUSC': 'LOWER', 'NOMPROPIO': 'PROPER', 'ESPACIOS': 'TRIM', 'TEXTO': 'TEXT', 'VALOR': 'VALUE',
    'HOY': 'TODAY', 'AHORA': 'NOW', 'AÑO': 'YEAR', 'MES': 'MONTH', 'DIA': 'DAY', 'DÍA': 'DAY', 'ALEATORIO': 'RAND',
    'ALEATORIO.ENTRE': 'RANDBETWEEN', 'PI': 'PI', 'SUMAPRODUCTO': 'SUMPRODUCT', 'ESBLANCO': 'ISBLANK', 'ESNUMERO': 'ISNUMBER',
    'DESVEST': 'STDEV', 'VAR': 'VAR', 'TRUNCAR': 'TRUNC', 'SUSTITUIR': 'SUBSTITUTE', 'ENCONTRAR': 'FIND', 'HALLAR': 'SEARCH',
    'REPETIR': 'REPT', 'PAGO': 'PMT', 'VA': 'PV', 'VF': 'FV', 'TASA': 'RATE'
  };

  const TEXT_ES = {
    noRecordsFound: 'Sin registros', showingPage: 'Página {0} de {1}', show: 'Mostrar ', search: 'Buscar', entries: ' filas',
    columnName: 'Nombre de columna', insertANewColumnBefore: 'Insertar columna a la izquierda', insertANewColumnAfter: 'Insertar columna a la derecha',
    deleteSelectedColumns: 'Eliminar columnas seleccionadas', renameThisColumn: 'Renombrar columna', orderAscending: 'Ordenar A → Z',
    orderDescending: 'Ordenar Z → A', insertANewRowBefore: 'Insertar fila arriba', insertANewRowAfter: 'Insertar fila abajo',
    deleteSelectedRows: 'Eliminar filas seleccionadas', editComments: 'Editar comentario', addComments: 'Agregar comentario',
    comments: 'Comentarios', clearComments: 'Borrar comentarios', copy: 'Copiar', paste: 'Pegar', saveAs: 'Guardar como…', about: 'Acerca de',
    areYouSureToDeleteTheSelectedRows: '¿Eliminar las filas seleccionadas?', areYouSureToDeleteTheSelectedColumns: '¿Eliminar las columnas seleccionadas?',
    thisActionWillDestroyAnyExistingMergedCellsAreYouSure: 'Esta acción deshace las celdas combinadas. ¿Continuar?',
    thisActionWillClearYourSearchResultsAreYouSure: 'Esta acción borra la búsqueda. ¿Continuar?',
    thereIsAConflictWithAnotherMergedCell: 'Hay conflicto con otra celda combinada', invalidMergeProperties: 'Combinación no válida',
    cellAlreadyMerged: 'La celda ya está combinada', noCellsSelected: 'No hay celdas seleccionadas'
  };

  const state = { name: 'Libro sin título', sheets: [], active: 0, dirty: false, loaded: false, sel: null };
  let root, tb, fxRef, fxInput, host, tabsBar, emptyBox, saveTimer;

  /* ------------------------------------------------------------ Interfaz */
  function mount(el) {
    root = el;
    tb = App.ui.toolbar([
      { id: 'undo', icon: 'undo', label: 'Deshacer', onClick: () => inst() && inst().undo() },
      { id: 'redo', icon: 'redo', label: 'Rehacer', onClick: () => inst() && inst().redo() },
      { type: 'sep' },
      { id: 'bold', icon: 'bold', label: 'Negrita', onClick: () => toggleStyle('font-weight', 'bold') },
      { id: 'italic', icon: 'italic', label: 'Cursiva', onClick: () => toggleStyle('font-style', 'italic') },
      { id: 'underline', icon: 'underline', label: 'Subrayado', onClick: () => toggleStyle('text-decoration', 'underline') },
      { type: 'number', id: 'size', label: 'Tamaño de letra', value: 11, min: 6, max: 48, onChange: (v) => setStyle('font-size', v + 'pt') },
      { type: 'color', id: 'color', icon: 'textColor', label: 'Color de texto', value: '#c00000', onChange: (v) => setStyle('color', v) },
      { type: 'color', id: 'fill', icon: 'fill', label: 'Color de relleno', value: '#fff2cc', onChange: (v) => setStyle('background-color', v) },
      { type: 'sep' },
      { id: 'left', icon: 'alignLeft', label: 'Alinear a la izquierda', onClick: () => setStyle('text-align', 'left') },
      { id: 'center', icon: 'alignCenter', label: 'Centrar', onClick: () => setStyle('text-align', 'center') },
      { id: 'right', icon: 'alignRight', label: 'Alinear a la derecha', onClick: () => setStyle('text-align', 'right') },
      { type: 'sep' },
      { id: 'money', icon: 'money', label: 'Formato moneda ($)', onClick: () => setFormat('money') },
      { id: 'percent', icon: 'percent', label: 'Formato porcentaje (%)', onClick: () => setFormat('percent') },
      { id: 'dec', icon: 'hash', label: 'Número con 2 decimales', onClick: () => setFormat('number2') },
      { id: 'sum', icon: 'sigma', label: 'Autosuma', onClick: autoSum },
      { type: 'sep' },
      { id: 'row', icon: 'rowAdd', label: 'Insertar fila abajo', onClick: () => insertRow(false) },
      { id: 'col', icon: 'colAdd', label: 'Insertar columna a la derecha', onClick: () => insertCol(false) },
      { id: 'rowdel', icon: 'rowDel', label: 'Eliminar filas seleccionadas', onClick: deleteRows },
      { id: 'coldel', icon: 'colDel', label: 'Eliminar columnas seleccionadas', onClick: deleteCols },
      { id: 'merge', icon: 'mergeCells', label: 'Combinar o separar celdas', onClick: toggleMerge },
      { id: 'asc', icon: 'sortAsc', label: 'Ordenar A → Z por la columna', onClick: () => sort(0) },
      { id: 'desc', icon: 'sortDesc', label: 'Ordenar Z → A por la columna', onClick: () => sort(1) },
      { id: 'clear', icon: 'eraser', label: 'Borrar contenido y formato', onClick: clearCells }
    ]);

    const fx = App.el('div', { class: 'fx-bar' });
    fxRef = App.el('span', { class: 'fx-ref', text: 'A1' });
    fxInput = App.el('input', { class: 'fx-input', type: 'text', placeholder: 'Escribe un valor o una fórmula (ej. =SUMA(A1:A5))', autocomplete: 'off', autocapitalize: 'off', spellcheck: 'false', enterkeyhint: 'done' });
    const fxOk = App.el('button', { type: 'button', class: 'fx-ok', 'aria-label': 'Aplicar', html: App.icon('check', 18) });
    fx.append(fxRef, App.el('span', { class: 'fx-label', text: 'fx' }), fxInput, fxOk);
    fxInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') { e.preventDefault(); applyFx(true); }
      if (e.key === 'Escape') { fxInput.blur(); syncFx(); }
    });
    fxOk.addEventListener('click', () => applyFx(true));

    host = App.el('div', { class: 'sheet-host' });
    emptyBox = App.ui.emptyState({
      icon: 'fileSheet', color: '#16a34a', title: 'Hoja de cálculo',
      text: 'Crea un libro nuevo o abre un Excel (.xlsx, .xls), .ods, .csv, o un PDF con tablas.',
      actions: [
        { label: 'Libro en blanco', icon: 'plus', primary: true, onClick: () => newBook() },
        { label: 'Abrir archivo', icon: 'open', onClick: pickFile }
      ]
    });
    host.appendChild(emptyBox);

    tabsBar = App.el('div', { class: 'sheet-tabs' });

    root.append(tb, fx, host, tabsBar);

    let rt;
    window.addEventListener('resize', () => { clearTimeout(rt); rt = setTimeout(fitSize, 150); });
    showEmpty(true);
  }

  function setActions() {
    App.setActions([
      { icon: 'open', label: 'Abrir archivo', short: 'Abrir', onClick: pickFile },
      { icon: 'menu', label: 'Archivo: nuevo, exportar, convertir', short: 'Archivo', onClick: fileMenu },
      { icon: 'download', label: 'Guardar como Excel (.xlsx)', short: 'Guardar', primary: true, onClick: saveXlsx }
    ]);
    App.setDocName(state.loaded ? state.name : 'Hoja de cálculo');
    App.setDirtyBadge(state.dirty);
  }

  function showEmpty(on) {
    emptyBox.hidden = !on;
    tb.classList.toggle('is-disabled', on);
    root.querySelector('.fx-bar').classList.toggle('is-disabled', on);
    tabsBar.hidden = on;
  }

  /* --------------------------------------------------- Hojas e instancias */
  const inst = () => (state.sheets[state.active] ? state.sheets[state.active].inst : null);
  const cur = () => state.sheets[state.active];
  const cellName = (x, y) => window.jspreadsheet.getColumnNameFromId([x, y]);

  function cssToStyle(s) {
    if (!s) return '';
    const out = [];
    if (s.b) out.push('font-weight:bold');
    if (s.i) out.push('font-style:italic');
    if (s.u) out.push('text-decoration:underline');
    if (s.size) out.push(`font-size:${s.size}pt`);
    if (s.color) out.push('color:' + s.color);
    if (s.bg) out.push('background-color:' + s.bg);
    if (s.align) out.push('text-align:' + s.align);
    return out.join(';');
  }

  function styleToObj(css) {
    if (!css) return null;
    const s = {};
    const get = (p) => { const m = css.match(new RegExp('(?:^|;)\\s*' + p + '\\s*:\\s*([^;]+)', 'i')); return m ? m[1].trim() : ''; };
    if (/bold|[6-9]00/.test(get('font-weight'))) s.b = true;
    if (/italic/.test(get('font-style'))) s.i = true;
    if (/underline/.test(get('text-decoration'))) s.u = true;
    const fs = get('font-size');
    if (fs) { const n = parseFloat(fs); if (n) s.size = /px/.test(fs) ? Math.round(n * 0.75) : n; }
    const c = Conv.cssColorToHex(get('color'));
    if (c && c !== '#000000') s.color = c;
    const bg = Conv.cssColorToHex(get('background-color'));
    if (bg && bg !== '#ffffff') s.bg = bg;
    const al = get('text-align');
    if (['left', 'center', 'right'].includes(al)) s.align = al;
    return Object.keys(s).length ? s : null;
  }

  function buildSheet(model) {
    const el = App.el('div', { class: 'sheet-pane' });
    host.appendChild(el);
    const rows = model.rows || [];
    const ncols = Math.max(26, ...rows.map((r) => (r ? r.length : 0)), (model.colWidths || []).length);
    const nrows = Math.max(60, rows.length + 20);
    const data = [];
    const style = {};
    const fmts = {};
    rows.forEach((r, y) => {
      data[y] = [];
      (r || []).forEach((c, x) => {
        if (!c) { data[y][x] = ''; return; }
        data[y][x] = c.f ? '=' + String(c.f).replace(/^=/, '') : (c.v == null ? '' : c.v);
        if (c.s) {
          const css = cssToStyle(c.s);
          if (css) style[cellName(x, y)] = css;
          if (c.s.fmt) fmts[cellName(x, y)] = c.s.fmt;
        }
      });
    });
    const widths = model.colWidths || [];
    const columns = [];
    for (let i = 0; i < ncols; i++) columns.push({ type: 'text', width: Math.round(widths[i] || 100), align: 'left' });
    const mergeCells = {};
    (model.merges || []).forEach((m) => { if (m.cs > 1 || m.rs > 1) mergeCells[cellName(m.c, m.r)] = [m.cs, m.rs]; });

    const sheet = { name: model.name || 'Hoja' + (state.sheets.length + 1), el, fmts, inst: null };
    sheet.inst = window.jspreadsheet(el, {
      data: data.length ? data : [[]],
      columns,
      minDimensions: [ncols, nrows],
      defaultColWidth: 100,
      tableOverflow: true,
      tableWidth: host.clientWidth + 'px',
      tableHeight: host.clientHeight + 'px',
      style,
      mergeCells,
      allowComments: false,
      columnSorting: true,
      wordWrap: false,
      parseFormulas: true,
      autoIncrement: true,
      text: TEXT_ES,
      about: false,
      contextMenu: contextMenu,
      onselection: (instance, x1, y1, x2, y2) => {
        state.sel = { x1: Math.min(x1, x2), y1: Math.min(y1, y2), x2: Math.max(x1, x2), y2: Math.max(y1, y2) };
        syncFx();
      },
      onbeforechange: (instance, cell, x, y, value) => normalizeInput(value),
      onchange: () => { markDirty(); },
      onafterchanges: () => { applyFormats(sheet); syncFx(); },
      oninsertrow: markDirty, ondeleterow: markDirty, oninsertcolumn: markDirty, ondeletecolumn: markDirty,
      onresizecolumn: markDirty, onmerge: markDirty, onsort: () => { markDirty(); applyFormats(sheet); }, onchangestyle: markDirty,
      onundo: () => applyFormats(sheet), onredo: () => applyFormats(sheet)
    });
    applyFormats(sheet);
    return sheet;
  }

  /** SUMA(A1;A2) → SUM(A1,A2); 1,5 → 1.5 */
  function normalizeInput(value) {
    if (typeof value !== 'string') return value;
    const v = value.trim();
    if (v.startsWith('=')) {
      let out = '';
      let inStr = false;
      for (let i = 0; i < v.length; i++) {
        const ch = v[i];
        if (ch === '"') inStr = !inStr;
        out += !inStr && ch === ';' ? ',' : ch;
      }
      out = out.replace(/([A-ZÁÉÍÓÚÑ][A-ZÁÉÍÓÚÑ.]*)\s*\(/gi, (m, name) => {
        const en = ES_FUNCS[name.toUpperCase()];
        return (en || name.toUpperCase()) + '(';
      });
      return out;
    }
    if (/^-?\d+,\d+$/.test(v)) return v.replace(',', '.');
    if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(v)) return v.replace(/\./g, '').replace(',', '.');
    return value;
  }

  function fmtValue(n, f) {
    if (f === 'money') return '$' + n.toLocaleString('es-CL', { maximumFractionDigits: 0 });
    if (f === 'percent') return (n * 100).toLocaleString('es-CL', { maximumFractionDigits: 2 }) + '%';
    if (f === 'number2') return n.toLocaleString('es-CL', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    return String(n);
  }

  function applyFormats(sheet) {
    const s = sheet || cur();
    if (!s || !s.inst) return;
    Object.entries(s.fmts).forEach(([name, f]) => {
      const td = s.inst.getCell(name);
      if (!td) return;
      const [x, y] = window.jspreadsheet.getIdFromColumnName(name, true);
      const raw = s.inst.getValueFromCoords(x, y, true);
      const n = typeof raw === 'number' ? raw : parseFloat(String(raw).replace(',', '.'));
      if (raw === '' || raw == null || isNaN(n)) return;
      td.textContent = fmtValue(n, f);
      if (!td.style.textAlign) td.style.textAlign = 'right';
    });
  }

  function fitSize() {
    state.sheets.forEach((s) => {
      if (!s.inst || !s.inst.content) return;
      s.inst.content.style.width = host.clientWidth + 'px';
      s.inst.content.style.maxHeight = host.clientHeight + 'px';
      s.inst.content.style.height = host.clientHeight + 'px';
    });
  }

  function renderTabs() {
    tabsBar.innerHTML = '';
    const list = App.el('div', { class: 'tabs-list' });
    state.sheets.forEach((s, i) => {
      const t = App.el('button', {
        type: 'button', class: 'sheet-tab' + (i === state.active ? ' active' : ''), text: s.name,
        onclick: () => { if (i === state.active) sheetMenu(i); else switchTo(i); }
      });
      t.addEventListener('dblclick', () => renameSheet(i));
      list.appendChild(t);
    });
    tabsBar.append(
      App.el('button', { type: 'button', class: 'tb-btn', 'aria-label': 'Agregar hoja', title: 'Agregar hoja', html: App.icon('plus', 18), onclick: addSheet }),
      list
    );
  }

  function switchTo(i) {
    state.active = App.clamp(i, 0, state.sheets.length - 1);
    state.sheets.forEach((s, k) => { s.el.hidden = k !== state.active; });
    state.sel = null;
    renderTabs();
    fitSize();
    syncFx();
  }

  function addSheet() {
    let n = state.sheets.length + 1;
    while (state.sheets.some((s) => s.name === 'Hoja' + n)) n++;
    state.sheets.push(buildSheet({ name: 'Hoja' + n, rows: [] }));
    switchTo(state.sheets.length - 1);
    markDirty();
  }

  async function renameSheet(i) {
    const v = await App.form('Nombre de la hoja', [{ name: 'name', label: 'Nombre', value: state.sheets[i].name }], 'Cambiar');
    if (!v || !v.name.trim()) return;
    state.sheets[i].name = v.name.trim().slice(0, 31);
    renderTabs();
    markDirty();
  }

  function sheetMenu(i) {
    App.actionSheet('Hoja: ' + state.sheets[i].name, [
      { icon: 'text', label: 'Cambiar nombre', onClick: () => renameSheet(i) },
      { icon: 'duplicate', label: 'Duplicar hoja', onClick: () => duplicateSheet(i) },
      { icon: 'chevLeft', label: 'Mover a la izquierda', disabled: i === 0, onClick: () => moveSheet(i, -1) },
      { icon: 'chevRight', label: 'Mover a la derecha', disabled: i === state.sheets.length - 1, onClick: () => moveSheet(i, 1) },
      { icon: 'trash', label: 'Eliminar hoja', danger: true, disabled: state.sheets.length <= 1, onClick: () => deleteSheet(i) }
    ]);
  }

  function duplicateSheet(i) {
    const model = sheetToModel(state.sheets[i]);
    model.name = state.sheets[i].name + ' (2)';
    state.sheets.splice(i + 1, 0, buildSheet(model));
    host.insertBefore(state.sheets[i + 1].el, state.sheets[i].el.nextSibling);
    switchTo(i + 1);
    markDirty();
  }

  function moveSheet(i, d) {
    const j = i + d;
    const [s] = state.sheets.splice(i, 1);
    state.sheets.splice(j, 0, s);
    switchTo(j);
    markDirty();
  }

  async function deleteSheet(i) {
    if (!(await App.confirm(`¿Eliminar la hoja "${state.sheets[i].name}"?`, 'Eliminar', true))) return;
    const [s] = state.sheets.splice(i, 1);
    try { window.jspreadsheet.destroy(s.el); } catch (_) { /* nada */ }
    s.el.remove();
    switchTo(Math.min(i, state.sheets.length - 1));
    markDirty();
  }

  /* ----------------------------------------------- Barra de fórmulas */
  function selCells() {
    const s = state.sel;
    if (!s) return [];
    const out = [];
    for (let y = s.y1; y <= s.y2; y++) for (let x = s.x1; x <= s.x2; x++) out.push([x, y]);
    return out;
  }

  function syncFx() {
    const s = state.sel;
    if (!s || !inst()) { fxRef.textContent = '—'; fxInput.value = ''; return; }
    const a = cellName(s.x1, s.y1);
    fxRef.textContent = s.x1 === s.x2 && s.y1 === s.y2 ? a : `${a}:${cellName(s.x2, s.y2)}`;
    if (document.activeElement !== fxInput) {
      const v = inst().getValueFromCoords(s.x1, s.y1);
      fxInput.value = v == null ? '' : String(v);
    }
    const st = (inst().getStyle(a) || '');
    tb.setActive('bold', /font-weight:\s*bold/.test(st));
    tb.setActive('italic', /font-style:\s*italic/.test(st));
    tb.setActive('underline', /text-decoration:\s*underline/.test(st));
  }

  function applyFx(moveDown) {
    const s = state.sel;
    if (!s || !inst()) { App.toast('Primero toca una celda.', 'info'); return; }
    const val = normalizeInput(fxInput.value);
    inst().setValueFromCoords(s.x1, s.y1, val, true);
    markDirty();
    applyFormats();
    if (moveDown) {
      const ny = s.y1 + 1;
      inst().updateSelectionFromCoords(s.x1, ny, s.x1, ny);
    }
    fxInput.blur();
  }

  /* ------------------------------------------------------- Formato */
  function needSel() {
    if (!inst() || !state.sel) { App.toast('Selecciona una o más celdas primero.', 'info'); return false; }
    return true;
  }

  function setStyle(prop, value) {
    if (!needSel()) return;
    const map = {};
    selCells().forEach(([x, y]) => { map[cellName(x, y)] = `${prop}: ${value}`; });
    Object.entries(map).forEach(([name]) => inst().setStyle(name, prop, value));
    markDirty();
    syncFx();
  }

  function toggleStyle(prop, value) {
    if (!needSel()) return;
    const first = inst().getStyle(cellName(state.sel.x1, state.sel.y1)) || '';
    const on = new RegExp(prop + ':\\s*' + value).test(first);
    setStyle(prop, on ? 'normal' : value);
    if (on && prop === 'text-decoration') setStyle(prop, 'none');
  }

  function setFormat(f) {
    if (!needSel()) return;
    const s = cur();
    const cells = selCells();
    const allSame = cells.every(([x, y]) => s.fmts[cellName(x, y)] === f);
    cells.forEach(([x, y]) => {
      const n = cellName(x, y);
      if (allSame) delete s.fmts[n]; else s.fmts[n] = f;
    });
    // Repinta valores sin formato
    if (allSame) cells.forEach(([x, y]) => { inst().updateCell(x, y, inst().getValueFromCoords(x, y), true); });
    applyFormats();
    markDirty();
  }

  function autoSum() {
    if (!needSel()) return;
    const s = state.sel;
    let range, tx, ty;
    if (s.y2 > s.y1 || s.x1 === s.x2) {
      // Suma vertical: resultado debajo de cada columna
      for (let x = s.x1; x <= s.x2; x++) {
        let y1 = s.y1, y2 = s.y2;
        if (y1 === y2) { // una celda: suma los números de arriba
          ty = y1;
          y2 = y1 - 1;
          y1 = y2;
          while (y1 > 0 && inst().getValueFromCoords(x, y1 - 1) !== '' && !isNaN(parseFloat(inst().getValueFromCoords(x, y1 - 1, true)))) y1--;
          if (y2 < 0) { App.toast('No hay números arriba para sumar.', 'info'); return; }
          range = `${cellName(x, y1)}:${cellName(x, y2)}`;
          inst().setValueFromCoords(x, ty, `=SUM(${range})`, true);
        } else {
          range = `${cellName(x, y1)}:${cellName(x, y2)}`;
          ty = y2 + 1;
          inst().setValueFromCoords(x, ty, `=SUM(${range})`, true);
        }
      }
    } else {
      range = `${cellName(s.x1, s.y1)}:${cellName(s.x2, s.y1)}`;
      tx = s.x2 + 1;
      inst().setValueFromCoords(tx, s.y1, `=SUM(${range})`, true);
    }
    markDirty();
  }

  function insertRow(before) {
    if (!needSel()) return;
    inst().insertRow(1, before ? state.sel.y1 : state.sel.y2, !!before);
  }
  function insertCol(before) {
    if (!needSel()) return;
    inst().insertColumn(1, before ? state.sel.x1 : state.sel.x2, !!before, { type: 'text', width: 100 });
  }
  function deleteRows() {
    if (!needSel()) return;
    inst().deleteRow(state.sel.y1, state.sel.y2 - state.sel.y1 + 1);
  }
  function deleteCols() {
    if (!needSel()) return;
    inst().deleteColumn(state.sel.x1, state.sel.x2 - state.sel.x1 + 1);
  }

  function toggleMerge() {
    if (!needSel()) return;
    const s = state.sel;
    const name = cellName(s.x1, s.y1);
    const merges = inst().getMerge() || {};
    if (merges[name]) { inst().removeMerge(name); markDirty(); return; }
    if (s.x1 === s.x2 && s.y1 === s.y2) { App.toast('Selecciona dos o más celdas para combinarlas.', 'info'); return; }
    try { inst().setMerge(name, s.x2 - s.x1 + 1, s.y2 - s.y1 + 1); } catch (err) { App.toast('No se pudo combinar: ' + err.message, 'warning'); }
    markDirty();
  }

  function sort(order) {
    if (!needSel()) return;
    inst().orderBy(state.sel.x1, order);
  }

  function clearCells() {
    if (!needSel()) return;
    const cells = selCells();
    cells.forEach(([x, y]) => {
      const n = cellName(x, y);
      delete cur().fmts[n];
      inst().setValueFromCoords(x, y, '', true);
      inst().resetStyle ? inst().resetStyle(n) : null;
    });
    markDirty();
  }

  function contextMenu(obj, x, y) {
    const items = [];
    const hasCell = x != null && y != null;
    if (hasCell) {
      items.push({ title: 'Insertar fila arriba', onclick: () => obj.insertRow(1, parseInt(y, 10), true) });
      items.push({ title: 'Insertar fila abajo', onclick: () => obj.insertRow(1, parseInt(y, 10)) });
      items.push({ title: 'Eliminar fila(s)', onclick: () => obj.deleteRow(obj.getSelectedRows().length ? undefined : parseInt(y, 10)) });
      items.push({ type: 'line' });
      items.push({ title: 'Insertar columna a la izquierda', onclick: () => obj.insertColumn(1, parseInt(x, 10), true) });
      items.push({ title: 'Insertar columna a la derecha', onclick: () => obj.insertColumn(1, parseInt(x, 10)) });
      items.push({ title: 'Eliminar columna(s)', onclick: () => obj.deleteColumn(obj.getSelectedColumns().length ? undefined : parseInt(x, 10)) });
      items.push({ type: 'line' });
      items.push({ title: 'Ordenar A → Z', onclick: () => obj.orderBy(parseInt(x, 10), 0) });
      items.push({ title: 'Ordenar Z → A', onclick: () => obj.orderBy(parseInt(x, 10), 1) });
      items.push({ type: 'line' });
      items.push({ title: 'Copiar', shortcut: 'Ctrl + C', onclick: () => obj.copy(true) });
      if (navigator.clipboard && navigator.clipboard.readText) {
        items.push({
          title: 'Pegar', shortcut: 'Ctrl + V', onclick: () => {
            if (obj.selectedCell) navigator.clipboard.readText().then((t) => obj.paste(obj.selectedCell[0], obj.selectedCell[1], t)).catch(() => App.toast('Usa Ctrl+V para pegar.', 'info'));
          }
        });
      }
      items.push({ title: 'Combinar / separar celdas', onclick: toggleMerge });
    }
    return items;
  }

  /* ------------------------------------------------------ Modelo */
  function sheetToModel(s) {
    const i = s.inst;
    const raw = i.getData();
    const styles = i.getStyle() || {};
    const rows = raw.map((r, y) => r.map((v, x) => {
      const name = cellName(x, y);
      const css = styles[name];
      const st = styleToObj(css);
      const fmt = s.fmts[name];
      if (fmt) { if (st) st.fmt = fmt; }
      const style = st || (fmt ? { fmt } : null);
      if ((v === '' || v == null) && !style) return null;
      if (typeof v === 'string' && v.startsWith('=')) {
        let computed = i.getValueFromCoords(x, y, true);
        const n = typeof computed === 'number' ? computed : (computed !== '' && !isNaN(Number(computed)) ? Number(computed) : computed);
        return { v: n, f: v.slice(1), s: style };
      }
      const num = typeof v === 'number' ? v : (v !== '' && /^-?\d+(\.\d+)?(e[-+]?\d+)?$/i.test(String(v).trim()) ? Number(v) : v);
      return { v: num, f: null, s: style };
    }));
    const merges = Object.entries(i.getMerge() || {}).map(([name, [cs, rs]]) => {
      const [c, r] = window.jspreadsheet.getIdFromColumnName(name, true);
      return { r, c, rs, cs };
    });
    const widths = (i.getWidth() || []).map((w) => parseInt(w, 10) || 100);
    // Recorta filas/columnas vacías al final
    const trimmed = Conv.trimSheet(rows);
    const maxCol = Math.max(0, ...trimmed.map((r) => r.length), ...merges.map((m) => m.c + m.cs));
    return { name: s.name, rows: trimmed, colWidths: widths.slice(0, Math.max(maxCol, 1)), merges };
  }

  function toModel() {
    return state.sheets.map(sheetToModel);
  }

  /* ---------------------------------------------------- Documento */
  function markDirty() {
    state.dirty = true;
    App.setDirtyBadge(true);
    clearTimeout(saveTimer);
    saveTimer = setTimeout(autosave, 1200);
  }

  async function autosave() {
    if (!state.loaded || !state.sheets.length) return;
    try {
      await App.db.set('excel:current', { sheets: toModel(), name: state.name, dirty: state.dirty, at: Date.now() });
    } catch (err) { console.warn('Autoguardado de hoja falló', err); }
  }

  async function setBook(sheets, name) {
    await App.lib('sheet');
    state.sheets.forEach((s) => { try { window.jspreadsheet.destroy(s.el); } catch (_) { /* nada */ } s.el.remove(); });
    state.sheets = [];
    state.name = name || 'Libro sin título';
    state.loaded = true;
    showEmpty(false);
    await new Promise((r) => requestAnimationFrame(r));
    (sheets && sheets.length ? sheets : [{ name: 'Hoja1', rows: [] }]).forEach((m) => state.sheets.push(buildSheet(m)));
    switchTo(0);
    state.dirty = false;
    setActions();
    autosave();
    setTimeout(fitSize, 50);
  }

  function newBook() {
    return setBook([{ name: 'Hoja1', rows: [] }], 'Libro sin título');
  }

  async function pickFile() {
    const files = await App.pickFiles('.xlsx,.xlsm,.xls,.ods,.csv,.tsv,.pdf,.docx,.pptx,.html');
    if (files[0]) await openFile(files[0]);
  }

  async function openFile(file) {
    if (state.dirty && state.loaded && !(await App.confirm('Tienes cambios sin guardar. ¿Abrir otro archivo?', 'Abrir'))) return;
    await App.task('Abriendo ' + file.name + '…', async () => {
      const bundle = await Conv.importFile(file);
      await openBundle(bundle);
    });
  }

  async function openBundle(bundle) {
    const sheets = await Conv.bundleToSheets(bundle, { onProgress: (n, t) => App.busyText(`Leyendo página ${n} de ${t}…`) });
    await setBook(sheets, App.baseName(bundle.name));
    if (bundle.kind === 'pdf') App.toast('Tablas del PDF convertidas a hojas (una por página). Revisa las columnas.', 'info');
  }

  async function saveXlsx() {
    if (!state.loaded) { App.toast('Primero crea o abre un libro.', 'warning'); return; }
    await App.task('Generando Excel…', async () => {
      const blob = await Conv.sheetsToXlsx(toModel());
      App.download(blob, App.safeFileName(state.name) + '.xlsx');
      state.dirty = false;
      App.setDirtyBadge(false);
      autosave();
      App.toast('Libro guardado como Excel (.xlsx).', 'success');
    });
  }

  async function exportAs(target) {
    if (!state.loaded) return;
    await App.task('Exportando…', async () => {
      const sheets = toModel();
      if (target === 'csv') {
        const s = sheets[state.active];
        App.download(Conv.sheetToCsv(s), App.safeFileName(state.name + ' - ' + s.name) + '.csv');
        return;
      }
      const r = await Conv.exportBundle({ name: state.name + '.xlsx', kind: 'xlsx', sheets }, target);
      App.download(r.blob, r.fileName);
      App.toast('Listo: ' + r.fileName, 'success');
    });
  }

  async function rename() {
    const v = await App.form('Nombre del libro', [{ name: 'name', label: 'Nombre', value: state.name }], 'Guardar');
    if (v && v.name) { state.name = v.name.trim(); App.setDocName(state.name); autosave(); }
  }

  function fileMenu() {
    const has = state.loaded;
    App.actionSheet('Archivo', [
      { icon: 'plus', label: 'Nuevo libro', onClick: async () => { if (!state.dirty || await App.confirm('Hay cambios sin guardar. ¿Crear uno nuevo?', 'Crear nuevo')) newBook(); } },
      { icon: 'open', label: 'Abrir…', sub: 'Excel, ODS, CSV, PDF o Word con tablas', onClick: pickFile },
      { icon: 'text', label: 'Cambiar nombre', disabled: !has, onClick: rename },
      { header: 'Guardar y exportar' },
      { icon: 'fileSheet', label: 'Excel (.xlsx)', disabled: !has, onClick: saveXlsx },
      { icon: 'file', label: 'CSV de la hoja actual (.csv)', sub: 'Separado por punto y coma', disabled: !has, onClick: () => exportAs('csv') },
      { icon: 'filePdf', label: 'PDF (.pdf)', disabled: !has, onClick: () => exportAs('pdf') },
      { header: 'Convertir' },
      { icon: 'fileText', label: 'A Word (.docx)', disabled: !has, onClick: () => exportAs('docx') },
      { icon: 'fileSlides', label: 'A PowerPoint (.pptx)', disabled: !has, onClick: () => exportAs('pptx') },
      { header: 'Ayuda' },
      { icon: 'info', label: 'Fórmulas en español', sub: 'Escribe =SUMA(A1:A5) o =SUM(A1:A5); también ; como separador', onClick: () => {} }
    ]);
  }

  /* ---------------------------------------------------------- Registro */
  App.registerView('excel', {
    title: 'Hoja de cálculo',
    mount,
    async show(params, payload) {
      setActions();
      if (payload && payload.file) await openFile(payload.file);
      else if (payload && payload.bundle) await App.task('Preparando hoja…', () => openBundle(payload.bundle));
      else if (!state.loaded) {
        const saved = await App.db.get('excel:current');
        if (saved && saved.sheets) {
          await App.task('Recuperando tu libro…', () => setBook(saved.sheets, saved.name));
          state.dirty = !!saved.dirty;
          App.setDirtyBadge(state.dirty);
        }
      } else setTimeout(fitSize, 30);
    },
    hide() { autosave(); },
    isDirty: () => state.dirty,
    unsafeToLeave: () => false,
    onDrop(files) {
      const k = App.fileKind(files[0]);
      if (['xlsx', 'pdf', 'docx', 'html'].includes(k)) { openFile(files[0]); return true; }
      return false;
    }
  });
})();
