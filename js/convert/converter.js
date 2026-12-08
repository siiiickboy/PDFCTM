/* =========================================================================
   PDFCTM · Conversor universal
   PDF, Word, Excel, PowerPoint, imágenes, HTML y texto entre sí.
   Herramientas: unir PDF e imágenes a PDF.
   ========================================================================= */
(function () {
  'use strict';
  const App = window.App;
  const Conv = window.Conv;

  const KINDS = {
    pdf: { label: 'PDF', icon: 'filePdf', color: '#dc2626' },
    docx: { label: 'Word', icon: 'fileText', color: '#2563eb' },
    xlsx: { label: 'Excel', icon: 'fileSheet', color: '#16a34a' },
    pptx: { label: 'PowerPoint', icon: 'fileSlides', color: '#ea580c' },
    image: { label: 'Imagen', icon: 'image', color: '#7c3aed' },
    html: { label: 'HTML', icon: 'file', color: '#0891b2' },
    txt: { label: 'Texto', icon: 'text', color: '#475569' }
  };
  const TARGETS = [
    { id: 'docx', label: 'Word', ext: '.docx', icon: 'fileText', color: '#2563eb' },
    { id: 'pdf', label: 'PDF', ext: '.pdf', icon: 'filePdf', color: '#dc2626' },
    { id: 'xlsx', label: 'Excel', ext: '.xlsx', icon: 'fileSheet', color: '#16a34a' },
    { id: 'pptx', label: 'PowerPoint', ext: '.pptx', icon: 'fileSlides', color: '#ea580c' },
    { id: 'png', label: 'Imágenes', ext: '.png (zip)', icon: 'image', color: '#7c3aed' },
    { id: 'csv', label: 'CSV', ext: '.csv', icon: 'fileSheet', color: '#15803d' },
    { id: 'html', label: 'Página web', ext: '.html', icon: 'file', color: '#0891b2' },
    { id: 'txt', label: 'Texto', ext: '.txt', icon: 'text', color: '#475569' }
  ];
  const ACCEPT = {
    pdf: 'application/pdf,.pdf', docx: '.docx', xlsx: '.xlsx,.xls,.xlsm,.ods,.csv', pptx: '.pptx',
    image: 'image/*', all: '.pdf,.docx,.xlsx,.xls,.xlsm,.ods,.csv,.pptx,.txt,.md,.html,.htm,image/*'
  };
  const EDITOR_FOR = { docx: 'word', xlsx: 'excel', pptx: 'ppt', pdf: 'pdf' };

  const state = { files: [], target: null, tool: null, result: null, hint: null };
  let root, body;

  function mount(el) {
    root = el;
    body = App.el('div', { class: 'conv-scroll' });
    root.appendChild(body);
  }

  function render() {
    body.innerHTML = '';
    const wrap = App.el('div', { class: 'conv-wrap' });
    body.appendChild(wrap);

    // Herramientas
    const tools = App.el('div', { class: 'conv-tools' });
    [
      { id: null, label: 'Convertir', icon: 'convert' },
      { id: 'merge', label: 'Unir PDF', icon: 'merge' },
      { id: 'images', label: 'Imágenes a PDF', icon: 'image' }
    ].forEach((t) => {
      tools.appendChild(App.el('button', {
        type: 'button', class: 'conv-tool' + (state.tool === t.id ? ' active' : ''),
        html: App.icon(t.icon, 18) + `<span>${t.label}</span>`,
        onclick: () => { state.tool = t.id; state.files = []; state.result = null; render(); }
      }));
    });
    wrap.appendChild(tools);

    if (state.tool === 'merge') return renderMerge(wrap);
    if (state.tool === 'images') return renderImages(wrap);

    // Paso 1: archivo
    const step1 = App.el('section', { class: 'conv-step' });
    step1.innerHTML = `<h2><span class="step-n">1</span> Elige el archivo</h2>`;
    if (!state.files.length) {
      const drop = App.el('button', { type: 'button', class: 'conv-drop' });
      const hintKind = state.hint && KINDS[state.hint] ? KINDS[state.hint].label : null;
      drop.innerHTML = `${App.icon('upload', 30)}<strong>${hintKind ? 'Seleccionar ' + hintKind : 'Seleccionar archivo'}</strong>
        <small>PDF, Word, Excel, PowerPoint, imágenes, HTML o texto. ${App.isTouch() ? '' : 'También puedes arrastrarlo aquí.'}</small>`;
      drop.addEventListener('click', pick);
      step1.appendChild(drop);
    } else {
      const f = state.files[0];
      const kind = App.fileKind(f);
      const k = KINDS[kind] || { label: kind.toUpperCase(), icon: 'file', color: '#64748b' };
      const card = App.el('div', { class: 'conv-file' });
      card.innerHTML = `<span class="conv-file-ico" style="--c:${k.color}">${App.icon(k.icon, 22)}</span>
        <span class="conv-file-info"><strong>${App.escapeHtml(f.name)}</strong><small>${k.label} · ${fmtSize(f.size)}${state.files.length > 1 ? ` · y ${state.files.length - 1} más` : ''}</small></span>`;
      card.appendChild(App.el('button', { type: 'button', class: 'btn btn-ghost btn-sm', text: 'Cambiar', onclick: pick }));
      step1.appendChild(card);
    }
    wrap.appendChild(step1);

    // Paso 2: formato de salida
    const step2 = App.el('section', { class: 'conv-step' + (state.files.length ? '' : ' disabled') });
    step2.innerHTML = `<h2><span class="step-n">2</span> Convertir a</h2>`;
    const grid = App.el('div', { class: 'conv-targets' });
    const srcKind = state.files.length ? App.fileKind(state.files[0]) : null;
    TARGETS.forEach((t) => {
      const same = (srcKind === t.id) || (srcKind === 'image' && t.id === 'png') || (srcKind === 'txt' && t.id === 'txt') || (srcKind === 'html' && t.id === 'html');
      const b = App.el('button', {
        type: 'button', class: 'conv-target' + (state.target === t.id ? ' active' : ''), disabled: !state.files.length || same,
        html: `<span class="ct-ico" style="--c:${t.color}">${App.icon(t.icon, 22)}</span><span class="ct-label">${t.label}</span><span class="ct-ext">${t.ext}</span>`,
        onclick: () => { state.target = t.id; state.result = null; render(); }
      });
      grid.appendChild(b);
    });
    step2.appendChild(grid);
    wrap.appendChild(step2);

    // Opciones
    const opts = App.el('div', { class: 'conv-options' });
    if (srcKind === 'pdf' && state.target === 'pptx') {
      opts.appendChild(optSelect('pptMode', 'Modo de las diapositivas', [
        { value: 'image', label: 'Idéntico al PDF (cada página como imagen)' },
        { value: 'editable', label: 'Editable (textos e imágenes por separado)' }
      ]));
    }
    if (state.target === 'pdf' && ['docx', 'html', 'txt', 'xlsx', 'image'].includes(srcKind)) {
      opts.appendChild(optSelect('pageSize', 'Tamaño de página', Object.entries(Conv.PAGE_SIZES).map(([k, s]) => ({ value: k, label: s.label })), srcKind === 'image' ? 'a4' : 'letter'));
    }
    if (state.target === 'docx' && srcKind !== 'docx') {
      opts.appendChild(optSelect('pageSize', 'Tamaño de página', Object.entries(Conv.PAGE_SIZES).map(([k, s]) => ({ value: k, label: s.label })), 'letter'));
    }
    if (opts.children.length) wrap.appendChild(opts);

    // Paso 3: convertir
    const step3 = App.el('section', { class: 'conv-step' });
    const go = App.el('button', {
      type: 'button', class: 'btn btn-primary conv-go', disabled: !state.files.length || !state.target,
      html: App.icon('convert', 18) + '<span>Convertir</span>', onclick: convert
    });
    step3.appendChild(go);
    if (srcKind === 'pdf' && ['docx', 'xlsx'].includes(state.target)) {
      step3.appendChild(App.el('p', { class: 'conv-note', text: 'Los PDF con diseño complejo (columnas, tablas sin líneas) pueden necesitar ajustes. Los PDF escaneados se convierten como imagen, sin reconocimiento de texto (OCR).' }));
    }
    wrap.appendChild(step3);

    if (state.result) wrap.appendChild(resultCard());
  }

  function optSelect(name, label, options, value) {
    const sel = App.el('select', { name, class: 'conv-select' });
    options.forEach((o) => sel.appendChild(App.el('option', { value: o.value, text: o.label })));
    if (value) sel.value = value;
    return App.el('label', { class: 'conv-opt' }, [App.el('span', { text: label }), sel]);
  }

  function readOpts() {
    const o = {};
    App.$$('.conv-options select', body).forEach((s) => { o[s.name] = s.value; });
    return o;
  }

  function fmtSize(n) {
    if (n < 1024) return n + ' B';
    if (n < 1024 * 1024) return (n / 1024).toFixed(0) + ' KB';
    return (n / 1024 / 1024).toFixed(1) + ' MB';
  }

  async function pick() {
    const files = await App.pickFiles(ACCEPT[state.hint] || ACCEPT.all, true);
    if (!files.length) return;
    setFiles(files);
  }

  function setFiles(files) {
    state.files = files;
    state.result = null;
    const kind = App.fileKind(files[0]);
    if (state.target && (state.target === kind || (kind === 'image' && state.target === 'png'))) state.target = null;
    if (!state.target) state.target = kind === 'pdf' ? 'docx' : 'pdf';
    render();
  }

  async function convert() {
    const opts = readOpts();
    const target = state.target;
    const files = state.files;
    await App.task('Convirtiendo…', async () => {
      // Varias imágenes a PDF → un solo PDF
      if (files.length > 1 && files.every((f) => App.fileKind(f) === 'image') && target === 'pdf') {
        const imgs = [];
        for (const f of files) imgs.push(await App.normalizeImage(await App.readAsDataURL(f), 3000, /jpe?g/i.test(f.type)));
        const bytes = await Conv.imagesToPdf(imgs, { pageSize: opts.pageSize || 'a4' });
        const blob = new Blob([bytes], { type: App.MIME.pdf });
        finish([{ blob, fileName: 'imagenes.pdf', bundle: { name: 'imagenes.pdf', kind: 'pdf', pdfBytes: bytes } }]);
        return;
      }
      const results = [];
      for (let i = 0; i < files.length; i++) {
        const f = files[i];
        App.busyText(files.length > 1 ? `Archivo ${i + 1} de ${files.length}…` : 'Leyendo archivo…');
        const bundle = await Conv.importFile(f);
        const r = await Conv.exportBundle(bundle, target, Object.assign({}, opts, {
          onProgress: (n, t) => App.busyText(`${files.length > 1 ? `Archivo ${i + 1}/${files.length} · ` : ''}Página ${n} de ${t}…`)
        }));
        results.push(Object.assign(r, { bundle, target }));
      }
      finish(results);
    });
  }

  function finish(results) {
    state.result = results;
    results.forEach((r) => App.download(r.blob, r.fileName));
    render();
    App.toast(results.length > 1 ? `${results.length} archivos convertidos.` : 'Conversión lista: ' + results[0].fileName, 'success', { label: 'Apoyar', onClick: App.openDonate });
    const card = body.querySelector('.conv-result');
    if (card) card.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
  }

  function resultCard() {
    const box = App.el('section', { class: 'conv-result' });
    box.innerHTML = `<div class="conv-result-head">${App.icon('check', 22)}<strong>Conversión lista</strong></div>`;
    state.result.forEach((r) => {
      const row = App.el('div', { class: 'conv-result-row' });
      row.appendChild(App.el('span', { class: 'conv-result-name', text: `${r.fileName} · ${fmtSize(r.blob.size)}` }));
      row.appendChild(App.el('button', { type: 'button', class: 'btn btn-ghost btn-sm', html: App.icon('download', 16) + '<span>Descargar</span>', onclick: () => App.download(r.blob, r.fileName) }));
      const editor = EDITOR_FOR[r.target || (r.fileName.split('.').pop())];
      if (editor) {
        row.appendChild(App.el('button', {
          type: 'button', class: 'btn btn-primary btn-sm', html: App.icon('open', 16) + '<span>Abrir en editor</span>',
          onclick: () => openResult(r, editor)
        }));
      }
      box.appendChild(row);
    });
    return box;
  }

  async function openResult(r, editor) {
    const file = new File([r.blob], r.fileName, { type: r.blob.type });
    if (editor === 'pdf') { App.go('pdf', null, { file }); return; }
    App.go(editor, null, { file });
  }

  /* -------------------------------------------------- Unir PDF */
  function renderMerge(wrap) {
    const sec = App.el('section', { class: 'conv-step' });
    sec.innerHTML = '<h2><span class="step-n">1</span> Agrega los PDF en el orden que quieres</h2>';
    const list = App.el('div', { class: 'conv-list' });
    state.files.forEach((f, i) => {
      const row = App.el('div', { class: 'conv-list-row' });
      row.innerHTML = `<span class="conv-file-ico" style="--c:#dc2626">${App.icon('filePdf', 18)}</span><span class="conv-list-name">${App.escapeHtml(f.name)}</span>`;
      row.append(
        App.el('button', { type: 'button', class: 'tb-btn', 'aria-label': 'Subir', html: App.icon('chevLeft', 16), disabled: i === 0, style: { transform: 'rotate(90deg)' }, onclick: () => { [state.files[i - 1], state.files[i]] = [state.files[i], state.files[i - 1]]; render(); } }),
        App.el('button', { type: 'button', class: 'tb-btn', 'aria-label': 'Bajar', html: App.icon('chevRight', 16), disabled: i === state.files.length - 1, style: { transform: 'rotate(90deg)' }, onclick: () => { [state.files[i + 1], state.files[i]] = [state.files[i], state.files[i + 1]]; render(); } }),
        App.el('button', { type: 'button', class: 'tb-btn tb-danger', 'aria-label': 'Quitar', html: App.icon('close', 16), onclick: () => { state.files.splice(i, 1); render(); } })
      );
      list.appendChild(row);
    });
    sec.appendChild(list);
    sec.appendChild(App.el('button', {
      type: 'button', class: 'btn btn-ghost', html: App.icon('plus', 18) + '<span>Agregar PDF</span>',
      onclick: async () => { const f = await App.pickFiles(ACCEPT.pdf, true); state.files = state.files.concat(f.filter((x) => App.fileKind(x) === 'pdf')); render(); }
    }));
    wrap.appendChild(sec);
    const go = App.el('button', {
      type: 'button', class: 'btn btn-primary conv-go', disabled: state.files.length < 2, html: App.icon('merge', 18) + '<span>Unir PDF</span>',
      onclick: () => App.task('Uniendo…', async () => {
        const bytes = await Conv.mergePdfs(await Promise.all(state.files.map(async (f) => new Uint8Array(await f.arrayBuffer()))));
        const blob = new Blob([bytes], { type: App.MIME.pdf });
        state.result = [{ blob, fileName: 'pdf-unido.pdf', target: 'pdf' }];
        App.download(blob, 'pdf-unido.pdf');
        render();
      })
    });
    wrap.appendChild(App.el('section', { class: 'conv-step' }, [go]));
    if (state.result) wrap.appendChild(resultCard());
  }

  /* --------------------------------------------- Imágenes a PDF */
  function renderImages(wrap) {
    const sec = App.el('section', { class: 'conv-step' });
    sec.innerHTML = '<h2><span class="step-n">1</span> Agrega fotos o imágenes (una por página)</h2>';
    const grid = App.el('div', { class: 'conv-images' });
    state.files.forEach((f, i) => {
      const cell = App.el('div', { class: 'conv-img' });
      const img = App.el('img', { alt: f.name });
      img.src = URL.createObjectURL(f);
      cell.append(img, App.el('span', { class: 'conv-img-n', text: String(i + 1) }),
        App.el('button', { type: 'button', class: 'conv-img-x', 'aria-label': 'Quitar', html: App.icon('close', 14), onclick: () => { state.files.splice(i, 1); render(); } }));
      grid.appendChild(cell);
    });
    grid.appendChild(App.el('button', {
      type: 'button', class: 'conv-img-add', html: App.icon('plus', 26) + '<span>Agregar</span>',
      onclick: async () => { const f = await App.pickFiles('image/*', true); state.files = state.files.concat(f); render(); }
    }));
    sec.appendChild(grid);
    wrap.appendChild(sec);
    const opts = App.el('div', { class: 'conv-options' });
    opts.appendChild(optSelect('pageSize', 'Tamaño de página', Object.entries(Conv.PAGE_SIZES).map(([k, s]) => ({ value: k, label: s.label })).concat([{ value: 'image', label: 'Igual al tamaño de cada imagen' }]), 'a4'));
    wrap.appendChild(opts);
    const go = App.el('button', {
      type: 'button', class: 'btn btn-primary conv-go', disabled: !state.files.length, html: App.icon('filePdf', 18) + '<span>Crear PDF</span>',
      onclick: () => App.task('Creando PDF…', async () => {
        const o = readOpts();
        const imgs = [];
        for (const f of state.files) imgs.push(await App.normalizeImage(await App.readAsDataURL(f), 3000, /jpe?g/i.test(f.type)));
        const bytes = await Conv.imagesToPdf(imgs, { pageSize: o.pageSize === 'image' ? 'a4' : o.pageSize, fit: o.pageSize === 'image' ? 'image' : 'page' });
        const blob = new Blob([bytes], { type: App.MIME.pdf });
        state.result = [{ blob, fileName: 'imagenes.pdf', target: 'pdf' }];
        App.download(blob, 'imagenes.pdf');
        render();
      })
    });
    wrap.appendChild(App.el('section', { class: 'conv-step' }, [go]));
    if (state.result) wrap.appendChild(resultCard());
  }

  App.registerView('convert', {
    title: 'Convertir',
    mount,
    show(params, payload) {
      App.setDocName('Convertir archivos');
      state.result = null;
      if (params.tool === 'merge') { state.tool = 'merge'; state.files = []; }
      else if (params.from === 'image' && params.to === 'pdf' && !(payload && payload.files)) { state.tool = 'images'; state.files = []; }
      else if (params.tool === 'images') { state.tool = 'images'; state.files = []; }
      else {
        state.tool = null;
        state.hint = params.from || null;
        if (params.to) state.target = params.to;
        if (!payload) state.files = [];
      }
      if (payload && payload.files) {
        if (payload.files.every((f) => App.fileKind(f) === 'image')) { state.tool = 'images'; state.files = payload.files; }
        else setFiles(payload.files);
      }
      render();
    },
    onDrop(files) {
      if (state.tool === 'merge') state.files = state.files.concat(files.filter((f) => App.fileKind(f) === 'pdf'));
      else if (state.tool === 'images') state.files = state.files.concat(files.filter((f) => App.fileKind(f) === 'image'));
      else { setFiles(files); return true; }
      render();
      return true;
    }
  });
})();
