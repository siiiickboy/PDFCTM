/* =========================================================================
   PDFCTM · Núcleo de la aplicación
   - Carga diferida de librerías (cada editor carga solo lo que necesita)
   - Router por hash (#/pdf, #/word, #/excel, #/ppt, #/convert)
   - Notificaciones, diálogos, hojas de acciones, indicador de carga
   - Utilidades de archivos (abrir, descargar, detectar tipo)
   ========================================================================= */
(function () {
  'use strict';

  const App = {};
  window.App = App;

  /* ----------------------------------------------------------------------
     Utilidades generales
     ---------------------------------------------------------------------- */
  App.$ = (sel, root) => (root || document).querySelector(sel);
  App.$$ = (sel, root) => Array.from((root || document).querySelectorAll(sel));
  App.icon = (name, size) => window.Icons.icon(name, size);
  App.uid = (p) => `${p || 'id'}_${Math.random().toString(36).slice(2, 10)}`;
  App.clamp = (v, a, b) => Math.min(b, Math.max(a, v));
  App.isTouch = () => window.matchMedia('(pointer: coarse)').matches;
  App.isSmall = () => window.matchMedia('(max-width: 760px)').matches;
  App.escapeHtml = (s) => String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  App.el = function (tag, attrs, children) {
    const node = document.createElement(tag);
    if (attrs) {
      for (const [k, v] of Object.entries(attrs)) {
        if (v == null || v === false) continue;
        if (k === 'class') node.className = v;
        else if (k === 'html') node.innerHTML = v;
        else if (k === 'text') node.textContent = v;
        else if (k === 'style' && typeof v === 'object') Object.assign(node.style, v);
        else if (k.startsWith('on') && typeof v === 'function') node.addEventListener(k.slice(2), v);
        else node.setAttribute(k, v === true ? '' : v);
      }
    }
    (children || []).forEach((c) => {
      if (c == null) return;
      node.appendChild(typeof c === 'string' ? document.createTextNode(c) : c);
    });
    return node;
  };

  App.storage = {
    get(key, fallback) {
      try {
        const raw = localStorage.getItem('pdfctm:' + key);
        return raw == null ? fallback : JSON.parse(raw);
      } catch (_) { return fallback; }
    },
    set(key, value) {
      try { localStorage.setItem('pdfctm:' + key, JSON.stringify(value)); return true; } catch (_) { return false; }
    },
    remove(key) { try { localStorage.removeItem('pdfctm:' + key); } catch (_) { /* nada */ } }
  };

  /* ----------------------------------------------------------------------
     Almacenamiento grande (IndexedDB) para el autoguardado de documentos
     ---------------------------------------------------------------------- */
  let dbPromise = null;
  function openDb() {
    if (!dbPromise) {
      dbPromise = new Promise((resolve, reject) => {
        if (!window.indexedDB) { reject(new Error('Sin IndexedDB')); return; }
        const req = indexedDB.open('pdfctm', 1);
        req.onupgradeneeded = () => req.result.createObjectStore('kv');
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      });
    }
    return dbPromise;
  }
  App.db = {
    async get(key) {
      try {
        const db = await openDb();
        return await new Promise((resolve) => {
          const r = db.transaction('kv').objectStore('kv').get(key);
          r.onsuccess = () => resolve(r.result);
          r.onerror = () => resolve(undefined);
        });
      } catch (_) { return undefined; }
    },
    async set(key, value) {
      try {
        const db = await openDb();
        return await new Promise((resolve) => {
          const tx = db.transaction('kv', 'readwrite');
          tx.objectStore('kv').put(value, key);
          tx.oncomplete = () => resolve(true);
          tx.onerror = () => resolve(false);
        });
      } catch (_) { return false; }
    },
    async remove(key) {
      try {
        const db = await openDb();
        const tx = db.transaction('kv', 'readwrite');
        tx.objectStore('kv').delete(key);
      } catch (_) { /* nada */ }
    }
  };

  /* ----------------------------------------------------------------------
     Carga diferida de librerías
     ---------------------------------------------------------------------- */
  const loadedScripts = {};
  App.loadScript = function (src) {
    if (!loadedScripts[src]) {
      loadedScripts[src] = new Promise((resolve, reject) => {
        const s = document.createElement('script');
        s.src = src;
        s.onload = () => resolve();
        s.onerror = () => { delete loadedScripts[src]; reject(new Error('No se pudo cargar ' + src)); };
        document.head.appendChild(s);
      });
    }
    return loadedScripts[src];
  };

  App.loadCss = function (href) {
    if (document.querySelector(`link[data-lazy="${href}"]`)) return;
    const l = document.createElement('link');
    l.rel = 'stylesheet';
    l.href = href;
    l.dataset.lazy = href;
    document.head.appendChild(l);
  };

  const LIBS = {
    pdfjs: { js: ['vendor/pdf.min.js'], after() { window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js'; } },
    pdflib: { js: ['vendor/pdf-lib.min.js'] },
    docx: { js: ['vendor/docx.iife.js', 'vendor/docx-math.iife.js', 'vendor/docx-html.iife.js'] },
    mammoth: { js: ['vendor/mammoth.browser.min.js'] },
    exceljs: { js: ['vendor/exceljs.min.js'] },
    xlsx: { js: ['vendor/xlsx.full.min.js'] },
    jszip: { js: ['vendor/jszip.min.js'] },
    pptx: { js: ['vendor/pptxgen.bundle.js'] },
    sheet: {
      css: ['vendor/jsuites.css', 'vendor/jspreadsheet.css'], js: ['vendor/jsuites.js', 'vendor/jspreadsheet.js'],
      after() {
        // HOY() y AHORA() con formato chileno (dd-mm-aaaa)
        const p = (n) => String(n).padStart(2, '0');
        window.TODAY = () => { const d = new Date(); return `${p(d.getDate())}-${p(d.getMonth() + 1)}-${d.getFullYear()}`; };
        window.NOW = () => { const d = new Date(); return `${p(d.getDate())}-${p(d.getMonth() + 1)}-${d.getFullYear()} ${p(d.getHours())}:${p(d.getMinutes())}`; };
      }
    },
    pdfmake: { js: ['vendor/pdfmake.min.js', 'vendor/vfs_fonts.js', 'vendor/html-to-pdfmake.js'] },
    jspdf: { js: ['vendor/jspdf.umd.min.js'] }
  };
  const libPromises = {};

  App.lib = function (...names) {
    return Promise.all(names.map((name) => {
      if (!libPromises[name]) {
        const def = LIBS[name];
        if (!def) return Promise.reject(new Error('Librería desconocida: ' + name));
        (def.css || []).forEach(App.loadCss);
        libPromises[name] = def.js.reduce((p, src) => p.then(() => App.loadScript(src)), Promise.resolve())
          .then(() => { if (def.after) def.after(); })
          .catch((err) => { delete libPromises[name]; throw err; });
      }
      return libPromises[name];
    }));
  };

  /* ----------------------------------------------------------------------
     Notificaciones (toasts)
     ---------------------------------------------------------------------- */
  App.toast = function (message, type, action) {
    const box = document.getElementById('toasts');
    const t = App.el('div', { class: `toast toast-${type || 'info'}` }, [App.el('span', { text: message })]);
    if (action && action.label) {
      t.appendChild(App.el('button', {
        type: 'button', class: 'toast-action', text: action.label,
        onclick: () => { action.onClick(); t.remove(); }
      }));
    }
    box.appendChild(t);
    requestAnimationFrame(() => t.classList.add('show'));
    setTimeout(() => {
      t.classList.remove('show');
      setTimeout(() => t.remove(), 250);
    }, action ? 6500 : (type === 'error' ? 5000 : 3000));
  };

  /* ----------------------------------------------------------------------
     Indicador de "procesando"
     ---------------------------------------------------------------------- */
  let busyCount = 0;
  App.busy = function (text) {
    busyCount++;
    document.getElementById('busy-text').textContent = text || 'Procesando…';
    document.getElementById('busy').hidden = false;
  };
  App.busyText = function (text) {
    document.getElementById('busy-text').textContent = text;
  };
  App.done = function () {
    busyCount = Math.max(0, busyCount - 1);
    if (busyCount === 0) document.getElementById('busy').hidden = true;
  };
  /** Ejecuta una tarea mostrando el indicador y capturando errores. */
  App.task = async function (text, fn) {
    App.busy(text);
    // Deja que el navegador pinte el indicador antes de trabajar
    await new Promise((r) => setTimeout(r, 30));
    try {
      return await fn();
    } catch (err) {
      console.error(err);
      App.toast(err && err.userMessage ? err.userMessage : 'Ocurrió un error: ' + (err && err.message ? err.message : err), 'error');
      return undefined;
    } finally {
      App.done();
    }
  };
  App.userError = function (msg) {
    const e = new Error(msg);
    e.userMessage = msg;
    return e;
  };

  /* ----------------------------------------------------------------------
     Diálogos (modal centrado en PC, hoja inferior en celular)
     ---------------------------------------------------------------------- */
  App.dialog = function (opts) {
    return new Promise((resolve) => {
      const backdrop = App.el('div', { class: 'modal-backdrop' });
      const box = App.el('div', { class: 'modal' + (opts.wide ? ' modal-wide' : ''), role: 'dialog', 'aria-modal': 'true' });
      const head = App.el('div', { class: 'modal-head' }, [
        App.el('h2', { text: opts.title || '' }),
        App.el('button', { type: 'button', class: 'icon-btn', 'aria-label': 'Cerrar', html: App.icon('close'), onclick: () => close(null) })
      ]);
      const body = App.el('div', { class: 'modal-body' });
      if (typeof opts.body === 'string') body.innerHTML = opts.body;
      else if (opts.body) body.appendChild(opts.body);
      box.appendChild(head);
      box.appendChild(body);

      if (opts.buttons && opts.buttons.length) {
        const foot = App.el('div', { class: 'modal-foot' });
        opts.buttons.forEach((b) => {
          foot.appendChild(App.el('button', {
            type: 'button',
            class: 'btn ' + (b.primary ? 'btn-primary' : b.danger ? 'btn-danger' : 'btn-ghost'),
            text: b.label,
            onclick: () => {
              const val = typeof b.value === 'function' ? b.value(body) : b.value;
              if (val === false) return; // validación fallida: no cerrar
              close(val);
            }
          }));
        });
        box.appendChild(foot);
      }

      backdrop.appendChild(box);
      document.body.appendChild(backdrop);
      requestAnimationFrame(() => backdrop.classList.add('show'));
      backdrop.addEventListener('pointerdown', (e) => { if (e.target === backdrop) close(null); });
      const onKey = (e) => {
        if (e.key === 'Escape') close(null);
        if (e.key === 'Enter' && opts.enterValue && e.target.tagName !== 'TEXTAREA') {
          e.preventDefault();
          const v = opts.enterValue(body);
          if (v !== false) close(v);
        }
      };
      document.addEventListener('keydown', onKey);
      if (opts.onOpen) opts.onOpen(body, close);
      const first = body.querySelector('input, select, textarea');
      if (first && !App.isTouch()) setTimeout(() => first.focus(), 60);

      function close(val) {
        document.removeEventListener('keydown', onKey);
        backdrop.classList.remove('show');
        setTimeout(() => backdrop.remove(), 200);
        resolve(val);
      }
    });
  };

  App.confirm = function (message, okLabel, danger) {
    return App.dialog({
      title: 'Confirmar',
      body: `<p class="dialog-text">${App.escapeHtml(message)}</p>`,
      buttons: [
        { label: 'Cancelar', value: false },
        { label: okLabel || 'Aceptar', value: true, primary: !danger, danger: !!danger }
      ]
    }).then((v) => v === true);
  };

  /** Formulario simple. fields: [{name,label,type,value,options,min,max,step}] */
  App.form = function (title, fields, okLabel) {
    const wrap = App.el('div', { class: 'form-grid' });
    fields.forEach((f) => {
      const id = App.uid('f');
      let input;
      if (f.type === 'select') {
        input = App.el('select', { id, name: f.name });
        f.options.forEach((o) => {
          const opt = App.el('option', { value: o.value, text: o.label });
          if (String(o.value) === String(f.value)) opt.selected = true;
          input.appendChild(opt);
        });
      } else if (f.type === 'textarea') {
        input = App.el('textarea', { id, name: f.name, rows: f.rows || 4 });
        input.value = f.value || '';
      } else if (f.type === 'checkbox') {
        input = App.el('input', { id, name: f.name, type: 'checkbox' });
        input.checked = !!f.value;
      } else {
        input = App.el('input', {
          id, name: f.name, type: f.type || 'text', min: f.min, max: f.max, step: f.step,
          placeholder: f.placeholder || ''
        });
        input.value = f.value == null ? '' : f.value;
      }
      const row = App.el('label', { class: 'form-row' + (f.type === 'checkbox' ? ' form-row-check' : ''), for: id }, [
        App.el('span', { text: f.label }), input
      ]);
      wrap.appendChild(row);
    });
    const collect = (body) => {
      const out = {};
      fields.forEach((f) => {
        const inp = body.querySelector(`[name="${f.name}"]`);
        if (f.type === 'checkbox') out[f.name] = inp.checked;
        else if (f.type === 'number') out[f.name] = parseFloat(inp.value);
        else out[f.name] = inp.value;
      });
      return out;
    };
    return App.dialog({
      title, body: wrap, enterValue: collect,
      buttons: [{ label: 'Cancelar', value: null }, { label: okLabel || 'Aceptar', primary: true, value: collect }]
    });
  };

  /** Hoja de acciones (menú). items: [{label, icon, sub, onClick, danger}] o 'sep' o {header} */
  App.actionSheet = function (title, items) {
    return new Promise((resolve) => {
      const list = App.el('div', { class: 'action-list' });
      let closeFn;
      items.forEach((it) => {
        if (!it) return;
        if (it === 'sep') { list.appendChild(App.el('div', { class: 'action-sep' })); return; }
        if (it.header) { list.appendChild(App.el('div', { class: 'action-header', text: it.header })); return; }
        const btn = App.el('button', {
          type: 'button', class: 'action-item' + (it.danger ? ' danger' : ''), disabled: it.disabled,
          onclick: () => { closeFn(null); setTimeout(() => it.onClick && it.onClick(), 10); }
        }, [
          App.el('span', { class: 'action-ico', html: App.icon(it.icon || 'file') }),
          App.el('span', { class: 'action-text' }, [
            App.el('span', { class: 'action-label', text: it.label }),
            it.sub ? App.el('span', { class: 'action-sub', text: it.sub }) : null
          ])
        ]);
        list.appendChild(btn);
      });
      App.dialog({ title, body: list, onOpen: (_b, close) => { closeFn = close; } }).then(resolve);
    });
  };

  /* ----------------------------------------------------------------------
     Archivos
     ---------------------------------------------------------------------- */
  App.pickFiles = function (accept, multiple) {
    return new Promise((resolve) => {
      const input = App.el('input', { type: 'file', accept: accept || '', style: { display: 'none' } });
      if (multiple) input.multiple = true;
      document.body.appendChild(input);
      let settled = false;
      input.addEventListener('change', () => {
        settled = true;
        const files = Array.from(input.files || []);
        input.remove();
        resolve(files);
      });
      // Si el usuario cancela, algunos navegadores no avisan: limpieza al volver el foco
      window.addEventListener('focus', () => setTimeout(() => {
        if (!settled) { input.remove(); resolve([]); }
      }, 1200), { once: true });
      input.click();
    });
  };

  App.download = function (blobOrBytes, fileName, mime) {
    const blob = blobOrBytes instanceof Blob ? blobOrBytes : new Blob([blobOrBytes], { type: mime || 'application/octet-stream' });
    const url = URL.createObjectURL(blob);
    const a = App.el('a', { href: url, download: fileName, style: { display: 'none' } });
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 15000);
  };

  App.baseName = function (name) {
    return String(name || 'documento').replace(/\.[^.\/\\]+$/, '') || 'documento';
  };

  App.safeFileName = function (name) {
    return String(name || 'documento').replace(/[\\/:*?"<>|#&']+/g, '').replace(/\s+/g, ' ').trim() || 'documento';
  };

  App.MIME = {
    pdf: 'application/pdf',
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    html: 'text/html',
    txt: 'text/plain',
    csv: 'text/csv',
    png: 'image/png',
    jpg: 'image/jpeg',
    zip: 'application/zip'
  };

  /** Detecta la familia de un archivo. */
  App.fileKind = function (file) {
    const name = (file.name || '').toLowerCase();
    const ext = name.split('.').pop();
    const type = file.type || '';
    if (ext === 'pdf' || type === 'application/pdf') return 'pdf';
    if (ext === 'docx' || ext === 'dotx') return 'docx';
    if (ext === 'doc') return 'doc';
    if (['xlsx', 'xlsm', 'xls', 'ods', 'csv', 'tsv'].includes(ext)) return 'xlsx';
    if (ext === 'pptx' || ext === 'potx') return 'pptx';
    if (ext === 'ppt') return 'ppt';
    if (['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp'].includes(ext) || type.startsWith('image/')) return 'image';
    if (['html', 'htm'].includes(ext)) return 'html';
    if (['txt', 'md', 'markdown', 'rtf', 'json', 'xml', 'log'].includes(ext) || type.startsWith('text/')) return 'txt';
    if (ext === 'pdfctm') return 'project';
    return 'unknown';
  };

  App.readAsDataURL = function (file) {
    return new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onload = () => resolve(r.result);
      r.onerror = () => reject(r.error);
      r.readAsDataURL(file);
    });
  };

  App.loadImage = function (src) {
    return new Promise((resolve, reject) => {
      const img = new Image();
      img.onload = () => resolve(img);
      img.onerror = () => reject(new Error('Imagen no válida'));
      img.src = src;
    });
  };

  /** Convierte cualquier imagen (webp, gif, bmp…) a PNG o JPEG en dataURL. */
  App.normalizeImage = async function (dataUrl, maxDim, preferJpeg) {
    const img = await App.loadImage(dataUrl);
    let w = img.naturalWidth, h = img.naturalHeight;
    const m = maxDim || 2400;
    if (w > m || h > m) {
      const r = Math.min(m / w, m / h);
      w = Math.round(w * r); h = Math.round(h * r);
    }
    const c = document.createElement('canvas');
    c.width = w; c.height = h;
    const ctx = c.getContext('2d');
    if (preferJpeg) { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, w, h); }
    ctx.drawImage(img, 0, 0, w, h);
    return { dataUrl: c.toDataURL(preferJpeg ? 'image/jpeg' : 'image/png', 0.9), width: w, height: h };
  };

  App.dataUrlToBytes = function (dataUrl) {
    const b64 = dataUrl.split(',')[1] || '';
    const bin = atob(b64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  };

  App.bytesToDataUrl = function (bytes, mime) {
    let bin = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return `data:${mime};base64,${btoa(bin)}`;
  };

  App.copyText = async function (text) {
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch (_) {
      const ta = App.el('textarea', { style: { position: 'fixed', opacity: '0' } });
      ta.value = text;
      document.body.appendChild(ta);
      ta.select();
      try { document.execCommand('copy'); } catch (__) { /* nada */ }
      ta.remove();
      return true;
    }
  };

  /* ----------------------------------------------------------------------
     Barra superior: nombre del documento, estado y acciones
     ---------------------------------------------------------------------- */
  App.setDocName = function (name) {
    document.getElementById('doc-name').textContent = name || '';
  };
  App.setDirtyBadge = function (dirty) {
    document.getElementById('doc-dirty').hidden = !dirty;
  };
  /** actions: [{icon, label, onClick, primary, id}] */
  App.setActions = function (actions) {
    const box = document.getElementById('appbar-actions');
    box.innerHTML = '';
    (actions || []).forEach((a) => {
      const b = App.el('button', {
        type: 'button', id: a.id,
        class: 'appbar-btn' + (a.primary ? ' primary' : ''),
        title: a.label, 'aria-label': a.label,
        onclick: a.onClick
      });
      b.innerHTML = App.icon(a.icon) + `<span class="appbar-btn-label">${App.escapeHtml(a.short || a.label)}</span>`;
      box.appendChild(b);
    });
  };

  /* ----------------------------------------------------------------------
     Router de vistas
     ---------------------------------------------------------------------- */
  const views = {};
  let current = null;
  let ignoreNextHash = false;
  const pendingPayload = {};

  /**
   * def: { title, mount(el), show(params, payload), hide(), isDirty(), acceptsFile(file) , openFile(file) }
   */
  App.registerView = function (id, def) {
    views[id] = Object.assign({ mounted: false }, def);
  };

  App.parseHash = function () {
    const h = location.hash.replace(/^#\/?/, '');
    const [path, query] = h.split('?');
    const params = {};
    if (query) new URLSearchParams(query).forEach((v, k) => { params[k] = v; });
    return { view: path || 'home', params };
  };

  App.go = function (viewId, params, payload) {
    if (payload) pendingPayload[viewId] = payload;
    const q = params ? '?' + new URLSearchParams(params).toString() : '';
    const target = '#/' + (viewId === 'home' ? '' : viewId) + q;
    if (location.hash === target || (target === '#/' && (location.hash === '' || location.hash === '#/'))) {
      route();
    } else {
      location.hash = target;
    }
  };

  /** Abre un archivo en el editor adecuado. */
  App.openFileInEditor = function (file) {
    const kind = App.fileKind(file);
    const map = { pdf: 'pdf', docx: 'word', txt: 'word', html: 'word', xlsx: 'excel', pptx: 'ppt' };
    if (kind === 'doc' || kind === 'ppt') {
      App.toast('Los formatos antiguos .doc y .ppt no se pueden leer en el navegador. Guárdalo como .docx o .pptx.', 'warning');
      return;
    }
    if (kind === 'image') {
      App.go('convert', { from: 'image', to: 'pdf' }, { files: [file] });
      return;
    }
    const target = map[kind];
    if (!target) {
      App.toast('Formato no reconocido: ' + file.name, 'warning');
      return;
    }
    App.go(target, null, { file });
  };

  async function route() {
    const { view, params } = App.parseHash();
    const id = views[view] ? view : 'home';

    if (current && current !== id && views[current] && views[current].isDirty && views[current].isDirty() && !views[current].unsafeToLeave()) {
      // Se conserva el trabajo: los editores guardan automáticamente en este equipo.
      // Solo avisamos para que el usuario sepa que puede volver.
      App.toast('Tu trabajo quedó guardado en este equipo. Puedes volver cuando quieras.', 'info');
    }

    if (current && views[current] && current !== id && views[current].hide) views[current].hide();

    App.$$('.view').forEach((v) => v.classList.toggle('active', v.dataset.view === id));
    document.body.dataset.view = id;
    document.getElementById('btn-back').hidden = id === 'home';
    App.setActions([]);
    App.setDocName('');
    App.setDirtyBadge(false);

    const def = views[id];
    const el = App.$(`.view[data-view="${id}"]`);
    if (def) {
      if (!def.mounted) {
        def.mounted = true;
        if (def.mount) await def.mount(el);
      }
      const payload = pendingPayload[id];
      delete pendingPayload[id];
      current = id;
      if (def.show) await def.show(params, payload);
    }
    current = id;
    document.title = (def && def.title ? def.title + ' · ' : '') + 'PDFCTM';
  }

  App.currentView = () => current;
  App.views = views;

  window.addEventListener('hashchange', () => {
    if (ignoreNextHash) { ignoreNextHash = false; return; }
    route();
  });

  App.startRouter = route;

  window.addEventListener('beforeunload', (e) => {
    const v = current && views[current];
    if (v && v.isDirty && v.isDirty() && v.unsafeToLeave && v.unsafeToLeave()) {
      e.preventDefault();
      e.returnValue = '';
    }
  });
})();
