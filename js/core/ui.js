/* =========================================================================
   PDFCTM · Componentes de interfaz reutilizables
   Barra de herramientas declarativa: en PC se distribuye en varias filas y
   en celular queda en una sola fila desplazable con el dedo.
   ========================================================================= */
(function () {
  'use strict';
  const App = window.App;
  const UI = {};
  App.ui = UI;

  /**
   * Crea una barra de herramientas.
   * items: [
   *  {type:'button', id, icon, label, text, onClick, keepFocus}
   *  {type:'sep'}
   *  {type:'select', id, label, options:[{value,label}], onChange, width}
   *  {type:'color', id, icon, label, value, onChange}
   *  {type:'number', id, label, value, min, max, step, onChange}
   * ]
   */
  UI.toolbar = function (items, opts) {
    const bar = App.el('div', { class: 'toolbar' + (opts && opts.className ? ' ' + opts.className : '') });
    const scroller = App.el('div', { class: 'toolbar-scroll' });
    bar.appendChild(scroller);
    const refs = {};

    items.forEach((it) => {
      if (!it) return;
      if (it.type === 'sep') {
        scroller.appendChild(App.el('span', { class: 'tb-sep' }));
        return;
      }
      if (it.type === 'select') {
        const sel = App.el('select', { class: 'tb-select', id: it.id, title: it.label, 'aria-label': it.label });
        if (it.width) sel.style.width = it.width;
        it.options.forEach((o) => sel.appendChild(App.el('option', { value: o.value, text: o.label })));
        if (it.value != null) sel.value = it.value;
        sel.addEventListener('change', () => it.onChange && it.onChange(sel.value, sel));
        scroller.appendChild(sel);
        refs[it.id] = sel;
        return;
      }
      if (it.type === 'color') {
        const input = App.el('input', { type: 'color', value: it.value || '#000000', 'aria-label': it.label });
        const swatch = App.el('span', { class: 'tb-swatch' });
        swatch.style.background = it.value || '#000000';
        const lab = App.el('label', { class: 'tb-btn tb-color', title: it.label, id: it.id }, [
          App.el('span', { class: 'tb-color-ico', html: App.icon(it.icon || 'textColor', 18) }), swatch, input
        ]);
        if (it.keepFocus !== false) {
          lab.addEventListener('pointerdown', () => { if (it.onOpen) it.onOpen(); });
        }
        input.addEventListener('input', () => {
          swatch.style.background = input.value;
          if (it.onChange) it.onChange(input.value);
        });
        lab.setColor = (v) => { input.value = v; swatch.style.background = v; };
        scroller.appendChild(lab);
        refs[it.id] = lab;
        return;
      }
      if (it.type === 'number') {
        const input = App.el('input', {
          type: 'number', class: 'tb-number', min: it.min, max: it.max, step: it.step || 1,
          value: it.value, 'aria-label': it.label, title: it.label, inputmode: 'decimal'
        });
        const dec = App.el('button', { type: 'button', class: 'tb-mini', 'aria-label': 'Reducir ' + it.label, html: App.icon('minus', 14) });
        const inc = App.el('button', { type: 'button', class: 'tb-mini', 'aria-label': 'Aumentar ' + it.label, html: App.icon('plus', 14) });
        const fire = (v) => {
          const n = App.clamp(parseFloat(v) || it.value, it.min, it.max);
          input.value = n;
          if (it.onChange) it.onChange(n);
        };
        [dec, inc].forEach((b) => b.addEventListener('pointerdown', (e) => e.preventDefault()));
        dec.addEventListener('click', () => fire((parseFloat(input.value) || it.value) - (it.step || 1)));
        inc.addEventListener('click', () => fire((parseFloat(input.value) || it.value) + (it.step || 1)));
        input.addEventListener('change', () => fire(input.value));
        const grp = App.el('span', { class: 'tb-numgroup', id: it.id }, [dec, input, inc]);
        grp.setValue = (v) => { input.value = v; };
        scroller.appendChild(grp);
        refs[it.id] = grp;
        return;
      }
      // Botón por defecto
      const btn = App.el('button', {
        type: 'button', class: 'tb-btn' + (it.text ? ' tb-btn-text' : '') + (it.cls ? ' ' + it.cls : ''),
        id: it.id, title: it.label, 'aria-label': it.label
      });
      btn.innerHTML = (it.icon ? App.icon(it.icon, 18) : '') + (it.text ? `<span>${App.escapeHtml(it.text)}</span>` : '');
      if (it.keepFocus !== false) {
        // Evita que el botón le robe el foco (y la selección) al editor
        btn.addEventListener('pointerdown', (e) => e.preventDefault());
        btn.addEventListener('mousedown', (e) => e.preventDefault());
      }
      btn.addEventListener('click', (e) => it.onClick && it.onClick(e, btn));
      scroller.appendChild(btn);
      if (it.id) refs[it.id] = btn;
    });

    bar.refs = refs;
    bar.setActive = (id, on) => { if (refs[id]) refs[id].classList.toggle('active', !!on); };
    bar.setDisabled = (id, off) => { if (refs[id]) refs[id].disabled = !!off; };
    return bar;
  };

  /** Pestañas simples: [{id,label}] */
  UI.tabs = function (tabs, onChange) {
    const wrap = App.el('div', { class: 'tabs', role: 'tablist' });
    tabs.forEach((t, i) => {
      const b = App.el('button', {
        type: 'button', class: 'tab' + (i === 0 ? ' active' : ''), role: 'tab', text: t.label,
        onclick: () => {
          App.$$('.tab', wrap).forEach((x) => x.classList.remove('active'));
          b.classList.add('active');
          onChange(t.id);
        }
      });
      wrap.appendChild(b);
    });
    return wrap;
  };

  /** Arrastre genérico con puntero (mouse, dedo o lápiz). */
  UI.drag = function (e, onMove, onEnd) {
    const startX = e.clientX;
    const startY = e.clientY;
    const id = e.pointerId;
    const target = e.currentTarget || e.target;
    try { target.setPointerCapture(id); } catch (_) { /* nada */ }
    function move(ev) {
      if (ev.pointerId !== id) return;
      ev.preventDefault();
      onMove(ev.clientX - startX, ev.clientY - startY, ev);
    }
    function up(ev) {
      if (ev.pointerId !== id) return;
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', up);
      window.removeEventListener('pointercancel', up);
      try { target.releasePointerCapture(id); } catch (_) { /* nada */ }
      if (onEnd) onEnd(ev.clientX - startX, ev.clientY - startY, ev);
    }
    window.addEventListener('pointermove', move, { passive: false });
    window.addEventListener('pointerup', up);
    window.addEventListener('pointercancel', up);
  };

  /** Pantalla vacía de bienvenida para cada editor */
  UI.emptyState = function (opts) {
    const box = App.el('div', { class: 'empty-state' });
    box.innerHTML = `
      <div class="empty-icon" style="--c:${opts.color || '#2563eb'}">${App.icon(opts.icon, 34)}</div>
      <h2>${App.escapeHtml(opts.title)}</h2>
      <p>${App.escapeHtml(opts.text)}</p>`;
    const actions = App.el('div', { class: 'empty-actions' });
    (opts.actions || []).forEach((a) => {
      actions.appendChild(App.el('button', {
        type: 'button', class: 'btn ' + (a.primary ? 'btn-primary' : 'btn-ghost'),
        html: App.icon(a.icon, 18) + `<span>${App.escapeHtml(a.label)}</span>`,
        onclick: a.onClick
      }));
    });
    box.appendChild(actions);
    if (opts.recent) box.appendChild(opts.recent);
    return box;
  };

  /** Paleta rápida de colores comunes (para menús) */
  UI.PALETTE = ['#000000', '#434343', '#666666', '#999999', '#ffffff', '#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050',
    '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0', '#2563eb', '#ea580c', '#16a34a', '#dc2626', '#f1f5f9'];
})();
