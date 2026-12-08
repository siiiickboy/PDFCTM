/* =========================================================================
   PDFCTM · Escritores de formatos (exportadores) y traductores entre modelos
   html ⇄ sheets ⇄ deck, y salida a .docx, .pdf, .xlsx, .pptx, .csv, .txt,
   .html y .png
   ========================================================================= */
(function () {
  'use strict';
  const App = window.App;
  const Conv = window.Conv || (window.Conv = {});

  /* Tamaños de página en puntos (1 pt = 1/72 pulgada) */
  Conv.PAGE_SIZES = {
    letter: { label: 'Carta', w: 612, h: 792 },
    a4: { label: 'A4', w: 595.28, h: 841.89 },
    oficio: { label: 'Oficio (Chile)', w: 612, h: 936 },
    legal: { label: 'Legal / Oficio EE.UU.', w: 612, h: 1008 }
  };

  /* ======================================================================
     Utilidades
     ====================================================================== */
  Conv.cssColorToHex = function (c) {
    if (!c) return null;
    c = String(c).trim();
    if (/^#[0-9a-f]{6}$/i.test(c)) return c.toLowerCase();
    if (/^#[0-9a-f]{3}$/i.test(c)) return '#' + c.slice(1).split('').map((x) => x + x).join('').toLowerCase();
    const m = c.match(/rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,\s/]+([\d.]+))?/i);
    if (m) {
      if (m[4] !== undefined && parseFloat(m[4]) === 0) return null;
      return '#' + [m[1], m[2], m[3]].map((v) => (+v).toString(16).padStart(2, '0')).join('');
    }
    const named = { black: '#000000', white: '#ffffff', red: '#ff0000', blue: '#0000ff', green: '#008000', yellow: '#ffff00', gray: '#808080', grey: '#808080' };
    return named[c.toLowerCase()] || null;
  };

  /** Texto apto para fuentes estándar PDF (WinAnsi): reemplaza símbolos no soportados. */
  Conv.winAnsi = function (s) {
    return String(s == null ? '' : s)
      .replace(/[‘’‚]/g, "'").replace(/[“”„]/g, '"')
      .replace(/[–—]/g, '-').replace(/…/g, '...').replace(/[•●▪■◦‣]/g, '•')
      .replace(/ /g, ' ').replace(/\t/g, '    ')
      .replace(/[^\x09\x0A\x0D\x20-\x7E -ÿ€•]/g, '?');
  };

  /** Prepara las imágenes de un HTML: las pasa a PNG/JPEG y fija su tamaño. */
  Conv.prepareHtmlImages = async function (root, maxWidthPx) {
    const imgs = Array.from(root.querySelectorAll('img'));
    for (const img of imgs) {
      const src = img.getAttribute('src') || '';
      if (!src.startsWith('data:')) { img.remove(); continue; }
      try {
        const isPhoto = /^data:image\/jpe?g/i.test(src);
        const needs = !/^data:image\/(png|jpe?g|gif)/i.test(src);
        const loaded = await App.loadImage(src);
        let w = parseFloat(img.getAttribute('width')) || parseFloat(img.style.width) || loaded.naturalWidth;
        let h = parseFloat(img.getAttribute('height')) || parseFloat(img.style.height) || (w * loaded.naturalHeight / Math.max(1, loaded.naturalWidth));
        if (maxWidthPx && w > maxWidthPx) { h = h * maxWidthPx / w; w = maxWidthPx; }
        if (needs) {
          const norm = await App.normalizeImage(src, 2000, false);
          img.setAttribute('src', norm.dataUrl);
        }
        img.setAttribute('width', Math.round(w));
        img.setAttribute('height', Math.round(h));
        img.style.width = Math.round(w) + 'px';
        img.style.height = Math.round(h) + 'px';
        void isPhoto;
      } catch (_) {
        img.remove();
      }
    }
  };

  function parseHtml(html) {
    return new DOMParser().parseFromString(`<!DOCTYPE html><html><body>${html}</body></html>`, 'text/html');
  }

  /* ======================================================================
     HTML → DOCX (Word)
     ====================================================================== */
  Conv.htmlToDocx = async function (html, opts) {
    opts = opts || {};
    await App.lib('docx');
    const D = window.docx;
    const size = Conv.PAGE_SIZES[opts.pageSize || 'letter'] || Conv.PAGE_SIZES.letter;
    const marginTw = 1134; // 2 cm
    const contentWidthPx = Math.round((size.w * 20 - marginTw * 2) / 15);
    const doc = parseHtml(html);
    await Conv.prepareHtmlImages(doc.body, contentWidthPx);
    // Marcadores propios → saltos de página que entiende el conversor
    doc.body.querySelectorAll('.page-break').forEach((d) => { d.setAttribute('style', 'break-before:page'); d.innerHTML = ''; });
    const content = window.docxHtml.htmlToContent(doc.body.innerHTML, {
      stylesheet: '.page-break{break-before:page} table{border-collapse:collapse} td,th{border:1px solid #999;padding:4px}',
      maxImageWidth: contentWidthPx,
      onWarning: (w) => console.info('[docx]', w.message)
    });
    const document = new D.Document({
      creator: 'PDFCTM',
      title: opts.title || 'Documento',
      styles: {
        default: { document: { run: { font: 'Calibri', size: 22 }, paragraph: { spacing: { after: 120, line: 276 } } } },
        paragraphStyles: [
          { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 40, bold: true, color: '1F2937' }, paragraph: { spacing: { before: 240, after: 120 }, keepNext: true } },
          { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 32, bold: true, color: '1F2937' }, paragraph: { spacing: { before: 200, after: 100 }, keepNext: true } },
          { id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 28, bold: true, color: '374151' }, paragraph: { spacing: { before: 160, after: 80 }, keepNext: true } },
          { id: 'Heading4', name: 'Heading 4', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 24, bold: true, color: '374151' }, paragraph: { spacing: { before: 120, after: 60 }, keepNext: true } }
        ]
      },
      sections: [{
        properties: {
          page: {
            size: { width: Math.round(size.w * 20), height: Math.round(size.h * 20) },
            margin: { top: marginTw, right: marginTw, bottom: marginTw, left: marginTw }
          }
        },
        children: content.length ? content : [new D.Paragraph('')]
      }]
    });
    return D.Packer.toBlob(document);
  };

  /* ======================================================================
     HTML → PDF (pdfmake: texto real, seleccionable)
     ====================================================================== */
  Conv.htmlToPdf = async function (html, opts) {
    opts = opts || {};
    await App.lib('pdfmake');
    const size = Conv.PAGE_SIZES[opts.pageSize || 'letter'] || Conv.PAGE_SIZES.letter;
    const landscape = opts.orientation === 'landscape';
    const pageW = landscape ? size.h : size.w;
    const margin = 56;
    const contentPx = Math.floor((pageW - margin * 2) / 0.75);
    const doc = parseHtml(html);
    await Conv.prepareHtmlImages(doc.body, contentPx);
    // Tamaños de letra en pt para html-to-pdfmake
    doc.body.querySelectorAll('[style*="font-size"]').forEach((el) => {
      const fs = el.style.fontSize;
      const m = fs.match(/([\d.]+)pt/);
      if (m) el.style.fontSize = Math.round(parseFloat(m[1]) / 0.75) + 'px';
    });
    doc.body.querySelectorAll('font[size]').forEach((f) => {
      const map = { 1: 10, 2: 13, 3: 16, 4: 18, 5: 24, 6: 32, 7: 48 };
      f.style.fontSize = (map[f.getAttribute('size')] || 16) + 'px';
      f.removeAttribute('size');
    });
    // Divide por saltos de página
    const chunks = [[]];
    Array.from(doc.body.childNodes).forEach((n) => {
      if (n.nodeType === 1 && n.classList.contains('page-break')) chunks.push([]);
      else chunks[chunks.length - 1].push(n);
    });
    const content = [];
    chunks.forEach((nodes, i) => {
      const wrap = doc.createElement('div');
      nodes.forEach((n) => wrap.appendChild(n));
      const part = window.htmlToPdfmake(wrap.innerHTML || '<p></p>', {
        window,
        tableAutoSize: true,
        defaultStyles: {
          h1: { fontSize: 22, bold: true, marginBottom: 8, marginTop: 6 },
          h2: { fontSize: 17, bold: true, marginBottom: 6, marginTop: 6 },
          h3: { fontSize: 14, bold: true, marginBottom: 5, marginTop: 4 },
          h4: { fontSize: 12, bold: true, marginBottom: 4 },
          p: { margin: [0, 0, 0, 7] },
          td: { margin: [3, 2, 3, 2] },
          th: { bold: true, fillColor: '#eeeeee', margin: [3, 2, 3, 2] },
          a: { color: '#1d4ed8', decoration: 'underline' },
          blockquote: { margin: [18, 4, 0, 8], italics: true, color: '#374151' }
        }
      });
      if (i > 0) content.push({ text: '', pageBreak: 'before' });
      content.push(part);
    });
    const dd = {
      pageSize: { width: size.w, height: size.h },
      pageOrientation: landscape ? 'landscape' : 'portrait',
      pageMargins: [margin, margin, margin, margin],
      info: { title: opts.title || 'Documento', creator: 'PDFCTM' },
      content,
      defaultStyle: { fontSize: opts.fontSize || 11, lineHeight: 1.2 }
    };
    return new Promise((resolve, reject) => {
      try {
        window.pdfMake.createPdf(dd).getBlob((blob) => resolve(blob));
      } catch (err) { reject(err); }
    });
  };

  /** Texto plano a partir de HTML */
  Conv.htmlToText = function (html) {
    const doc = parseHtml(html);
    doc.querySelectorAll('br').forEach((b) => b.replaceWith('\n'));
    doc.querySelectorAll('p, h1, h2, h3, h4, h5, h6, li, tr, div, blockquote').forEach((el) => el.append('\n'));
    doc.querySelectorAll('td, th').forEach((el) => el.append('\t'));
    doc.querySelectorAll('li').forEach((el) => el.prepend('• '));
    return doc.body.textContent.replace(/\n{3,}/g, '\n\n').trim() + '\n';
  };

  Conv.htmlToStandalone = function (html, title) {
    return `<!DOCTYPE html>
<html lang="es"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>${App.escapeHtml(title || 'Documento')}</title>
<style>body{font-family:Calibri,Arial,sans-serif;max-width:800px;margin:40px auto;padding:0 20px;line-height:1.5;color:#111}
table{border-collapse:collapse;width:100%}td,th{border:1px solid #999;padding:4px 6px}img{max-width:100%;height:auto}
.page-break{page-break-before:always;break-before:page}</style></head><body>
${html}
</body></html>`;
  };

  /* ======================================================================
     Hojas ⇄ HTML
     ====================================================================== */
  function cellDisplay(c) {
    if (!c) return '';
    const v = c.v == null ? '' : c.v;
    if (typeof v === 'number') {
      if (c.s && c.s.fmt === 'percent') return (v * 100).toLocaleString('es-CL', { maximumFractionDigits: 2 }) + '%';
      if (c.s && c.s.fmt === 'money') return '$' + v.toLocaleString('es-CL', { maximumFractionDigits: 2 });
      return v.toLocaleString('es-CL', { maximumFractionDigits: 10, useGrouping: false });
    }
    return String(v);
  }
  Conv.cellDisplay = cellDisplay;

  Conv.sheetToHtmlTable = function (sheet) {
    const rows = trimSheet(sheet.rows);
    if (!rows.length) return '<p><em>(hoja vacía)</em></p>';
    const skip = {};
    (sheet.merges || []).forEach((m) => {
      for (let r = m.r; r < m.r + m.rs; r++) for (let c = m.c; c < m.c + m.cs; c++) if (r !== m.r || c !== m.c) skip[r + ':' + c] = true;
    });
    const mergeAt = {};
    (sheet.merges || []).forEach((m) => { mergeAt[m.r + ':' + m.c] = m; });
    const ncol = Math.max(...rows.map((r) => r.length));
    let html = '<table><tbody>';
    rows.forEach((row, r) => {
      html += '<tr>';
      for (let c = 0; c < ncol; c++) {
        if (skip[r + ':' + c]) continue;
        const cell = row[c];
        const st = [];
        const s = cell && cell.s;
        if (s) {
          if (s.bg) st.push('background-color:' + s.bg);
          if (s.color) st.push('color:' + s.color);
          if (s.align) st.push('text-align:' + s.align);
        }
        if (!s || !s.align) if (cell && typeof cell.v === 'number') st.push('text-align:right');
        let txt = App.escapeHtml(cellDisplay(cell));
        if (s && s.b) txt = `<strong>${txt}</strong>`;
        if (s && s.i) txt = `<em>${txt}</em>`;
        if (s && s.u) txt = `<u>${txt}</u>`;
        const m = mergeAt[r + ':' + c];
        html += `<td${m && m.cs > 1 ? ` colspan="${m.cs}"` : ''}${m && m.rs > 1 ? ` rowspan="${m.rs}"` : ''}${st.length ? ` style="${st.join(';')}"` : ''}>${txt}</td>`;
      }
      html += '</tr>';
    });
    return html + '</tbody></table>';
  };

  function trimSheet(rows) {
    const out = (rows || []).map((r) => {
      const copy = (r || []).slice();
      while (copy.length && (!copy[copy.length - 1] || copy[copy.length - 1].v === '' || copy[copy.length - 1].v == null)) copy.pop();
      return copy;
    });
    while (out.length && !out[out.length - 1].length) out.pop();
    return out;
  }
  Conv.trimSheet = trimSheet;

  /** Calcula fórmulas sin valor guardado (archivos creados por otros programas) */
  Conv.evaluateSheets = async function (sheets) {
    const pending = (s) => (s.rows || []).some((r) => (r || []).some((c) => c && c.f && (c.v === '' || c.v == null)));
    if (!sheets.some(pending)) return sheets;
    await App.lib('sheet');
    const host = document.createElement('div');
    host.style.cssText = 'position:fixed;left:-99999px;top:0;width:800px;height:400px;visibility:hidden';
    document.body.appendChild(host);
    try {
      for (const s of sheets) {
        if (!pending(s)) continue;
        const rows = s.rows;
        const ncol = Math.max(1, ...rows.map((r) => (r || []).length));
        const data = rows.map((r) => {
          const a = [];
          for (let x = 0; x < ncol; x++) {
            const c = r && r[x];
            a.push(!c ? '' : (c.f ? '=' + String(c.f).replace(/^=/, '') : (c.v == null ? '' : c.v)));
          }
          return a;
        });
        const el = document.createElement('div');
        host.appendChild(el);
        const inst = window.jspreadsheet(el, { data, minDimensions: [ncol, rows.length], parseFormulas: true });
        rows.forEach((r, y) => (r || []).forEach((c, x) => {
          if (c && c.f && (c.v === '' || c.v == null)) {
            const v = inst.getValueFromCoords(x, y, true);
            const n = Number(v);
            c.v = v !== '' && v != null && !isNaN(n) ? n : v;
          }
        }));
        try { window.jspreadsheet.destroy(el); } catch (_) { /* nada */ }
      }
    } finally {
      host.remove();
    }
    return sheets;
  };

  Conv.sheetsToHtml = function (sheets) {
    return sheets.map((s) => (sheets.length > 1 ? `<h2>${App.escapeHtml(s.name)}</h2>` : '') + Conv.sheetToHtmlTable(s)).join('<p></p>');
  };

  /** Texto de un elemento separando bloques con espacios (sin depender del diseño) */
  function textOf(el) {
    const c = el.cloneNode(true);
    c.querySelectorAll('br').forEach((b) => b.replaceWith(' '));
    c.querySelectorAll('p, div, li, h1, h2, h3, h4, h5, h6, tr').forEach((b) => b.append(' '));
    return c.textContent.replace(/\s+/g, ' ').trim();
  }
  Conv.textOf = textOf;

  Conv.htmlToSheets = function (html) {
    const doc = parseHtml(html);
    const tables = Array.from(doc.querySelectorAll('table'));
    const toCell = (txt, el) => {
      const t = (txt || '').replace(/\s+/g, ' ').trim();
      if (!t) return null;
      const n = Conv.parseNumber(t);
      const s = {};
      if (el && (el.querySelector('b, strong') || el.tagName === 'TH' || /^h\d$/i.test(el.tagName))) s.b = true;
      const bg = el && Conv.cssColorToHex(el.style && el.style.backgroundColor);
      if (bg) s.bg = bg;
      return { v: n != null ? n : t, s: Object.keys(s).length ? s : null };
    };
    if (tables.length) {
      return tables.map((tb, i) => {
        const rows = [];
        const merges = [];
        const occupied = {};
        Array.from(tb.rows).forEach((tr, r) => {
          rows[r] = rows[r] || [];
          let c = 0;
          Array.from(tr.cells).forEach((td) => {
            while (occupied[r + ':' + c]) c++;
            const cs = td.colSpan || 1, rs = td.rowSpan || 1;
            rows[r][c] = toCell(textOf(td), td);
            if (cs > 1 || rs > 1) {
              merges.push({ r, c, rs, cs });
              for (let a = r; a < r + rs; a++) for (let b = c; b < c + cs; b++) occupied[a + ':' + b] = true;
            }
            c += cs;
          });
        });
        for (let r = 0; r < rows.length; r++) rows[r] = Array.from(rows[r] || [], (x) => x || null);
        const ncol = Math.max(1, ...rows.map((r) => r.length));
        return { name: 'Tabla ' + (i + 1), rows, colWidths: new Array(ncol).fill(140), merges };
      });
    }
    // Sin tablas: un párrafo por fila
    const rows = [];
    doc.body.querySelectorAll('h1, h2, h3, h4, h5, h6, p, li, blockquote, pre').forEach((el) => {
      if (el.querySelector('p, li, h1, h2, h3, h4')) return;
      const t = textOf(el);
      if (t) rows.push([toCell(t, el)]);
    });
    return [{ name: 'Contenido', rows, colWidths: [600], merges: [] }];
  };

  /* ======================================================================
     Hojas → XLSX (ExcelJS: conserva estilos, fórmulas, anchos y combinaciones)
     ====================================================================== */
  Conv.sheetsToXlsx = async function (sheets) {
    await App.lib('exceljs');
    const wb = new window.ExcelJS.Workbook();
    wb.creator = 'PDFCTM';
    const used = new Set();
    sheets.forEach((sh, si) => {
      let name = String(sh.name || 'Hoja' + (si + 1)).replace(/[\\/?*[\]:]/g, ' ').slice(0, 31).trim() || 'Hoja' + (si + 1);
      while (used.has(name.toLowerCase())) name = name.slice(0, 28) + ' ' + (si + 1);
      used.add(name.toLowerCase());
      const ws = wb.addWorksheet(name);
      (sh.colWidths || []).forEach((px, c) => { ws.getColumn(c + 1).width = Math.max(4, Math.round((px - 8) / 7.2)); });
      (sh.rows || []).forEach((row, r) => {
        (row || []).forEach((cell, c) => {
          if (!cell) return;
          const xc = ws.getCell(r + 1, c + 1);
          if (cell.f) {
            xc.value = { formula: String(cell.f).replace(/^=/, ''), result: typeof cell.v === 'number' || typeof cell.v === 'string' ? cell.v : undefined };
          } else if (cell.v !== '' && cell.v != null) {
            xc.value = cell.v;
          }
          const s = cell.s;
          if (s) {
            const font = {};
            if (s.b) font.bold = true;
            if (s.i) font.italic = true;
            if (s.u) font.underline = true;
            if (s.size) font.size = s.size;
            if (s.color) font.color = { argb: 'FF' + s.color.replace('#', '').toUpperCase() };
            if (Object.keys(font).length) xc.font = font;
            if (s.bg) xc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + s.bg.replace('#', '').toUpperCase() } };
            if (s.align) xc.alignment = { horizontal: s.align, vertical: 'middle' };
            if (s.fmt === 'percent') xc.numFmt = '0.00%';
            else if (s.fmt === 'money') xc.numFmt = '"$"#,##0';
          }
        });
      });
      (sh.merges || []).forEach((m) => {
        try { ws.mergeCells(m.r + 1, m.c + 1, m.r + m.rs, m.c + m.cs); } catch (_) { /* combinación inválida */ }
      });
    });
    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], { type: App.MIME.xlsx });
  };

  Conv.sheetToCsv = function (sheet, sep) {
    const s = sep || ';';
    const rows = trimSheet(sheet.rows);
    const ncol = Math.max(0, ...rows.map((r) => r.length));
    const lines = rows.map((r) => {
      const arr = [];
      for (let c = 0; c < ncol; c++) {
        const cell = r[c];
        let v = cell ? (cell.v == null ? '' : cell.v) : '';
        if (typeof v === 'number') v = String(v).replace('.', s === ';' ? ',' : '.');
        v = String(v);
        if (v.includes(s) || v.includes('"') || v.includes('\n')) v = '"' + v.replace(/"/g, '""') + '"';
        arr.push(v);
      }
      return arr.join(s);
    });
    return new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
  };

  /* ======================================================================
     Presentación ⇄ HTML / hojas
     ====================================================================== */
  Conv.deckToHtml = function (deck) {
    const parts = [];
    deck.slides.forEach((s, i) => {
      const els = s.elements.slice().sort((a, b) => (a.y - b.y) || (a.x - b.x));
      const texts = els.filter((e) => e.type === 'text' && e.text && e.text.trim());
      const titleEl = texts.slice().sort((a, b) => ((b.style && b.style.size) || 0) - ((a.style && a.style.size) || 0))[0];
      parts.push(`<h2>${App.escapeHtml(titleEl ? titleEl.text.split('\n')[0] : 'Diapositiva ' + (i + 1))}</h2>`);
      els.forEach((e) => {
        if (e === titleEl) {
          const rest = e.text.split('\n').slice(1).join('\n').trim();
          if (rest) parts.push(`<p>${App.escapeHtml(rest).replace(/\n/g, '<br>')}</p>`);
          return;
        }
        if (e.type === 'text' && e.text && e.text.trim()) {
          const lines = e.text.split('\n').filter((l) => l.trim());
          if (lines.every((l) => /^[•\-–]\s/.test(l))) parts.push('<ul>' + lines.map((l) => `<li>${App.escapeHtml(l.replace(/^[•\-–]\s*/, ''))}</li>`).join('') + '</ul>');
          else parts.push(lines.map((l) => `<p>${App.escapeHtml(l)}</p>`).join(''));
        } else if (e.type === 'image' && e.src) {
          const wPx = Math.round(Math.min(600, e.w / deck.width * 640));
          parts.push(`<p style="text-align:center"><img src="${e.src}" width="${wPx}" alt=""></p>`);
        } else if (e.type === 'table' && e.rows) {
          parts.push('<table><tbody>' + e.rows.map((r, ri) => '<tr>' + r.map((c) => ri === 0 && e.header ? `<td><strong>${App.escapeHtml(c)}</strong></td>` : `<td>${App.escapeHtml(c)}</td>`).join('') + '</tr>').join('') + '</tbody></table>');
        }
      });
      if (s.notes) parts.push(`<p><em>Notas: ${App.escapeHtml(s.notes)}</em></p>`);
      if (i < deck.slides.length - 1) parts.push('<div class="page-break"></div>');
    });
    return parts.join('\n');
  };

  Conv.deckToSheets = function (deck) {
    const sheets = [];
    deck.slides.forEach((s, i) => s.elements.forEach((e) => {
      if (e.type === 'table' && e.rows) {
        sheets.push({
          name: `Diap ${i + 1} tabla`,
          rows: e.rows.map((r, ri) => r.map((t) => { const n = Conv.parseNumber(t); return { v: n != null ? n : t, s: ri === 0 && e.header ? { b: true } : null }; })),
          colWidths: new Array(Math.max(...e.rows.map((r) => r.length))).fill(140), merges: []
        });
      }
    }));
    const rows = [[{ v: 'Diapositiva', s: { b: true, bg: '#e2e8f0' } }, { v: 'Texto', s: { b: true, bg: '#e2e8f0' } }]];
    deck.slides.forEach((s, i) => s.elements.forEach((e) => {
      if (e.type === 'text' && e.text && e.text.trim()) rows.push([{ v: i + 1 }, { v: e.text.replace(/\n/g, ' / ') }]);
    }));
    sheets.unshift({ name: 'Contenido', rows, colWidths: [90, 640], merges: [] });
    return sheets;
  };

  Conv.blankDeck = function () {
    return { width: 13.333, height: 7.5, slides: [] };
  };

  Conv.htmlToDeck = function (html, title) {
    const doc = parseHtml(html);
    const deck = Conv.blankDeck();
    const W = deck.width, H = deck.height;
    let cur = null;
    const newSlide = (t) => {
      cur = { title: t, lines: [], images: [], tables: [] };
      sections.push(cur);
    };
    const sections = [];
    const walk = (nodes) => {
      nodes.forEach((n) => {
        if (n.nodeType !== 1) {
          const t = (n.textContent || '').trim();
          if (t) { if (!cur) newSlide(title || ''); cur.lines.push(t); }
          return;
        }
        const tag = n.tagName;
        if (/^H[1-3]$/.test(tag)) { newSlide(textOf(n)); return; }
        if (n.classList.contains('page-break')) { cur = null; return; }
        if (!cur) newSlide(title || '');
        if (tag === 'TABLE') {
          cur.tables.push(Array.from(n.rows).map((tr) => Array.from(tr.cells).map((td) => textOf(td))));
          return;
        }
        if (tag === 'UL' || tag === 'OL') {
          Array.from(n.children).forEach((li) => cur.lines.push('• ' + textOf(li)));
          return;
        }
        n.querySelectorAll && n.querySelectorAll('img').forEach((im) => cur.images.push(im.getAttribute('src')));
        if (/^(P|H4|H5|H6|BLOCKQUOTE|PRE|LI)$/.test(tag)) {
          const t = textOf(n);
          if (t) cur.lines.push(t);
          return;
        }
        if (tag === 'IMG') { cur.images.push(n.getAttribute('src')); return; }
        walk(Array.from(n.childNodes));
      });
    };
    walk(Array.from(doc.body.childNodes));

    // Divide secciones largas en varias diapositivas
    sections.forEach((sec) => {
      const chunks = [];
      let buf = [], len = 0;
      sec.lines.forEach((l) => {
        if (buf.length >= 7 || len + l.length > 650) { chunks.push(buf); buf = []; len = 0; }
        buf.push(l.length > 400 ? l.slice(0, 397) + '…' : l);
        len += l.length;
      });
      if (buf.length || !chunks.length) chunks.push(buf);
      chunks.forEach((lines, ci) => {
        const elements = [];
        const t = sec.title ? sec.title + (ci > 0 ? ' (cont.)' : '') : '';
        if (t) elements.push(Conv.textEl(t, 0.6, 0.35, W - 1.2, 1.1, { size: 34, bold: true, color: '#0f172a', valign: 'middle' }));
        const img = ci === 0 ? sec.images.filter(Boolean)[0] : null;
        const bodyW = img ? (W - 1.2) * 0.55 : W - 1.2;
        if (lines.length) elements.push(Conv.textEl(lines.join('\n'), 0.6, t ? 1.6 : 0.6, bodyW, H - (t ? 2.2 : 1.2), { size: lines.join('').length > 450 ? 16 : 20, color: '#1e293b' }));
        if (img) elements.push({ id: App.uid('el'), type: 'image', x: 0.6 + bodyW + 0.3, y: 1.6, w: (W - 1.2) * 0.45 - 0.3, h: H - 2.4, src: img, fit: 'contain' });
        deck.slides.push({ id: App.uid('s'), bg: '#ffffff', elements, notes: '' });
      });
      sec.tables.forEach((rows) => Conv.tableSlides(deck, sec.title || 'Tabla', rows));
    });
    if (!deck.slides.length) deck.slides.push({ id: App.uid('s'), bg: '#ffffff', elements: [Conv.textEl(title || 'Presentación', 0.6, 2.8, W - 1.2, 1.5, { size: 40, bold: true, align: 'center', valign: 'middle' })], notes: '' });
    return deck;
  };

  Conv.textEl = function (text, x, y, w, h, style) {
    return {
      id: App.uid('el'), type: 'text', x, y, w, h, text,
      style: Object.assign({ size: 20, color: '#111111', bold: false, italic: false, underline: false, align: 'left', valign: 'top', font: null }, style || {})
    };
  };

  Conv.tableSlides = function (deck, title, rows) {
    const W = deck.width, H = deck.height;
    const maxRows = 12, maxCols = 8;
    const header = rows[0] || [];
    const body = rows.slice(1);
    for (let i = 0; i < Math.max(1, Math.ceil(body.length / (maxRows - 1))); i++) {
      const part = [header].concat(body.slice(i * (maxRows - 1), (i + 1) * (maxRows - 1))).map((r) => r.slice(0, maxCols).map((c) => String(c == null ? '' : c)));
      const elements = [Conv.textEl(title + (i > 0 ? ' (cont.)' : ''), 0.5, 0.3, W - 1, 0.9, { size: 28, bold: true, valign: 'middle' })];
      elements.push({ id: App.uid('el'), type: 'table', x: 0.5, y: 1.3, w: W - 1, h: Math.min(H - 1.7, 0.42 * part.length), rows: part, header: true, style: { size: part.length > 8 ? 11 : 13, color: '#111111' } });
      deck.slides.push({ id: App.uid('s'), bg: '#ffffff', elements, notes: '' });
    }
  };

  Conv.sheetsToDeck = function (sheets) {
    const deck = Conv.blankDeck();
    sheets.forEach((sh) => {
      const rows = trimSheet(sh.rows).map((r) => r.map((c) => cellDisplay(c)));
      if (rows.length) Conv.tableSlides(deck, sh.name, rows);
    });
    if (!deck.slides.length) deck.slides.push({ id: App.uid('s'), bg: '#ffffff', elements: [], notes: '' });
    return deck;
  };

  Conv.imagesToHtml = function (images) {
    return images.map((im) => `<p style="text-align:center"><img src="${im.dataUrl}" width="${Math.min(640, im.width)}" alt=""></p>`).join('');
  };

  Conv.imagesToDeck = function (images) {
    const deck = Conv.blankDeck();
    images.forEach((im) => {
      const r = Math.min((deck.width - 0.4) / im.width, (deck.height - 0.4) / im.height);
      const w = im.width * r, h = im.height * r;
      deck.slides.push({ id: App.uid('s'), bg: '#ffffff', notes: '', elements: [{ id: App.uid('el'), type: 'image', x: (deck.width - w) / 2, y: (deck.height - h) / 2, w, h, src: im.dataUrl }] });
    });
    return deck;
  };

  /* ======================================================================
     Presentación → PPTX (PptxGenJS)
     ====================================================================== */
  const hex = (c) => (c || '#000000').replace('#', '').toUpperCase();

  Conv.deckToPptx = async function (deck, title) {
    await App.lib('pptx');
    const pptx = new window.PptxGenJS();
    pptx.defineLayout({ name: 'PDFCTM', width: deck.width, height: deck.height });
    pptx.layout = 'PDFCTM';
    pptx.author = 'PDFCTM';
    pptx.title = title || 'Presentación';
    const SH = pptx.ShapeType || pptx.shapes;
    const shapeType = (k) => ({ rect: SH.rect, roundRect: SH.roundRect, ellipse: SH.ellipse, triangle: SH.triangle, line: SH.line })[k] || SH.rect;

    for (const s of deck.slides) {
      const slide = pptx.addSlide();
      slide.background = { color: hex(s.bg || '#ffffff') };
      for (const e of s.elements) {
        const box = { x: e.x, y: e.y, w: Math.max(0.05, e.w), h: Math.max(0.05, e.h) };
        if (e.type === 'text') {
          const st = e.style || {};
          const opts = Object.assign({}, box, {
            fontSize: st.size || 18, color: hex(st.color), bold: !!st.bold, italic: !!st.italic,
            underline: st.underline ? { style: 'sng' } : undefined, align: st.align || 'left',
            valign: st.valign || 'top', fontFace: st.font || 'Calibri', margin: 4, fit: 'none', paraSpaceAfter: 2
          });
          if (e.fill) opts.fill = { color: hex(e.fill) };
          if (e.line) opts.line = { color: hex(e.line.color), width: e.line.width || 1 };
          if (e.shape && e.shape !== 'rect') opts.shape = shapeType(e.shape);
          const lines = String(e.text || '').split('\n');
          const runs = lines.map((l, i) => {
            const bullet = /^•\s/.test(l);
            return { text: bullet ? l.replace(/^•\s*/, '') : l, options: Object.assign({ breakLine: i < lines.length - 1 }, bullet ? { bullet: true } : {}) };
          });
          slide.addText(runs, opts);
        } else if (e.type === 'shape') {
          const opts = Object.assign({}, box, {
            fill: e.fill ? { color: hex(e.fill) } : { type: 'none' },
            line: e.line ? { color: hex(e.line.color), width: e.line.width || 1 } : { type: 'none' }
          });
          if (e.shape === 'roundRect') opts.rectRadius = 0.15;
          if (e.shape === 'line' && e.flip) opts.flipV = true;
          slide.addShape(shapeType(e.shape), opts);
        } else if (e.type === 'image' && e.src) {
          let src = e.src;
          if (!/^data:image\/(png|jpe?g|gif)/i.test(src)) src = (await App.normalizeImage(src, 2400, false)).dataUrl;
          const imgOpts = Object.assign({ data: src }, box);
          if (e.fit === 'contain') {
            const im = await App.loadImage(src);
            imgOpts.sizing = { type: 'contain', w: box.w, h: box.h };
            void im;
          }
          slide.addImage(imgOpts);
        } else if (e.type === 'table' && e.rows) {
          const st = e.style || {};
          const rows = e.rows.map((r, ri) => r.map((c) => ({
            text: String(c == null ? '' : c),
            options: ri === 0 && e.header ? { bold: true, fill: { color: 'E2E8F0' } } : { fill: { color: 'FFFFFF' } }
          })));
          slide.addTable(rows, Object.assign({}, box, { fontSize: st.size || 12, color: hex(st.color || '#111111'), border: { type: 'solid', pt: 0.75, color: '94A3B8' }, autoPage: false }));
        }
      }
      if (s.notes) slide.addNotes(s.notes);
    }
    return pptx.write({ outputType: 'blob' });
  };

  /* ======================================================================
     Presentación → PDF (jsPDF, vectorial)
     ====================================================================== */
  Conv.deckToPdf = async function (deck) {
    await App.lib('jspdf');
    const { jsPDF } = window.jspdf;
    const pdf = new jsPDF({ orientation: deck.width >= deck.height ? 'landscape' : 'portrait', unit: 'in', format: [deck.width, deck.height], compress: true });
    const rgb = (c) => {
      const h = (c || '#000000').replace('#', '');
      return [parseInt(h.slice(0, 2), 16) || 0, parseInt(h.slice(2, 4), 16) || 0, parseInt(h.slice(4, 6), 16) || 0];
    };
    const fontStyle = (st) => (st.bold && st.italic ? 'bolditalic' : st.bold ? 'bold' : st.italic ? 'italic' : 'normal');
    const family = (st) => (/times|georgia|garamond|serif|cambria/i.test(st.font || '') ? 'times' : /courier|mono|consolas/i.test(st.font || '') ? 'courier' : 'helvetica');

    for (let i = 0; i < deck.slides.length; i++) {
      const s = deck.slides[i];
      if (i > 0) pdf.addPage([deck.width, deck.height], deck.width >= deck.height ? 'landscape' : 'portrait');
      pdf.setFillColor(...rgb(s.bg || '#ffffff'));
      pdf.rect(0, 0, deck.width, deck.height, 'F');
      for (const e of s.elements) {
        const fillOn = !!e.fill;
        const lineOn = !!e.line;
        if (fillOn) pdf.setFillColor(...rgb(e.fill));
        if (lineOn) { pdf.setDrawColor(...rgb(e.line.color)); pdf.setLineWidth((e.line.width || 1) / 72); }
        const mode = fillOn && lineOn ? 'FD' : fillOn ? 'F' : lineOn ? 'S' : null;
        const drawShape = (kind) => {
          if (!mode && kind !== 'line') return;
          if (kind === 'ellipse') pdf.ellipse(e.x + e.w / 2, e.y + e.h / 2, e.w / 2, e.h / 2, mode);
          else if (kind === 'roundRect') pdf.roundedRect(e.x, e.y, e.w, e.h, Math.min(e.w, e.h) * 0.12, Math.min(e.w, e.h) * 0.12, mode);
          else if (kind === 'triangle') pdf.triangle(e.x + e.w / 2, e.y, e.x + e.w, e.y + e.h, e.x, e.y + e.h, mode);
          else if (kind === 'line') {
            if (!lineOn) { pdf.setDrawColor(0, 0, 0); pdf.setLineWidth(1 / 72); }
            if (e.flip) pdf.line(e.x, e.y + e.h, e.x + e.w, e.y); else pdf.line(e.x, e.y, e.x + e.w, e.y + e.h);
          } else pdf.rect(e.x, e.y, e.w, e.h, mode);
        };
        if (e.type === 'shape') drawShape(e.shape);
        else if (e.type === 'image' && e.src) {
          try {
            let src = e.src;
            if (!/^data:image\/(png|jpe?g)/i.test(src)) src = (await App.normalizeImage(src, 2400, false)).dataUrl;
            const fmt = /^data:image\/png/i.test(src) ? 'PNG' : 'JPEG';
            let { x, y, w, h } = e;
            if (e.fit === 'contain') {
              const im = await App.loadImage(src);
              const r = Math.min(w / im.naturalWidth, h / im.naturalHeight);
              const nw = im.naturalWidth * r, nh = im.naturalHeight * r;
              x += (w - nw) / 2; y += (h - nh) / 2; w = nw; h = nh;
            }
            pdf.addImage(src, fmt, x, y, w, h, undefined, 'FAST');
          } catch (err) { console.warn('Imagen omitida en PDF', err); }
        } else if (e.type === 'text') {
          if (e.shape || fillOn || lineOn) drawShape(e.shape || 'rect');
          const st = e.style || {};
          pdf.setFont(family(st), fontStyle(st));
          pdf.setFontSize(st.size || 18);
          pdf.setTextColor(...rgb(st.color));
          const pad = 0.06;
          const lineH = (st.size || 18) * 1.18 / 72;
          const lines = [];
          String(e.text || '').split('\n').forEach((l) => {
            const t = Conv.winAnsi(l);
            const wrapped = pdf.splitTextToSize(t || ' ', Math.max(0.2, e.w - pad * 2));
            wrapped.forEach((w) => lines.push(w));
          });
          const total = lines.length * lineH;
          let y = e.y + pad;
          if (st.valign === 'middle') y = e.y + (e.h - total) / 2;
          else if (st.valign === 'bottom') y = e.y + e.h - total - pad;
          const align = st.align === 'center' ? 'center' : st.align === 'right' ? 'right' : 'left';
          const x = align === 'center' ? e.x + e.w / 2 : align === 'right' ? e.x + e.w - pad : e.x + pad;
          lines.forEach((ln, k) => {
            const yy = y + k * lineH;
            pdf.text(ln, x, yy, { align, baseline: 'top' });
            if (st.underline) {
              const tw = pdf.getTextWidth(ln);
              const x0 = align === 'center' ? x - tw / 2 : align === 'right' ? x - tw : x;
              pdf.setDrawColor(...rgb(st.color));
              pdf.setLineWidth(0.8 / 72);
              pdf.line(x0, yy + (st.size || 18) / 72 * 0.95, x0 + tw, yy + (st.size || 18) / 72 * 0.95);
            }
          });
        } else if (e.type === 'table' && e.rows && e.rows.length) {
          const st = e.style || {};
          const nr = e.rows.length;
          const nc = Math.max(...e.rows.map((r) => r.length));
          const cw = e.w / nc, rh = e.h / nr;
          pdf.setFontSize(st.size || 12);
          pdf.setDrawColor(148, 163, 184);
          pdf.setLineWidth(0.75 / 72);
          e.rows.forEach((r, ri) => {
            for (let ci = 0; ci < nc; ci++) {
              const cx = e.x + ci * cw, cy = e.y + ri * rh;
              if (ri === 0 && e.header) { pdf.setFillColor(226, 232, 240); pdf.rect(cx, cy, cw, rh, 'FD'); } else pdf.rect(cx, cy, cw, rh, 'S');
              pdf.setFont('helvetica', ri === 0 && e.header ? 'bold' : 'normal');
              pdf.setTextColor(...rgb(st.color || '#111111'));
              const txt = pdf.splitTextToSize(Conv.winAnsi(r[ci] == null ? '' : r[ci]), cw - 0.1);
              pdf.text(txt.slice(0, Math.max(1, Math.floor(rh / ((st.size || 12) * 1.15 / 72)))), cx + 0.05, cy + 0.05, { baseline: 'top' });
            }
          });
        }
      }
    }
    return pdf.output('blob');
  };

  /* ======================================================================
     Imágenes → PDF y PDF → imágenes / unir
     ====================================================================== */
  Conv.imagesToPdf = async function (images, opts) {
    opts = opts || {};
    await App.lib('pdflib');
    const { PDFDocument } = window.PDFLib;
    const pdf = await PDFDocument.create();
    const size = Conv.PAGE_SIZES[opts.pageSize || 'a4'] || Conv.PAGE_SIZES.a4;
    for (const im of images) {
      const isPng = /^data:image\/png/i.test(im.dataUrl);
      let dataUrl = im.dataUrl;
      if (!isPng && !/^data:image\/jpe?g/i.test(dataUrl)) dataUrl = (await App.normalizeImage(dataUrl, 3000, true)).dataUrl;
      const bytes = App.dataUrlToBytes(dataUrl);
      const emb = /^data:image\/png/i.test(dataUrl) ? await pdf.embedPng(bytes) : await pdf.embedJpg(bytes);
      if (opts.fit === 'image') {
        const page = pdf.addPage([emb.width * 0.75, emb.height * 0.75]);
        page.drawImage(emb, { x: 0, y: 0, width: emb.width * 0.75, height: emb.height * 0.75 });
      } else {
        const landscape = emb.width > emb.height;
        const pw = landscape ? size.h : size.w, ph = landscape ? size.w : size.h;
        const page = pdf.addPage([pw, ph]);
        const m = 24;
        const r = Math.min((pw - m * 2) / emb.width, (ph - m * 2) / emb.height);
        const w = emb.width * r, h = emb.height * r;
        page.drawImage(emb, { x: (pw - w) / 2, y: (ph - h) / 2, width: w, height: h });
      }
    }
    return pdf.save();
  };

  Conv.pdfToImagesZip = async function (bytes, baseName, onProgress) {
    await App.lib('pdfjs', 'jszip');
    const doc = await window.pdfjsLib.getDocument({ data: bytes.slice() }).promise;
    const zip = new window.JSZip();
    for (let n = 1; n <= doc.numPages; n++) {
      if (onProgress) onProgress(n, doc.numPages);
      const page = await doc.getPage(n);
      const r = await Conv.renderPdfPage(page, 2, 'image/png');
      const blob = await new Promise((res) => r.canvas.toBlob(res, 'image/png'));
      zip.file(`${baseName}-pagina-${String(n).padStart(3, '0')}.png`, blob);
    }
    doc.destroy();
    return zip.generateAsync({ type: 'blob' });
  };

  Conv.mergePdfs = async function (list) {
    await App.lib('pdflib');
    const { PDFDocument } = window.PDFLib;
    const out = await PDFDocument.create();
    for (const bytes of list) {
      const src = await PDFDocument.load(bytes, { ignoreEncryption: true });
      const pages = await out.copyPages(src, src.getPageIndices());
      pages.forEach((p) => out.addPage(p));
    }
    return out.save();
  };

  /* ======================================================================
     Traductores de paquete → modelo pedido
     ====================================================================== */
  Conv.bundleToHtml = async function (b, opts) {
    if (b.html != null) return b.html;
    if (b.pdfBytes) return Conv.pdfToHtml(b.pdfBytes, opts);
    if (b.sheets) return Conv.sheetsToHtml(await Conv.evaluateSheets(b.sheets));
    if (b.deck) return Conv.deckToHtml(b.deck);
    if (b.images) return Conv.imagesToHtml(b.images);
    return '';
  };
  Conv.bundleToSheets = async function (b, opts) {
    if (b.sheets) return Conv.evaluateSheets(b.sheets);
    if (b.pdfBytes) return Conv.pdfToSheets(b.pdfBytes, opts);
    if (b.deck) return Conv.deckToSheets(b.deck);
    if (b.html != null) return Conv.htmlToSheets(b.html);
    return [{ name: 'Hoja1', rows: [], colWidths: [], merges: [] }];
  };
  Conv.bundleToDeck = async function (b, opts) {
    if (b.deck) return b.deck;
    if (b.pdfBytes) return Conv.pdfToDeck(b.pdfBytes, (opts && opts.pptMode) || 'image', opts);
    if (b.images) return Conv.imagesToDeck(b.images);
    if (b.sheets) return Conv.sheetsToDeck(await Conv.evaluateSheets(b.sheets));
    if (b.html != null) return Conv.htmlToDeck(b.html, App.baseName(b.name));
    return Conv.blankDeck();
  };

  /**
   * Exporta un paquete al formato pedido.
   * target: docx | pdf | xlsx | pptx | html | txt | csv | png
   * Devuelve { blob, fileName }
   */
  Conv.exportBundle = async function (b, target, opts) {
    opts = opts || {};
    const base = App.safeFileName(App.baseName(b.name));
    const progress = opts.onProgress;
    let blob;
    switch (target) {
      case 'docx': {
        const html = await Conv.bundleToHtml(b, { onProgress: progress });
        blob = await Conv.htmlToDocx(html, { title: base, pageSize: opts.pageSize || (b.meta && b.meta.pageSize) });
        break;
      }
      case 'pdf': {
        if (b.pdfBytes) blob = new Blob([b.pdfBytes], { type: App.MIME.pdf });
        else if (b.images) blob = new Blob([await Conv.imagesToPdf(b.images, { pageSize: opts.pageSize || 'a4', fit: opts.fit })], { type: App.MIME.pdf });
        else if (b.deck) blob = await Conv.deckToPdf(b.deck);
        else if (b.sheets) {
          await Conv.evaluateSheets(b.sheets);
          const maxCols = Math.max(0, ...b.sheets.map((s) => Math.max(0, ...trimSheet(s.rows).map((r) => r.length))));
          blob = await Conv.htmlToPdf(Conv.sheetsToHtml(b.sheets), { pageSize: opts.pageSize || 'letter', orientation: maxCols > 6 ? 'landscape' : 'portrait', title: base, fontSize: maxCols > 10 ? 7 : maxCols > 6 ? 9 : 10 });
        } else blob = await Conv.htmlToPdf(await Conv.bundleToHtml(b), { pageSize: opts.pageSize || (b.meta && b.meta.pageSize), title: base });
        break;
      }
      case 'xlsx':
        blob = await Conv.sheetsToXlsx(await Conv.bundleToSheets(b, { onProgress: progress }));
        break;
      case 'csv': {
        const sheets = await Conv.bundleToSheets(b, { onProgress: progress });
        blob = Conv.sheetToCsv(sheets[0]);
        break;
      }
      case 'pptx':
        blob = await Conv.deckToPptx(await Conv.bundleToDeck(b, { onProgress: progress, pptMode: opts.pptMode }), base);
        break;
      case 'html':
        blob = new Blob([Conv.htmlToStandalone(await Conv.bundleToHtml(b, { onProgress: progress }), base)], { type: 'text/html;charset=utf-8' });
        break;
      case 'txt':
        blob = new Blob([Conv.htmlToText(await Conv.bundleToHtml(b, { onProgress: progress }))], { type: 'text/plain;charset=utf-8' });
        break;
      case 'png': {
        let pdfBytes = b.pdfBytes;
        if (!pdfBytes) {
          const pdfBlob = (await Conv.exportBundle(b, 'pdf', opts)).blob;
          pdfBytes = new Uint8Array(await pdfBlob.arrayBuffer());
        }
        blob = await Conv.pdfToImagesZip(pdfBytes, base, progress);
        return { blob, fileName: base + '-imagenes.zip' };
      }
      default:
        throw App.userError('Formato de salida no soportado: ' + target);
    }
    return { blob, fileName: `${base}.${target}` };
  };
})();
