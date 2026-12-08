/* =========================================================================
   PDFCTM · Lectores de formatos (importadores)
   Todo archivo se convierte a un "paquete" común:
     { name, kind, html?, sheets?, deck?, pdfBytes?, images?, meta? }
   - html   : documento con formato (párrafos, títulos, tablas, imágenes)
   - sheets : [{ name, rows:[[{v,f,s}]], colWidths:[px], merges:[{r,c,rs,cs}] }]
   - deck   : { width, height (pulgadas), slides:[{ bg, elements:[], notes }] }
   Los editores y el conversor usan este mismo modelo.
   ========================================================================= */
(function () {
  'use strict';
  const App = window.App;
  const Conv = window.Conv || (window.Conv = {});

  /* ======================================================================
     Utilidades XML (para docx y pptx)
     ====================================================================== */
  const X = {
    parse(text) { return new DOMParser().parseFromString(text, 'application/xml'); },
    kids(el, name) { return el ? Array.from(el.children).filter((c) => !name || c.nodeName === name) : []; },
    kid(el, name) { return el ? Array.from(el.children).find((c) => c.nodeName === name) || null : null; },
    path(el, ...names) {
      let cur = el;
      for (const n of names) { cur = X.kid(cur, n); if (!cur) return null; }
      return cur;
    },
    all(el, name) { return el ? Array.from(el.getElementsByTagName(name)) : []; },
    attr(el, name) { return el ? el.getAttribute(name) : null; },
    val(el, name) { const k = X.kid(el, name); return k ? k.getAttribute('w:val') : null; }
  };
  Conv.X = X;

  function relsMap(xmlText) {
    const map = {};
    if (!xmlText) return map;
    const doc = X.parse(xmlText);
    X.all(doc, 'Relationship').forEach((r) => {
      map[r.getAttribute('Id')] = { target: r.getAttribute('Target'), type: r.getAttribute('Type') || '', mode: r.getAttribute('TargetMode') };
    });
    return map;
  }

  function resolvePath(base, target) {
    if (!target) return '';
    if (target.startsWith('/')) return target.slice(1);
    const parts = base.split('/');
    parts.pop();
    target.split('/').forEach((p) => {
      if (p === '..') parts.pop();
      else if (p !== '.') parts.push(p);
    });
    return parts.join('/');
  }

  function mimeFromName(name) {
    const ext = (name.split('.').pop() || '').toLowerCase();
    return {
      png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp',
      svg: 'image/svg+xml', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff', emf: 'image/emf', wmf: 'image/wmf'
    }[ext] || 'application/octet-stream';
  }

  async function zipImage(zip, path) {
    const f = zip.file(path);
    if (!f) return null;
    const mime = mimeFromName(path);
    if (mime === 'image/emf' || mime === 'image/wmf' || mime === 'image/tiff') return null; // el navegador no los dibuja
    const b64 = await f.async('base64');
    return `data:${mime};base64,${b64}`;
  }

  const HL = { // colores de resaltado de Word
    yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000',
    darkBlue: '#00008b', darkCyan: '#008b8b', darkGreen: '#006400', darkMagenta: '#800080', darkRed: '#8b0000',
    darkYellow: '#808000', darkGray: '#a9a9a9', lightGray: '#d3d3d3', black: '#000000', white: '#ffffff'
  };

  /* ======================================================================
     DOCX → HTML (lector propio, conserva colores, tamaños, alineación,
     listas, tablas con celdas combinadas, imágenes y saltos de página)
     ====================================================================== */
  Conv.docxToHtml = async function (arrayBuffer) {
    await App.lib('jszip');
    const zip = await window.JSZip.loadAsync(arrayBuffer);
    const docFile = zip.file('word/document.xml');
    if (!docFile) throw App.userError('El archivo no parece ser un documento de Word válido.');
    const docXml = X.parse(await docFile.async('text'));
    const rels = relsMap(zip.file('word/_rels/document.xml.rels') ? await zip.file('word/_rels/document.xml.rels').async('text') : '');
    const stylesXml = zip.file('word/styles.xml') ? X.parse(await zip.file('word/styles.xml').async('text')) : null;
    const numXml = zip.file('word/numbering.xml') ? X.parse(await zip.file('word/numbering.xml').async('text')) : null;

    // ---- Estilos: títulos y tamaño por defecto
    const styleInfo = {};
    let defaultSz = 22; // medio-puntos (11 pt)
    if (stylesXml) {
      const rPrDef = X.all(stylesXml, 'w:rPrDefault')[0];
      const sz = rPrDef && X.all(rPrDef, 'w:sz')[0];
      if (sz) defaultSz = parseInt(sz.getAttribute('w:val'), 10) || 22;
      X.all(stylesXml, 'w:style').forEach((s) => {
        const id = s.getAttribute('w:styleId');
        const name = (X.val(s, 'w:name') || '').toLowerCase();
        const pPr = X.kid(s, 'w:pPr');
        const outline = pPr ? X.val(pPr, 'w:outlineLvl') : null;
        let heading = null;
        const m = name.match(/^heading\s*(\d)/) || (id || '').toLowerCase().match(/^(?:heading|ttulo|titulo)(\d)/);
        if (m) heading = parseInt(m[1], 10);
        else if (outline != null && /heading|t[ií]tulo/.test(name)) heading = parseInt(outline, 10) + 1;
        if (name === 'title' || id === 'Title' || id === 'Ttulo') heading = 1;
        const rPr = X.kid(s, 'w:rPr');
        const sNum = pPr ? X.kid(pPr, 'w:numPr') : null;
        styleInfo[id] = {
          numId: sNum ? X.val(sNum, 'w:numId') : null,
          ilvl: sNum ? parseInt(X.val(sNum, 'w:ilvl') || '0', 10) : 0,
          heading: heading ? Math.min(6, heading) : null,
          quote: /quote|cita/.test(name),
          subtitle: name === 'subtitle',
          listParagraph: /list paragraph|prrafodelista/.test(name),
          bold: rPr ? !!X.kid(rPr, 'w:b') : false
        };
      });
    }

    // ---- Numeración: viñetas o números por nivel
    const numFormats = {};
    if (numXml) {
      const abstract = {};
      X.all(numXml, 'w:abstractNum').forEach((a) => {
        const lv = {};
        X.kids(a, 'w:lvl').forEach((l) => { lv[l.getAttribute('w:ilvl')] = X.val(l, 'w:numFmt') || 'bullet'; });
        abstract[a.getAttribute('w:abstractNumId')] = lv;
      });
      X.all(numXml, 'w:num').forEach((n) => {
        const absId = X.val(n, 'w:abstractNumId');
        numFormats[n.getAttribute('w:numId')] = abstract[absId] || {};
      });
    }

    // ---- Tamaño de página
    let pageSize = 'letter';
    const pgSz = X.all(docXml, 'w:pgSz')[0];
    if (pgSz) {
      const w = parseInt(pgSz.getAttribute('w:w'), 10);
      const h = parseInt(pgSz.getAttribute('w:h'), 10);
      if (Math.abs(w - 11906) < 200 && Math.abs(h - 16838) < 200) pageSize = 'a4';
      else if (Math.abs(w - 12240) < 200 && Math.abs(h - 20160) < 300) pageSize = 'legal';
      else if (Math.abs(w - 12240) < 200 && Math.abs(h - 18720) < 300) pageSize = 'oficio';
    }

    const imageCache = {};
    async function imageFor(rId) {
      if (!rId || !rels[rId]) return null;
      if (imageCache[rId] !== undefined) return imageCache[rId];
      const path = resolvePath('word/document.xml', rels[rId].target);
      imageCache[rId] = await zipImage(zip, path);
      return imageCache[rId];
    }

    const esc = App.escapeHtml;

    function colorOf(v) {
      if (!v || v === 'auto') return null;
      return /^[0-9a-f]{6}$/i.test(v) ? '#' + v.toLowerCase() : null;
    }

    function runStyle(rPr) {
      const st = [];
      const wrap = [];
      if (!rPr) return { st, wrap };
      const b = X.kid(rPr, 'w:b');
      if (b && b.getAttribute('w:val') !== '0' && b.getAttribute('w:val') !== 'false') wrap.push('strong');
      const i = X.kid(rPr, 'w:i');
      if (i && i.getAttribute('w:val') !== '0' && i.getAttribute('w:val') !== 'false') wrap.push('em');
      const u = X.kid(rPr, 'w:u');
      if (u && u.getAttribute('w:val') && u.getAttribute('w:val') !== 'none') wrap.push('u');
      if (X.kid(rPr, 'w:strike') || X.kid(rPr, 'w:dstrike')) wrap.push('s');
      const va = X.val(rPr, 'w:vertAlign');
      if (va === 'superscript') wrap.push('sup');
      if (va === 'subscript') wrap.push('sub');
      const c = colorOf(X.val(rPr, 'w:color'));
      if (c && c !== '#000000') st.push('color:' + c);
      const sz = parseInt(X.val(rPr, 'w:sz'), 10);
      if (sz && sz !== defaultSz) st.push('font-size:' + (sz / 2) + 'pt');
      const hl = X.val(rPr, 'w:highlight');
      if (hl && HL[hl]) st.push('background-color:' + HL[hl]);
      else {
        const shd = X.kid(rPr, 'w:shd');
        const fill = shd && colorOf(shd.getAttribute('w:fill'));
        if (fill && fill !== '#ffffff') st.push('background-color:' + fill);
      }
      const fonts = X.kid(rPr, 'w:rFonts');
      const face = fonts && (fonts.getAttribute('w:ascii') || fonts.getAttribute('w:hAnsi'));
      if (face) st.push(`font-family:'${face.replace(/'/g, '')}'`);
      return { st, wrap };
    }

    async function runsHtml(container) {
      let out = '';
      for (const node of Array.from(container.children)) {
        const n = node.nodeName;
        if (n === 'w:r') out += await runHtml(node);
        else if (n === 'w:hyperlink') {
          const rId = node.getAttribute('r:id');
          const href = rId && rels[rId] ? rels[rId].target : (node.getAttribute('w:anchor') ? '#' + node.getAttribute('w:anchor') : '');
          const inner = await runsHtml(node);
          out += href ? `<a href="${esc(href)}">${inner}</a>` : inner;
        } else if (['w:ins', 'w:smartTag', 'w:fldSimple', 'w:customXml', 'w:sdtContent', 'w:moveTo'].includes(n)) {
          out += await runsHtml(node);
        } else if (n === 'w:sdt') {
          const c = X.kid(node, 'w:sdtContent');
          if (c) out += await runsHtml(c);
        }
      }
      return out;
    }

    let pendingPageBreak = false;

    async function runHtml(r) {
      const rPr = X.kid(r, 'w:rPr');
      const text = await runContent(Array.from(r.children));
      if (!text) return '';
      const { st, wrap } = runStyle(rPr);
      let html = text;
      wrap.forEach((t) => { html = `<${t}>${html}</${t}>`; });
      if (st.length) html = `<span style="${st.join(';')}">${html}</span>`;
      return html;
    }

    async function runContent(children) {
      let text = '';
      for (const c of children) {
        const n = c.nodeName;
        if (n === 'w:t') text += esc(c.textContent);
        else if (n === 'w:tab') text += '&emsp;';
        else if (n === 'w:br' || n === 'w:cr') {
          if (c.getAttribute('w:type') === 'page') pendingPageBreak = true;
          else text += '<br>';
        } else if (n === 'w:noBreakHyphen') text += '-';
        else if (n === 'w:sym') text += '&#x' + (c.getAttribute('w:char') || '2022').replace(/^F0/i, '') + ';';
        else if (n === 'w:drawing') {
          const blip = X.all(c, 'a:blip')[0];
          const ext = X.all(c, 'wp:extent')[0];
          const src = blip ? await imageFor(blip.getAttribute('r:embed') || blip.getAttribute('r:link')) : null;
          if (src) {
            const w = ext ? Math.round(parseInt(ext.getAttribute('cx'), 10) / 9525) : null;
            const h = ext ? Math.round(parseInt(ext.getAttribute('cy'), 10) / 9525) : null;
            text += `<img src="${src}"${w ? ` width="${w}"` : ''}${h ? ` height="${h}"` : ''} alt="">`;
          }
        } else if (n === 'w:pict' || n === 'w:object') {
          const im = X.all(c, 'v:imagedata')[0];
          const src = im ? await imageFor(im.getAttribute('r:id')) : null;
          if (src) text += `<img src="${src}" alt="">`;
        } else if (n === 'mc:AlternateContent') {
          const choice = X.kid(c, 'mc:Choice') || X.kid(c, 'mc:Fallback');
          if (choice) text += await runContent(Array.from(choice.children));
        }
      }
      return text;
    }

    function paraAttrs(pPr) {
      const st = [];
      if (!pPr) return st;
      const jc = X.val(pPr, 'w:jc');
      if (jc === 'center') st.push('text-align:center');
      else if (jc === 'right' || jc === 'end') st.push('text-align:right');
      else if (jc === 'both' || jc === 'distribute') st.push('text-align:justify');
      const ind = X.kid(pPr, 'w:ind');
      if (ind && !X.kid(pPr, 'w:numPr')) {
        const left = parseInt(ind.getAttribute('w:left') || ind.getAttribute('w:start'), 10);
        if (left > 0) st.push('margin-left:' + Math.round(left / 15) + 'px');
        const first = parseInt(ind.getAttribute('w:firstLine'), 10);
        if (first > 0) st.push('text-indent:' + Math.round(first / 15) + 'px');
      }
      const sp = X.kid(pPr, 'w:spacing');
      if (sp) {
        const line = parseInt(sp.getAttribute('w:line'), 10);
        const rule = sp.getAttribute('w:lineRule');
        if (line && (!rule || rule === 'auto') && line !== 240 && line !== 259 && line !== 276) {
          st.push('line-height:' + (line / 240).toFixed(2));
        }
      }
      const shd = X.kid(pPr, 'w:shd');
      const fill = shd && colorOf(shd.getAttribute('w:fill'));
      if (fill && fill !== '#ffffff') st.push('background-color:' + fill);
      return st;
    }

    // Construcción de listas anidadas
    const out = [];
    let listStack = []; // [{tag, numId}]
    function closeLists(toLevel) {
      while (listStack.length > toLevel) out.push(`</li></${listStack.pop().tag}>`);
    }

    async function paragraphHtml(p) {
      const pPr = X.kid(p, 'w:pPr');
      const styleId = pPr ? X.val(pPr, 'w:pStyle') : null;
      const info = (styleId && styleInfo[styleId]) || {};
      if (pPr && X.kid(pPr, 'w:pageBreakBefore')) pendingPageBreak = true;
      pendingPageBreak = pendingPageBreak || false;
      const before = pendingPageBreak;
      pendingPageBreak = false;
      let inner = await runsHtml(p);
      const breakAfter = pendingPageBreak;
      pendingPageBreak = false;
      const st = paraAttrs(pPr);
      const styleAttr = st.length ? ` style="${st.join(';')}"` : '';
      const numPr = pPr ? X.kid(pPr, 'w:numPr') : null;
      let numId = numPr ? X.val(numPr, 'w:numId') : null;
      let ilvl = numPr ? parseInt(X.val(numPr, 'w:ilvl') || '0', 10) : 0;
      if (!numId && info.numId) { numId = info.numId; ilvl = info.ilvl || 0; }
      else if (numPr && !X.kid(numPr, 'w:numId') && info.numId) numId = info.numId;
      return { inner, styleAttr, info, numId: numId && numId !== '0' ? numId : null, ilvl, before, breakAfter };
    }

    async function tableHtml(tbl) {
      const rows = X.kids(tbl, 'w:tr');
      const grid = []; // filas de celdas {html, colspan, vmerge, style, col}
      for (const tr of rows) {
        const cells = [];
        let col = 0;
        for (const tc of X.kids(tr, 'w:tc')) {
          const tcPr = X.kid(tc, 'w:tcPr');
          const span = tcPr ? parseInt(X.val(tcPr, 'w:gridSpan') || '1', 10) : 1;
          const vm = tcPr ? X.kid(tcPr, 'w:vMerge') : null;
          const vmerge = vm ? (vm.getAttribute('w:val') === 'restart' ? 'restart' : 'continue') : null;
          const st = [];
          const shd = tcPr ? X.kid(tcPr, 'w:shd') : null;
          const fill = shd && colorOf(shd.getAttribute('w:fill'));
          if (fill) st.push('background-color:' + fill);
          const va = tcPr ? X.val(tcPr, 'w:vAlign') : null;
          if (va === 'center') st.push('vertical-align:middle');
          else if (va === 'bottom') st.push('vertical-align:bottom');
          const html = await blocksHtml(tc, true);
          cells.push({ html, colspan: span, vmerge, style: st.join(';'), col });
          col += span;
        }
        grid.push(cells);
      }
      // Calcula rowspan a partir de vMerge
      let html = '<table><tbody>';
      grid.forEach((cells, r) => {
        html += '<tr>';
        cells.forEach((c) => {
          if (c.vmerge === 'continue') return;
          let rowspan = 1;
          if (c.vmerge === 'restart') {
            for (let k = r + 1; k < grid.length; k++) {
              const below = grid[k].find((x) => x.col === c.col);
              if (below && below.vmerge === 'continue') rowspan++;
              else break;
            }
          }
          html += `<td${c.colspan > 1 ? ` colspan="${c.colspan}"` : ''}${rowspan > 1 ? ` rowspan="${rowspan}"` : ''}${c.style ? ` style="${c.style}"` : ''}>${c.html || '<br>'}</td>`;
        });
        html += '</tr>';
      });
      html += '</tbody></table>';
      return html;
    }

    async function blocksHtml(container, inCell) {
      const saveOut = out.length;
      const saveStack = listStack;
      listStack = [];
      const local = [];
      for (const node of Array.from(container.children)) {
        const n = node.nodeName;
        if (n === 'w:p') {
          const p = await paragraphHtml(node);
          if (p.before) { closeLists(0); out.push('<div class="page-break"></div>'); }
          if (p.numId) {
            const fmt = (numFormats[p.numId] || {})[String(p.ilvl)] || 'bullet';
            const tag = fmt === 'bullet' || fmt === 'none' ? 'ul' : 'ol';
            const level = p.ilvl + 1;
            if (listStack.length > level) closeLists(level);
            if (listStack.length === level) {
              if (listStack[level - 1].tag !== tag) { closeLists(level - 1); }
              else out.push('</li>');
            }
            while (listStack.length < level) {
              const typeAttr = tag === 'ol' && /letter/i.test(fmt) ? (/upper/i.test(fmt) ? ' type="A"' : ' type="a"') : (tag === 'ol' && /roman/i.test(fmt) ? (/upper/i.test(fmt) ? ' type="I"' : ' type="i"') : '');
              out.push(`<${tag}${typeAttr}>`);
              listStack.push({ tag, numId: p.numId });
              if (listStack.length < level) out.push('<li>');
            }
            out.push(`<li${p.styleAttr}>${p.inner || '<br>'}`);
          } else {
            closeLists(0);
            const h = p.info.heading;
            let tag = h ? 'h' + h : (p.info.quote ? 'blockquote' : 'p');
            if (p.info.subtitle) tag = 'h2';
            out.push(`<${tag}${p.styleAttr}>${p.inner || '<br>'}</${tag}>`);
          }
          if (p.breakAfter) { closeLists(0); out.push('<div class="page-break"></div>'); }
        } else if (n === 'w:tbl') {
          closeLists(0);
          out.push(await tableHtml(node));
        } else if (n === 'w:sdt') {
          const c = X.kid(node, 'w:sdtContent');
          if (c) {
            closeLists(0);
            out.push(await blocksHtml(c, inCell));
          }
        } else if (n === 'w:customXml' || n === 'w:ins') {
          out.push(await blocksHtml(node, inCell));
        }
      }
      closeLists(0);
      const html = out.splice(saveOut).join('');
      listStack = saveStack;
      void local;
      return html;
    }

    const body = X.all(docXml, 'w:body')[0];
    const html = await blocksHtml(body, false);
    return { html: html.replace(/(<div class="page-break"><\/div>)+$/, ''), pageSize };
  };

  /* ======================================================================
     PDF: análisis de diseño (líneas, columnas, negritas, imágenes)
     ====================================================================== */
  Conv.analyzePdf = async function (bytes, opts) {
    await App.lib('pdfjs');
    const pdfjsLib = window.pdfjsLib;
    const doc = await pdfjsLib.getDocument({ data: bytes.slice ? bytes.slice() : bytes }).promise;
    const pages = [];
    const withImages = !opts || opts.images !== false;

    for (let n = 1; n <= doc.numPages; n++) {
      if (opts && opts.onProgress) opts.onProgress(n, doc.numPages);
      const page = await doc.getPage(n);
      const vp = page.getViewport({ scale: 1 });
      const tc = await page.getTextContent();
      let opList = null;
      try { opList = await page.getOperatorList(); } catch (_) { /* sin lista de operadores */ }

      const items = [];
      let chars = 0;
      for (const it of tc.items) {
        if (typeof it.str !== 'string') continue;
        const str = it.str.replace(/[\uf0b7\uf0a7\uf0d8\uf076\uf0fc\uf0a8\uf06e\uf0e0\uf0a1]/g, '•');
        const t = pdfjsLib.Util.transform(vp.transform, it.transform);
        if (!str.trim()) {
          // Los espacios explícitos sirven para separar palabras entre fragmentos
          if (str.length) items.push({ space: true, str: ' ', x: t[4], baseline: t[5], size: Math.max(4, Math.hypot(t[2], t[3])), width: Math.max(0, it.width) });
          continue;
        }
        if (Math.abs(t[1]) > Math.abs(t[0]) + 0.01) continue; // texto vertical
        const size = Math.max(4, Math.hypot(t[2], t[3]));
        let fontObj = null;
        try { fontObj = page.commonObjs.has(it.fontName) ? page.commonObjs.get(it.fontName) : null; } catch (_) { fontObj = null; }
        const fname = (fontObj && fontObj.name) || '';
        const style = tc.styles[it.fontName] || {};
        const bold = /bold|black|heavy|semibold|demibold|extrabold/i.test(fname) || !!(fontObj && fontObj.bold);
        const italic = /italic|oblique/i.test(fname) || !!(fontObj && fontObj.italic);
        const serif = /times|serif|georgia|garamond|cambria|caladea|book|palatino|minion|baskerville|didot|bodoni|century|constantia|tinos|roman|charter|cochin|perpetua|rockwell|bookman|schoolbook/i.test(fname) && !/sans/i.test(fname) || style.fontFamily === 'serif';
        const mono = /courier|mono|consol/i.test(fname) || style.fontFamily === 'monospace';
        const width = it.width * (vp.scale || 1);
        items.push({ str, x: t[4], baseline: t[5], size, width: width > 0 ? width : str.length * size * 0.5, bold, italic, serif, mono });
        chars += str.trim().length;
      }

      // Agrupar en líneas por línea base
      items.sort((a, b) => a.baseline - b.baseline || a.x - b.x);
      const lines = [];
      for (const it of items) {
        const last = lines[lines.length - 1];
        if (it.space) { if (last && Math.abs(last.baseline - it.baseline) <= Math.max(2, last.size * 0.45)) last.items.push(it); continue; }
        if (last && Math.abs(last.baseline - it.baseline) <= Math.max(2, Math.min(last.size, it.size) * 0.45)) {
          last.items.push(it);
          last.size = Math.max(last.size, it.size);
        } else {
          lines.push({ baseline: it.baseline, size: it.size, items: [it] });
        }
      }
      for (const ln of lines) {
        ln.items.sort((a, b) => a.x - b.x);
        ln.segments = [];
        let seg = null;
        let lastSize = ln.size;
        for (const it of ln.items) {
          if (it.space) {
            // Un "espacio" muy ancho separa columnas (típico en tablas)
            if (it.width > it.size * 1.2) { seg = null; continue; }
            if (seg) {
              const lr = seg.runs[seg.runs.length - 1];
              if (lr && !/\s$/.test(lr.text)) lr.text += ' ';
              seg.x1 = Math.max(seg.x1, it.x + it.width);
            }
            continue;
          }
          const gap = seg ? it.x - seg.x1 : 0;
          const refSize = Math.min(lastSize, it.size);
          lastSize = it.size;
          if (!seg || gap > Math.max(refSize * 1.6, 12)) {
            seg = { x: it.x, x1: it.x + it.width, runs: [], size: it.size };
            ln.segments.push(seg);
          } else if (gap > refSize * 0.18 && !/\s$/.test(seg.runs[seg.runs.length - 1].text) && !/^\s/.test(it.str)) {
            seg.runs[seg.runs.length - 1].text += ' ';
          }
          const lastRun = seg.runs[seg.runs.length - 1];
          if (lastRun && lastRun.bold === it.bold && lastRun.italic === it.italic) lastRun.text += it.str;
          else seg.runs.push({ text: it.str, bold: it.bold, italic: it.italic, serif: it.serif, mono: it.mono });
          seg.x1 = Math.max(seg.x1, it.x + it.width);
          seg.size = Math.max(seg.size, it.size);
        }
        ln.segments.forEach((s) => { s.text = s.runs.map((r) => r.text).join('').replace(/\s+/g, ' ').trim(); });
        ln.segments = ln.segments.filter((s) => s.text);
        // Una viñeta o número suelto ("•", "1.", "a)") pertenece al texto que le sigue
        for (let k = 0; k < ln.segments.length - 1; k++) {
          const sg = ln.segments[k];
          if (/^([•●▪■◦○‣∙·\-–*]|\d{1,3}[.)]|[a-zA-Z][.)])$/.test(sg.text)) {
            const nx = ln.segments[k + 1];
            nx.runs = sg.runs.concat([{ text: ' ', bold: false, italic: false }], nx.runs);
            nx.text = sg.text + ' ' + nx.text;
            nx.x = sg.x;
            ln.segments.splice(k, 1);
            k--;
          }
        }
        // Tamaño predominante (por cantidad de letras) para clasificar títulos
        const sizeHist = {};
        ln.items.forEach((it) => { if (!it.space) { const k = Math.round(it.size * 2) / 2; sizeHist[k] = (sizeHist[k] || 0) + it.str.length; } });
        ln.mainSize = parseFloat(Object.entries(sizeHist).sort((a, b) => b[1] - a[1])[0]?.[0] || ln.size);
        ln.x0 = ln.segments.length ? ln.segments[0].x : 0;
        ln.x1 = ln.segments.length ? ln.segments[ln.segments.length - 1].x1 : 0;
        ln.top = ln.baseline - ln.size * 0.82;
        ln.bottom = ln.baseline + ln.size * 0.22;
        ln.text = ln.segments.map((s) => s.text).join(' ');
      }

      // Imágenes de la página (con su posición)
      const images = [];
      if (withImages && opList) {
        try {
          await collectImages(page, vp, opList, images);
        } catch (err) {
          console.warn('No se pudieron extraer imágenes de la página', n, err);
        }
      }

      pages.push({
        number: n, width: vp.width, height: vp.height,
        lines: lines.filter((l) => l.segments.length), chars, images, page
      });
    }
    return { doc, pages };
  };

  async function collectImages(page, vp, opList, out) {
    const OPS = window.pdfjsLib.OPS;
    const mult = (m, n) => [
      m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1],
      m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
      m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]
    ];
    let ctm = [1, 0, 0, 1, 0, 0];
    const stack = [];
    const { fnArray, argsArray } = opList;
    for (let i = 0; i < fnArray.length; i++) {
      const fn = fnArray[i];
      const args = argsArray[i];
      if (fn === OPS.save) stack.push(ctm.slice());
      else if (fn === OPS.restore) ctm = stack.pop() || [1, 0, 0, 1, 0, 0];
      else if (fn === OPS.transform) ctm = mult(ctm, args);
      else if (fn === OPS.paintImageXObject || fn === OPS.paintInlineImageXObject || fn === OPS.paintImageXObjectRepeat) {
        if (out.length >= 30) break;
        let imgObj = null;
        if (fn === OPS.paintInlineImageXObject) imgObj = args[0];
        else {
          const id = args[0];
          imgObj = await new Promise((resolve) => {
            const getter = id.startsWith('g_') ? page.commonObjs : page.objs;
            try { getter.get(id, resolve); } catch (_) { resolve(null); }
            setTimeout(() => resolve(null), 1500);
          });
        }
        if (!imgObj) continue;
        // Rectángulo unidad transformado → coordenadas de la vista
        const m = mult(vp.transform, ctm);
        const xs = [m[4], m[0] + m[4], m[2] + m[4], m[0] + m[2] + m[4]];
        const ys = [m[5], m[1] + m[5], m[3] + m[5], m[1] + m[3] + m[5]];
        const x = Math.min(...xs), y = Math.min(...ys);
        const w = Math.max(...xs) - x, h = Math.max(...ys) - y;
        if (w < 14 || h < 14) continue;
        const dataUrl = imageObjToDataUrl(imgObj, m);
        if (dataUrl) out.push({ x, y, w, h, dataUrl });
      }
    }
  }

  function imageObjToDataUrl(img, m) {
    const w = img.width, h = img.height;
    if (!w || !h || w * h > 5000 * 5000) return null;
    const c = document.createElement('canvas');
    c.width = w; c.height = h;
    const ctx = c.getContext('2d');
    if (img.bitmap) {
      ctx.drawImage(img.bitmap, 0, 0);
    } else if (img.data) {
      const id = ctx.createImageData(w, h);
      const src = img.data;
      const dst = id.data;
      if (img.kind === 3 || src.length === w * h * 4) dst.set(src.subarray(0, dst.length));
      else if (img.kind === 2 || src.length === w * h * 3) {
        for (let i = 0, j = 0; j < dst.length; i += 3, j += 4) { dst[j] = src[i]; dst[j + 1] = src[i + 1]; dst[j + 2] = src[i + 2]; dst[j + 3] = 255; }
      } else if (img.kind === 1) {
        const rowBytes = (w + 7) >> 3;
        for (let y = 0; y < h; y++) {
          for (let x = 0; x < w; x++) {
            const bit = (src[y * rowBytes + (x >> 3)] >> (7 - (x & 7))) & 1;
            const v = bit ? 255 : 0;
            const j = (y * w + x) * 4;
            dst[j] = dst[j + 1] = dst[j + 2] = v; dst[j + 3] = 255;
          }
        }
      } else return null;
      ctx.putImageData(id, 0, 0);
    } else return null;
    // Las imágenes del PDF vienen invertidas verticalmente respecto de su matriz
    const flipY = m[3] > 0;
    const flipX = m[0] < 0;
    if (flipY || flipX) {
      const c2 = document.createElement('canvas');
      c2.width = w; c2.height = h;
      const k = c2.getContext('2d');
      k.translate(flipX ? w : 0, flipY ? h : 0);
      k.scale(flipX ? -1 : 1, flipY ? -1 : 1);
      k.drawImage(c, 0, 0);
      return c2.toDataURL(w * h > 400000 ? 'image/jpeg' : 'image/png', 0.88);
    }
    return c.toDataURL(w * h > 400000 ? 'image/jpeg' : 'image/png', 0.88);
  }

  Conv.renderPdfPage = async function (page, scale, type) {
    const vp = page.getViewport({ scale: scale || 1.5 });
    const c = document.createElement('canvas');
    c.width = Math.floor(vp.width);
    c.height = Math.floor(vp.height);
    const ctx = c.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, c.width, c.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    return { canvas: c, dataUrl: c.toDataURL(type || 'image/jpeg', 0.9), width: vp.width, height: vp.height };
  };

  /* -------------------- PDF → HTML (para Word) ------------------------- */
  function dominantSize(pages) {
    const hist = {};
    pages.forEach((p) => p.lines.forEach((l) => l.segments.forEach((s) => {
      const k = Math.round(s.size * 2) / 2;
      hist[k] = (hist[k] || 0) + s.text.length;
    })));
    let best = 11, bc = 0;
    Object.entries(hist).forEach(([k, c]) => { if (c > bc) { bc = c; best = parseFloat(k); } });
    return best;
  }

  function runsToHtml(runs) {
    let html = '';
    runs.forEach((r) => {
      let t = App.escapeHtml(r.text);
      if (r.bold) t = `<strong>${t}</strong>`;
      if (r.italic) t = `<em>${t}</em>`;
      html += t;
    });
    return html.replace(/\s+/g, ' ');
  }

  function detectTables(lines) {
    // Devuelve bloques: {type:'line', line} o {type:'table', rows}
    const blocks = [];
    let i = 0;
    while (i < lines.length) {
      const ln = lines[i];
      if (ln.segments.length >= 2) {
        const group = [ln];
        let j = i + 1;
        while (j < lines.length) {
          const nx = lines[j];
          const prev = group[group.length - 1];
          const gap = nx.top - prev.bottom;
          if (gap > Math.max(prev.size, nx.size) * 2.2) break;
          if (nx.segments.length >= 2) { group.push(nx); j++; continue; }
          // Línea de una sola celda dentro de la tabla (texto que continúa)
          if (j + 1 < lines.length && lines[j + 1].segments.length >= 2 && gap < prev.size * 1.2) { group.push(nx); j++; continue; }
          break;
        }
        const multi = group.filter((g) => g.segments.length >= 2).length;
        if (multi >= 2) {
          blocks.push({ type: 'table', rows: buildGrid(group) });
          i = j;
          continue;
        }
      }
      blocks.push({ type: 'line', line: ln });
      i++;
    }
    return blocks;
  }

  function buildGrid(lines) {
    const xs = [];
    lines.forEach((l) => l.segments.forEach((s) => xs.push(s.x)));
    xs.sort((a, b) => a - b);
    const cols = [];
    xs.forEach((x) => {
      const last = cols[cols.length - 1];
      if (last != null && x - last.max < 14) { last.max = x; last.n++; } else cols.push({ min: x, max: x, n: 1 });
    });
    const starts = cols.map((c) => c.min);
    return lines.map((l) => {
      const row = new Array(starts.length).fill(null);
      l.segments.forEach((s) => {
        let idx = 0;
        for (let k = 0; k < starts.length; k++) if (s.x >= starts[k] - 6) idx = k;
        row[idx] = row[idx] ? { text: row[idx].text + ' ' + s.text, runs: row[idx].runs.concat([{ text: ' ' }], s.runs) } : { text: s.text, runs: s.runs };
      });
      return row;
    });
  }

  Conv.pdfToHtml = async function (bytes, opts) {
    const analysis = await Conv.analyzePdf(bytes, opts);
    const { pages } = analysis;
    const body = dominantSize(pages);
    const parts = [];

    for (const pg of pages) {
      if (opts && opts.onProgress) opts.onProgress(pg.number, pages.length, 'html');
      // Página escaneada (sin texto): se inserta como imagen
      if (pg.chars < 15) {
        const r = await Conv.renderPdfPage(pg.page, 1.6);
        const wPx = Math.min(640, Math.round(pg.width * 96 / 72));
        parts.push(`<p style="text-align:center"><img src="${r.dataUrl}" width="${wPx}" alt="Página ${pg.number}"></p>`);
        if (pg.number < pages.length) parts.push('<div class="page-break"></div>');
        continue;
      }

      const left = Math.min(...pg.lines.map((l) => l.x0));
      const right = Math.max(...pg.lines.map((l) => l.x1));
      const blocks = detectTables(pg.lines);
      const imgs = pg.images
        .filter((im) => !(im.w > pg.width * 0.85 && im.h > pg.height * 0.85)) // fondos de página
        .map((im) => ({ ...im, used: false }));

      const flushImagesAbove = (y) => {
        imgs.filter((im) => !im.used && im.y < y).forEach((im) => {
          im.used = true;
          const wPx = Math.round(Math.min(640, im.w * 96 / 72));
          const center = Math.abs((im.x + im.w / 2) - pg.width / 2) < pg.width * 0.12;
          parts.push(`<p${center ? ' style="text-align:center"' : ''}><img src="${im.dataUrl}" width="${wPx}" alt=""></p>`);
        });
      };

      let para = null; // {tag, html, lastLine, align, list}
      let list = null; // {tag, items:[]}
      const flushPara = () => {
        if (!para) return;
        const st = para.align ? ` style="text-align:${para.align}"` : '';
        parts.push(`<${para.tag}${st}>${para.html.trim()}</${para.tag}>`);
        para = null;
      };
      const flushList = () => {
        if (!list) return;
        parts.push(`<${list.tag}>${list.items.map((t) => `<li>${t}</li>`).join('')}</${list.tag}>`);
        list = null;
      };

      for (const b of blocks) {
        if (b.type === 'table') {
          flushPara(); flushList();
          flushImagesAbove(b.rows.length ? 1e9 : 0);
          const html = '<table><tbody>' + b.rows.map((row) => '<tr>' + row.map((c) => `<td>${c ? runsToHtml(c.runs) : ''}</td>`).join('') + '</tr>').join('') + '</tbody></table>';
          parts.push(html);
          continue;
        }
        const ln = b.line;
        flushImagesAbove(ln.top);
        const runs = [].concat(...ln.segments.map((s, k) => (k ? [{ text: '  ' }] : []).concat(s.runs)));
        const text = ln.text;
        const ratio = (ln.mainSize || ln.size) / body;
        const allBold = runs.filter((r) => r.text.trim()).every((r) => r.bold);
        let tag = 'p';
        if (ratio >= 1.75) tag = 'h1';
        else if (ratio >= 1.38) tag = 'h2';
        else if (ratio >= 1.15 && text.length < 120) tag = 'h3';
        else if (allBold && text.length < 70 && !/[.,;:]$/.test(text)) tag = 'h4';

        const mid = (ln.x0 + ln.x1) / 2;
        const centered = Math.abs(mid - (left + right) / 2) < 12 && ln.x0 > left + 24 && (ln.x1 - ln.x0) < (right - left) * 0.8;
        const rightAligned = !centered && Math.abs(ln.x1 - right) < 6 && ln.x0 > left + (right - left) * 0.45;
        const align = centered ? 'center' : (rightAligned ? 'right' : null);

        const bullet = text.match(/^(?:[•●▪■◦○‣∙·\-–*]\s+|[\uf0b7\uf0a7\uf0d8\uf076\uf0fc\uf0a8\uf06e\uf0e0]\s*)/);
        const numbered = text.match(/^(\d{1,3}|[a-zA-Z])[.)]\s+/);
        if ((bullet || numbered) && tag === 'p') {
          flushPara();
          const ltag = bullet ? 'ul' : 'ol';
          if (!list || list.tag !== ltag) { flushList(); list = { tag: ltag, items: [], lastLine: null }; }
          const cut = (bullet || numbered)[0].length;
          let h = runsToHtml(runs);
          // Quita el marcador del primer run
          const plain = App.escapeHtml(text.slice(0, cut)).trim();
          h = h.replace(new RegExp('^(<[^>]+>)*' + plain.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\s*'), '$1');
          list.items.push(h);
          list.lastLine = ln;
          continue;
        }
        // Continuación de un ítem de lista (línea con sangría)
        if (list && list.lastLine && tag === 'p' && ln.x0 > list.lastLine.x0 + 4 && ln.top - list.lastLine.bottom < ln.size * 0.8) {
          list.items[list.items.length - 1] += ' ' + runsToHtml(runs);
          list.lastLine = ln;
          continue;
        }
        flushList();

        if (para && para.tag === tag && tag === 'p' && para.lastLine) {
          const prev = para.lastLine;
          const gap = ln.top - prev.bottom;
          const sameSize = Math.abs(prev.size - ln.size) < 1.2;
          const prevEndedShort = prev.x1 < right - body * 5;
          const indentJump = ln.x0 - prev.x0 > body * 1.6;
          if (gap < body * 0.75 && sameSize && !prevEndedShort && !indentJump && (para.align || null) === (align || null || para.align)) {
            const prevText = para.html;
            if (/-$/.test(prevText.replace(/<[^>]+>/g, '')) && /^[a-záéíóúñ]/.test(text)) {
              para.html = prevText.replace(/-(<\/[^>]+>)*$/, '$1') + runsToHtml(runs);
            } else {
              para.html += ' ' + runsToHtml(runs);
            }
            para.lastLine = ln;
            continue;
          }
        }
        flushPara();
        para = { tag, html: runsToHtml(runs), lastLine: ln, align };
        if (tag !== 'p') flushPara();
      }
      flushPara();
      flushList();
      flushImagesAbove(1e9);
      if (pg.number < pages.length) parts.push('<div class="page-break"></div>');
    }
    analysis.doc.destroy();
    return parts.join('\n');
  };

  /* -------------------- PDF → hojas (para Excel) ----------------------- */
  Conv.parseNumber = function (txt) {
    const t = String(txt).trim();
    if (!t) return null;
    let m;
    if (/^-?\d+$/.test(t)) return parseInt(t, 10);
    if ((m = t.match(/^(-?)\$?\s?(\d{1,3}(?:\.\d{3})+)(?:,(\d+))?$/))) return parseFloat(m[1] + m[2].replace(/\./g, '') + (m[3] ? '.' + m[3] : ''));
    if ((m = t.match(/^(-?)\$?\s?(\d+),(\d+)$/))) return parseFloat(m[1] + m[2] + '.' + m[3]);
    if ((m = t.match(/^(-?)\$?\s?(\d{1,3}(?:,\d{3})+)(?:\.(\d+))?$/))) return parseFloat(m[1] + m[2].replace(/,/g, '') + (m[3] ? '.' + m[3] : ''));
    if ((m = t.match(/^(-?)\$\s?(\d+(?:\.\d+)?)$/))) return parseFloat(m[1] + m[2]);
    if (/^-?\d+\.\d+$/.test(t)) return parseFloat(t);
    return null;
  };

  Conv.pdfToSheets = async function (bytes, opts) {
    const { pages, doc } = await Conv.analyzePdf(bytes, Object.assign({}, opts, { images: false }));
    const sheets = pages.map((pg) => {
      const xs = [];
      const multi = pg.lines.filter((l) => l.segments.length >= 2);
      (multi.length ? multi : pg.lines).forEach((l) => l.segments.forEach((s) => xs.push(s.x)));
      if (multi.length) xs.push(Math.min(...pg.lines.map((l) => l.x0)));
      xs.sort((a, b) => a - b);
      const cols = [];
      xs.forEach((x) => {
        const last = cols[cols.length - 1];
        if (last && x - last.max < 12) last.max = x; else cols.push({ min: x, max: x });
      });
      if (!multi.length) cols.splice(1);
      const starts = cols.map((c) => c.min);
      const rows = pg.lines.map((l) => {
        const row = new Array(Math.max(1, starts.length)).fill(null);
        const single = l.segments.length < 2;
        l.segments.forEach((s) => {
          let idx = 0;
          if (!single) for (let k = 0; k < starts.length; k++) if (s.x >= starts[k] - 6) idx = k;
          const prevTxt = row[idx] ? row[idx].v + ' ' : '';
          const txt = prevTxt + s.text;
          const num = Conv.parseNumber(txt);
          const bold = s.runs.every((r) => !r.text.trim() || r.bold);
          row[idx] = { v: num != null ? num : txt, s: bold ? { b: true } : null };
        });
        return row;
      });
      const colWidths = starts.map((x, i) => {
        const next = starts[i + 1] != null ? starts[i + 1] : pg.width - 20;
        return Math.max(60, Math.min(320, Math.round((next - x) * 1.25)));
      });
      return { name: 'Página ' + pg.number, rows, colWidths, merges: [] };
    });
    doc.destroy();
    return sheets;
  };

  /* -------------------- PDF → presentación ----------------------------- */
  Conv.pdfToDeck = async function (bytes, mode, opts) {
    await App.lib('pdfjs');
    if (mode === 'editable') {
      const { pages, doc } = await Conv.analyzePdf(bytes, opts);
      const first = pages[0];
      const W = 13.333;
      const H = first ? +(W * first.height / first.width).toFixed(3) : 7.5;
      const slides = [];
      for (const pg of pages) {
        const k = W / pg.width; // pulgadas por punto
        const elements = [];
        pg.images.forEach((im) => {
          elements.push({ id: App.uid('el'), type: 'image', x: im.x * k, y: im.y * k, w: im.w * k, h: im.h * k, src: im.dataUrl });
        });
        // Agrupa líneas cercanas en cuadros de texto
        let box = null;
        const flush = () => { if (box) { elements.push(box); box = null; } };
        pg.lines.forEach((ln) => {
          const pt = +(ln.size * (W * 72 / pg.width)).toFixed(1);
          const bold = ln.segments.every((s) => s.runs.every((r) => !r.text.trim() || r.bold));
          if (box && Math.abs(box._size - ln.size) < 1 && ln.top - box._bottom < ln.size * 0.9 && Math.abs(ln.x0 - box._x0) < 20) {
            box.text += '\n' + ln.text;
            box._bottom = ln.bottom;
            box.h = (ln.bottom - box._top) * k + 0.1;
            box.w = Math.max(box.w, (ln.x1 - box._x0) * k + 0.2);
            return;
          }
          flush();
          box = {
            id: App.uid('el'), type: 'text', x: ln.x0 * k - 0.05, y: ln.top * k - 0.05, w: (ln.x1 - ln.x0) * k + 0.25, h: (ln.bottom - ln.top) * k + 0.1,
            text: ln.text, style: { size: pt, color: '#111111', bold, italic: false, align: 'left', valign: 'top' },
            _size: ln.size, _top: ln.top, _bottom: ln.bottom, _x0: ln.x0
          };
        });
        flush();
        elements.forEach((e) => { delete e._size; delete e._top; delete e._bottom; delete e._x0; });
        slides.push({ id: App.uid('s'), bg: '#ffffff', elements, notes: '' });
      }
      doc.destroy();
      return { width: W, height: H, slides };
    }
    // Modo fiel: cada página como imagen
    const pdfjsLib = window.pdfjsLib;
    const doc = await pdfjsLib.getDocument({ data: bytes.slice() }).promise;
    const slides = [];
    let W = 13.333, H = 7.5;
    for (let n = 1; n <= doc.numPages; n++) {
      if (opts && opts.onProgress) opts.onProgress(n, doc.numPages);
      const page = await doc.getPage(n);
      const vp1 = page.getViewport({ scale: 1 });
      if (n === 1) { H = +(W * vp1.height / vp1.width).toFixed(3); }
      const r = await Conv.renderPdfPage(page, 2);
      const tc = await page.getTextContent();
      const notes = tc.items.map((i) => i.str).join(' ').replace(/\s+/g, ' ').trim();
      slides.push({ id: App.uid('s'), bg: '#ffffff', notes, elements: [{ id: App.uid('el'), type: 'image', x: 0, y: 0, w: W, h: H, src: r.dataUrl, locked: true }] });
    }
    doc.destroy();
    return { width: W, height: H, slides };
  };

  /* ======================================================================
     XLSX / CSV / ODS → hojas
     ====================================================================== */
  function argbToHex(c) {
    if (!c) return null;
    if (c.argb && /^[0-9a-f]{8}$/i.test(c.argb)) return '#' + c.argb.slice(2).toLowerCase();
    if (c.theme != null) {
      const themeColors = ['#ffffff', '#000000', '#e7e6e6', '#44546a', '#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'];
      return themeColors[c.theme] || null;
    }
    return null;
  }

  function fmtDate(d) {
    if (!(d instanceof Date) || isNaN(d)) return '';
    const p = (n) => String(n).padStart(2, '0');
    const hasTime = d.getUTCHours() || d.getUTCMinutes();
    return `${p(d.getUTCDate())}-${p(d.getUTCMonth() + 1)}-${d.getUTCFullYear()}` + (hasTime ? ` ${p(d.getUTCHours())}:${p(d.getUTCMinutes())}` : '');
  }

  Conv.xlsxToSheets = async function (arrayBuffer, fileName) {
    const ext = (fileName || '').toLowerCase().split('.').pop();
    if (ext !== 'xlsx' && ext !== 'xlsm') return Conv.otherSheetToSheets(arrayBuffer, fileName);
    await App.lib('exceljs');
    const wb = new window.ExcelJS.Workbook();
    try {
      await wb.xlsx.load(arrayBuffer);
    } catch (err) {
      console.warn('ExcelJS no pudo leer, se intenta con SheetJS', err);
      return Conv.otherSheetToSheets(arrayBuffer, fileName);
    }
    const sheets = [];
    wb.eachSheet((ws) => {
      if (ws.state && ws.state !== 'visible') return;
      const maxRow = Math.min(ws.rowCount || 0, 5000);
      const maxCol = Math.min(ws.columnCount || 0, 200);
      const rows = [];
      for (let r = 1; r <= maxRow; r++) {
        const row = ws.getRow(r);
        const arr = [];
        for (let c = 1; c <= maxCol; c++) {
          const cell = row.getCell(c);
          if (cell.isMerged && cell.master && cell.master !== cell) { arr.push(null); continue; }
          let v = cell.value;
          let f = null;
          if (v && typeof v === 'object' && !(v instanceof Date)) {
            if (v.formula || v.sharedFormula) {
              f = v.formula || (cell.formula || null);
              v = v.result !== undefined ? v.result : null;
              if (v && typeof v === 'object' && v.error) v = v.error;
            } else if (v.richText) v = v.richText.map((t) => t.text).join('');
            else if (v.text !== undefined) v = typeof v.text === 'object' && v.text.richText ? v.text.richText.map((t) => t.text).join('') : v.text;
            else if (v.error) v = v.error;
            else v = String(v);
          }
          if (v instanceof Date) v = fmtDate(v);
          const s = {};
          const font = cell.font || {};
          if (font.bold) s.b = true;
          if (font.italic) s.i = true;
          if (font.underline) s.u = true;
          if (font.size && font.size !== 11) s.size = font.size;
          const fc = argbToHex(font.color);
          if (fc && fc !== '#000000') s.color = fc;
          const fill = cell.fill;
          if (fill && fill.type === 'pattern' && fill.pattern === 'solid') {
            const bg = argbToHex(fill.fgColor);
            if (bg && bg !== '#ffffff') s.bg = bg;
          }
          const al = cell.alignment && cell.alignment.horizontal;
          if (al && ['left', 'center', 'right'].includes(al)) s.align = al;
          if (cell.numFmt && /%/.test(cell.numFmt)) s.fmt = 'percent';
          else if (cell.numFmt && /\$|€|CLP/.test(cell.numFmt)) s.fmt = 'money';
          const has = v != null && v !== '' || f;
          arr.push(has || Object.keys(s).length ? { v: v == null ? '' : v, f, s: Object.keys(s).length ? s : null } : null);
        }
        rows.push(arr);
      }
      // Quita filas vacías del final
      while (rows.length && rows[rows.length - 1].every((c) => !c || (c.v === '' && !c.f))) rows.pop();
      const colWidths = [];
      for (let c = 1; c <= maxCol; c++) {
        const w = ws.getColumn(c).width;
        colWidths.push(w ? Math.round(w * 7.2 + 8) : 90);
      }
      const merges = [];
      const mlist = (ws.model && ws.model.merges) || [];
      mlist.forEach((ref) => {
        const m = ref.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
        if (!m) return;
        const c1 = colIndex(m[1]), r1 = parseInt(m[2], 10) - 1, c2 = colIndex(m[3]), r2 = parseInt(m[4], 10) - 1;
        merges.push({ r: r1, c: c1, rs: r2 - r1 + 1, cs: c2 - c1 + 1 });
      });
      sheets.push({ name: ws.name, rows, colWidths, merges });
    });
    if (!sheets.length) sheets.push({ name: 'Hoja1', rows: [], colWidths: [], merges: [] });
    return sheets;
  };

  function colIndex(letters) {
    let n = 0;
    for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }
  Conv.colIndex = colIndex;
  Conv.colName = function (i) {
    let s = '';
    i += 1;
    while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
    return s;
  };

  Conv.otherSheetToSheets = async function (arrayBuffer, fileName) {
    await App.lib('xlsx');
    const XLSX = window.XLSX;
    const ext = (fileName || '').toLowerCase().split('.').pop();
    let wb;
    if (ext === 'csv' || ext === 'tsv') {
      let text = new TextDecoder('utf-8').decode(arrayBuffer);
      if (text.includes('�')) text = new TextDecoder('windows-1252').decode(arrayBuffer);
      const firstLine = text.split(/\r?\n/)[0] || '';
      const fs = ext === 'tsv' ? '\t' : ((firstLine.match(/;/g) || []).length > (firstLine.match(/,/g) || []).length ? ';' : ',');
      wb = XLSX.read(text, { type: 'string', FS: fs, raw: false });
    } else {
      wb = XLSX.read(new Uint8Array(arrayBuffer), { type: 'array', cellFormula: true });
    }
    return wb.SheetNames.map((name) => {
      const ws = wb.Sheets[name];
      const ref = ws['!ref'];
      const rows = [];
      if (ref) {
        const range = XLSX.utils.decode_range(ref);
        for (let r = range.s.r; r <= Math.min(range.e.r, 5000); r++) {
          const row = [];
          for (let c = range.s.c; c <= Math.min(range.e.c, 200); c++) {
            const cell = ws[XLSX.utils.encode_cell({ r, c })];
            if (!cell) { row.push(null); continue; }
            let v = cell.v;
            if (cell.t === 'd' && v instanceof Date) v = fmtDate(v);
            if (typeof v === 'string' && (ext === 'csv' || ext === 'tsv')) {
              const n = Conv.parseNumber(v);
              if (n != null && /^[-$\d.,\s]+$/.test(v)) v = n;
            }
            row.push({ v: v == null ? '' : v, f: cell.f || null, s: null });
          }
          rows.push(row);
        }
      }
      const colWidths = (ws['!cols'] || []).map((c) => (c && c.wpx) ? c.wpx : 90);
      const merges = (ws['!merges'] || []).map((m) => ({ r: m.s.r, c: m.s.c, rs: m.e.r - m.s.r + 1, cs: m.e.c - m.s.c + 1 }));
      return { name, rows, colWidths, merges };
    });
  };

  /* ======================================================================
     PPTX → presentación (lector propio)
     ====================================================================== */
  Conv.pptxToDeck = async function (arrayBuffer) {
    await App.lib('jszip');
    const zip = await window.JSZip.loadAsync(arrayBuffer);
    const presFile = zip.file('ppt/presentation.xml');
    if (!presFile) throw App.userError('El archivo no parece ser una presentación de PowerPoint válida.');
    const pres = X.parse(await presFile.async('text'));
    const presRels = relsMap(await zip.file('ppt/_rels/presentation.xml.rels').async('text'));
    const sldSz = X.all(pres, 'p:sldSz')[0];
    const EMU = 914400;
    const W = sldSz ? parseInt(sldSz.getAttribute('cx'), 10) / EMU : 13.333;
    const H = sldSz ? parseInt(sldSz.getAttribute('cy'), 10) / EMU : 7.5;

    // Colores del tema
    const theme = {};
    const themeRel = Object.values(presRels).find((r) => /theme/.test(r.type));
    const themePath = themeRel ? resolvePath('ppt/presentation.xml', themeRel.target) : 'ppt/theme/theme1.xml';
    if (zip.file(themePath)) {
      const th = X.parse(await zip.file(themePath).async('text'));
      const scheme = X.all(th, 'a:clrScheme')[0];
      if (scheme) {
        X.kids(scheme).forEach((c) => {
          const key = c.nodeName.replace('a:', '');
          const srgb = X.kid(c, 'a:srgbClr');
          const sys = X.kid(c, 'a:sysClr');
          theme[key] = srgb ? '#' + srgb.getAttribute('val') : (sys ? '#' + (sys.getAttribute('lastClr') || '000000') : null);
        });
      }
    }
    const schemeMap = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' };

    function colorFrom(el) {
      if (!el) return null;
      const s = X.kid(el, 'a:srgbClr');
      if (s) return applyLum('#' + s.getAttribute('val').toLowerCase(), s);
      const sc = X.kid(el, 'a:schemeClr');
      if (sc) {
        const key = schemeMap[sc.getAttribute('val')] || sc.getAttribute('val');
        return theme[key] ? applyLum(theme[key].toLowerCase(), sc) : null;
      }
      const sys = X.kid(el, 'a:sysClr');
      if (sys) return '#' + (sys.getAttribute('lastClr') || '000000').toLowerCase();
      const pr = X.kid(el, 'a:prstClr');
      if (pr) return ({ black: '#000000', white: '#ffffff', red: '#ff0000', blue: '#0000ff', green: '#008000' })[pr.getAttribute('val')] || null;
      return null;
    }
    function applyLum(hex, el) {
      const mod = X.kid(el, 'a:lumMod');
      const off = X.kid(el, 'a:lumOff');
      if (!mod && !off) return hex;
      const m = mod ? parseInt(mod.getAttribute('val'), 10) / 100000 : 1;
      const o = off ? parseInt(off.getAttribute('val'), 10) / 100000 : 0;
      const rgb = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
      const out = rgb.map((c) => Math.round(Math.min(1, Math.max(0, c * m + o)) * 255));
      return '#' + out.map((v) => v.toString(16).padStart(2, '0')).join('');
    }

    function xfrmOf(spPr) {
      const xf = spPr ? (X.kid(spPr, 'a:xfrm') || X.kid(spPr, 'p:xfrm')) : null;
      if (!xf) return null;
      const off = X.kid(xf, 'a:off');
      const ext = X.kid(xf, 'a:ext');
      if (!off || !ext) return null;
      return {
        x: parseInt(off.getAttribute('x'), 10) / EMU, y: parseInt(off.getAttribute('y'), 10) / EMU,
        w: parseInt(ext.getAttribute('cx'), 10) / EMU, h: parseInt(ext.getAttribute('cy'), 10) / EMU,
        rot: xf.getAttribute('rot') ? parseInt(xf.getAttribute('rot'), 10) / 60000 : 0
      };
    }

    async function placeholderMap(path) {
      const map = {};
      if (!zip.file(path)) return map;
      const doc = X.parse(await zip.file(path).async('text'));
      X.all(doc, 'p:sp').forEach((sp) => {
        const ph = X.all(sp, 'p:ph')[0];
        if (!ph) return;
        const xf = xfrmOf(X.kid(sp, 'p:spPr'));
        const type = ph.getAttribute('type') || 'body';
        const idx = ph.getAttribute('idx');
        const lvl1 = X.all(sp, 'a:lvl1pPr')[0];
        const defRPr = lvl1 ? X.kid(lvl1, 'a:defRPr') : null;
        const size = defRPr && defRPr.getAttribute('sz') ? parseInt(defRPr.getAttribute('sz'), 10) / 100 : null;
        const entry = { xf, size, algn: lvl1 ? lvl1.getAttribute('algn') : null };
        if (idx != null) map['idx:' + idx] = entry;
        if (!map['type:' + type]) map['type:' + type] = entry;
      });
      return map;
    }

    const slides = [];
    const sldIds = X.all(pres, 'p:sldId');
    for (const sid of sldIds) {
      const rel = presRels[sid.getAttribute('r:id')];
      if (!rel) continue;
      const slidePath = resolvePath('ppt/presentation.xml', rel.target);
      if (!zip.file(slidePath)) continue;
      const sDoc = X.parse(await zip.file(slidePath).async('text'));
      const relPath = slidePath.replace(/slides\/(slide\d+\.xml)$/, 'slides/_rels/$1.rels');
      const sRels = relsMap(zip.file(relPath) ? await zip.file(relPath).async('text') : '');
      const layoutRel = Object.values(sRels).find((r) => /slideLayout/.test(r.type));
      const layoutPath = layoutRel ? resolvePath(slidePath, layoutRel.target) : null;
      const layoutPh = layoutPath ? await placeholderMap(layoutPath) : {};
      let masterPh = {};
      let masterBg = null;
      let masterSizes = {};
      if (layoutPath) {
        const lrPath = layoutPath.replace(/slideLayouts\/(slideLayout\d+\.xml)$/, 'slideLayouts/_rels/$1.rels');
        const lRels = relsMap(zip.file(lrPath) ? await zip.file(lrPath).async('text') : '');
        const masterRel = Object.values(lRels).find((r) => /slideMaster/.test(r.type));
        if (masterRel) {
          const mPath = resolvePath(layoutPath, masterRel.target);
          masterPh = await placeholderMap(mPath);
          if (zip.file(mPath)) {
            const mDoc = X.parse(await zip.file(mPath).async('text'));
            const bgPr = X.all(mDoc, 'p:bgPr')[0];
            if (bgPr) masterBg = colorFrom(X.kid(bgPr, 'a:solidFill'));
            const styleSize = (tag) => {
              const st = X.all(mDoc, tag)[0];
              const l1 = st && X.all(st, 'a:lvl1pPr')[0];
              const r = l1 && X.kid(l1, 'a:defRPr');
              return r && r.getAttribute('sz') ? parseInt(r.getAttribute('sz'), 10) / 100 : null;
            };
            masterSizes = { title: styleSize('p:titleStyle'), body: styleSize('p:bodyStyle') };
          }
        }
      }

      // Fondo
      let bg = '#ffffff';
      const bgPr = X.all(sDoc, 'p:bgPr')[0];
      const fillBg = bgPr ? colorFrom(X.kid(bgPr, 'a:solidFill')) : null;
      if (fillBg) bg = fillBg; else if (masterBg) bg = masterBg;
      let bgImage = null;
      const bgBlip = bgPr ? X.all(bgPr, 'a:blip')[0] : null;
      if (bgBlip && sRels[bgBlip.getAttribute('r:embed')]) {
        bgImage = await zipImage(zip, resolvePath(slidePath, sRels[bgBlip.getAttribute('r:embed')].target));
      }

      const elements = [];
      if (bgImage) elements.push({ id: App.uid('el'), type: 'image', x: 0, y: 0, w: W, h: H, src: bgImage });

      async function walk(tree, offset) {
        for (const node of X.kids(tree)) {
          const n = node.nodeName;
          if (n === 'p:sp') await shape(node, offset);
          else if (n === 'p:pic') await picture(node, offset);
          else if (n === 'p:graphicFrame') graphicFrame(node, offset);
          else if (n === 'p:cxnSp') connector(node, offset);
          else if (n === 'p:grpSp') {
            const gpr = X.kid(node, 'p:grpSpPr');
            const xf = gpr ? X.kid(gpr, 'a:xfrm') : null;
            let off2 = offset;
            if (xf) {
              const o = X.kid(xf, 'a:off'), e = X.kid(xf, 'a:ext'), co = X.kid(xf, 'a:chOff'), ce = X.kid(xf, 'a:chExt');
              if (o && e && co && ce) {
                const sx = (parseInt(e.getAttribute('cx'), 10) || 1) / (parseInt(ce.getAttribute('cx'), 10) || 1);
                const sy = (parseInt(e.getAttribute('cy'), 10) || 1) / (parseInt(ce.getAttribute('cy'), 10) || 1);
                off2 = {
                  dx: offset.dx + offset.sx * (parseInt(o.getAttribute('x'), 10) / EMU - parseInt(co.getAttribute('x'), 10) / EMU * sx),
                  dy: offset.dy + offset.sy * (parseInt(o.getAttribute('y'), 10) / EMU - parseInt(co.getAttribute('y'), 10) / EMU * sy),
                  sx: offset.sx * sx, sy: offset.sy * sy
                };
              }
            }
            await walk(node, off2);
          } else if (n === 'mc:AlternateContent') {
            const ch = X.kid(node, 'mc:Choice') || X.kid(node, 'mc:Fallback');
            if (ch) await walk(ch, offset);
          }
        }
      }
      const place = (xf, o) => ({ x: o.dx + xf.x * o.sx, y: o.dy + xf.y * o.sy, w: xf.w * o.sx, h: xf.h * o.sy });

      async function shape(sp, o) {
        const spPr = X.kid(sp, 'p:spPr');
        const nv = X.kid(sp, 'p:nvSpPr');
        const ph = nv ? X.all(nv, 'p:ph')[0] : null;
        let xf = xfrmOf(spPr);
        let phDef = null;
        if (ph) {
          const type = ph.getAttribute('type') || 'body';
          const idx = ph.getAttribute('idx');
          // Candidatos en orden: diseño (por índice y tipo) y luego patrón; se toma el primero con posición
          const cands = [
            idx != null ? layoutPh['idx:' + idx] : null, layoutPh['type:' + type],
            idx != null ? masterPh['idx:' + idx] : null, masterPh['type:' + type],
            type === 'ctrTitle' ? layoutPh['type:title'] : null, type === 'ctrTitle' ? masterPh['type:title'] : null,
            type === 'subTitle' || type === 'obj' ? layoutPh['type:body'] : null, type === 'subTitle' || type === 'obj' ? masterPh['type:body'] : null,
            !ph.getAttribute('type') ? masterPh['type:body'] : null
          ].filter(Boolean);
          const withXf = cands.find((c) => c.xf);
          phDef = withXf ? Object.assign({}, withXf, { size: (cands.find((c) => c.size) || {}).size || null, algn: (cands.find((c) => c.algn) || {}).algn || null }) : (cands[0] || null);
          if (!xf && phDef) xf = phDef.xf;
          if (['sldNum', 'dt', 'ftr'].includes(type)) return; // pie, fecha y número se omiten
        }
        if (!xf) return;
        const geom = spPr ? X.kid(spPr, 'a:prstGeom') : null;
        const prst = geom ? geom.getAttribute('prst') : 'rect';
        const fill = spPr && X.kid(spPr, 'a:noFill') ? null : (spPr ? colorFrom(X.kid(spPr, 'a:solidFill')) : null);
        const ln = spPr ? X.kid(spPr, 'a:ln') : null;
        const lineColor = ln && !X.kid(ln, 'a:noFill') ? colorFrom(X.kid(ln, 'a:solidFill')) : null;
        const lineW = ln && ln.getAttribute('w') ? parseInt(ln.getAttribute('w'), 10) / 12700 : 1;
        const pos = place(xf, o);

        // Texto
        const txBody = X.kid(sp, 'p:txBody');
        let text = '';
        const style = { size: 18, color: '#000000', bold: false, italic: false, underline: false, align: 'left', valign: 'top', font: null };
        const isTitlePh = ph && /title|ctrTitle/i.test(ph.getAttribute('type') || '');
        if (phDef && phDef.size) style.size = phDef.size;
        else if (isTitlePh) style.size = masterSizes.title || 40;
        else if (ph) style.size = masterSizes.body || 24;
        if (ph && /ctrTitle|subTitle/.test(ph.getAttribute('type') || '')) style.align = 'center';
        if (phDef && phDef.algn) style.align = ({ ctr: 'center', r: 'right', just: 'justify' })[phDef.algn] || style.align;
        if (txBody) {
          const bodyPr = X.kid(txBody, 'a:bodyPr');
          const anchor = bodyPr && bodyPr.getAttribute('anchor');
          if (anchor === 'ctr') style.valign = 'middle';
          else if (anchor === 'b') style.valign = 'bottom';
          else if (ph && /title|ctrTitle/i.test(ph.getAttribute('type') || '')) style.valign = 'middle';
          let firstRunDone = false;
          const paras = [];
          X.kids(txBody, 'a:p').forEach((p) => {
            const pPr = X.kid(p, 'a:pPr');
            if (pPr && pPr.getAttribute('algn') && !paras.length) style.align = ({ ctr: 'center', r: 'right', just: 'justify', l: 'left' })[pPr.getAttribute('algn')] || style.align;
            const bullet = pPr && X.kid(pPr, 'a:buChar') ? (X.kid(pPr, 'a:buChar').getAttribute('char') || '•') : null;
            const isBodyPh = ph && (!ph.getAttribute('type') || ph.getAttribute('type') === 'body' || ph.getAttribute('type') === 'obj');
            const noBullet = pPr && X.kid(pPr, 'a:buNone');
            let t = '';
            X.kids(p).forEach((r) => {
              if (r.nodeName === 'a:r' || r.nodeName === 'a:fld') {
                const tt = X.kid(r, 'a:t');
                t += tt ? tt.textContent : '';
                const rPr = X.kid(r, 'a:rPr');
                if (rPr && !firstRunDone && (tt && tt.textContent.trim())) {
                  firstRunDone = true;
                  if (rPr.getAttribute('sz')) style.size = parseInt(rPr.getAttribute('sz'), 10) / 100;
                  if (rPr.getAttribute('b') === '1') style.bold = true;
                  if (rPr.getAttribute('i') === '1') style.italic = true;
                  if (rPr.getAttribute('u') && rPr.getAttribute('u') !== 'none') style.underline = true;
                  const c = colorFrom(X.kid(rPr, 'a:solidFill'));
                  if (c) style.color = c;
                  const latin = X.kid(rPr, 'a:latin');
                  if (latin && latin.getAttribute('typeface') && !/^\+/.test(latin.getAttribute('typeface'))) style.font = latin.getAttribute('typeface');
                }
              } else if (r.nodeName === 'a:br') t += '\n';
            });
            if (t.trim() && (bullet || (isBodyPh && !noBullet && X.kids(txBody, 'a:p').length > 1))) t = (bullet && bullet !== '•' ? '• ' : '• ') + t;
            paras.push(t);
          });
          text = paras.join('\n').replace(/\n+$/, '');
        }
        const isShape = prst && prst !== 'rect' || fill || lineColor;
        if (!text.trim() && !isShape) return;
        const shapeKind = ({ rect: 'rect', roundRect: 'roundRect', ellipse: 'ellipse', triangle: 'triangle', line: 'line', rtTriangle: 'triangle' })[prst] || 'rect';
        if (text.trim()) {
          elements.push({
            id: App.uid('el'), type: 'text', ...pos, text, style,
            fill: fill || null, shape: isShape ? shapeKind : null,
            line: lineColor ? { color: lineColor, width: lineW } : null
          });
        } else {
          elements.push({ id: App.uid('el'), type: 'shape', ...pos, shape: shapeKind, fill: fill || null, line: lineColor ? { color: lineColor, width: lineW } : null });
        }
      }

      async function picture(pic, o) {
        const spPr = X.kid(pic, 'p:spPr');
        const xf = xfrmOf(spPr);
        if (!xf) return;
        const blip = X.all(pic, 'a:blip')[0];
        const rId = blip && (blip.getAttribute('r:embed') || blip.getAttribute('r:link'));
        if (!rId || !sRels[rId]) return;
        const src = await zipImage(zip, resolvePath(slidePath, sRels[rId].target));
        if (!src) return;
        elements.push({ id: App.uid('el'), type: 'image', ...place(xf, o), src });
      }

      function graphicFrame(gf, o) {
        const xfNode = X.kid(gf, 'p:xfrm');
        if (!xfNode) return;
        const off = X.kid(xfNode, 'a:off'), ext = X.kid(xfNode, 'a:ext');
        const xf = { x: parseInt(off.getAttribute('x'), 10) / EMU, y: parseInt(off.getAttribute('y'), 10) / EMU, w: parseInt(ext.getAttribute('cx'), 10) / EMU, h: parseInt(ext.getAttribute('cy'), 10) / EMU };
        const tbl = X.all(gf, 'a:tbl')[0];
        if (!tbl) return;
        const rows = X.kids(tbl, 'a:tr').map((tr) => X.kids(tr, 'a:tc').map((tc) => X.all(tc, 'a:t').map((t) => t.textContent).join(' ')));
        elements.push({ id: App.uid('el'), type: 'table', ...place(xf, o), rows, style: { size: 14, color: '#000000' }, header: true });
      }

      function connector(cx, o) {
        const spPr = X.kid(cx, 'p:spPr');
        const xf = xfrmOf(spPr);
        if (!xf) return;
        const ln = spPr ? X.kid(spPr, 'a:ln') : null;
        const color = ln ? colorFrom(X.kid(ln, 'a:solidFill')) : '#000000';
        elements.push({ id: App.uid('el'), type: 'shape', shape: 'line', ...place(xf, o), fill: null, line: { color: color || '#000000', width: ln && ln.getAttribute('w') ? parseInt(ln.getAttribute('w'), 10) / 12700 : 1.5 } });
      }

      const tree = X.all(sDoc, 'p:spTree')[0];
      if (tree) await walk(tree, { dx: 0, dy: 0, sx: 1, sy: 1 });

      // Notas del orador
      let notes = '';
      const notesRel = Object.values(sRels).find((r) => /notesSlide/.test(r.type));
      if (notesRel) {
        const np = resolvePath(slidePath, notesRel.target);
        if (zip.file(np)) {
          const nDoc = X.parse(await zip.file(np).async('text'));
          const bodies = X.all(nDoc, 'p:sp').filter((sp) => {
            const ph = X.all(sp, 'p:ph')[0];
            return ph && ph.getAttribute('type') === 'body';
          });
          notes = bodies.map((sp) => X.all(sp, 'a:p').map((p) => X.all(p, 'a:t').map((t) => t.textContent).join('')).join('\n')).join('\n').trim();
        }
      }
      slides.push({ id: App.uid('s'), bg, elements, notes });
    }
    if (!slides.length) throw App.userError('La presentación no tiene diapositivas legibles.');
    return { width: +W.toFixed(3), height: +H.toFixed(3), slides };
  };

  /* ======================================================================
     Texto e imágenes
     ====================================================================== */
  Conv.textToHtml = function (text, name) {
    const ext = (name || '').toLowerCase().split('.').pop();
    if (ext === 'md' || ext === 'markdown') return markdownToHtml(text);
    return text.split(/\r?\n\r?\n/).map((p) => `<p>${App.escapeHtml(p).replace(/\r?\n/g, '<br>')}</p>`).join('');
  };

  function markdownToHtml(md) {
    const esc = App.escapeHtml;
    const inline = (s) => esc(s)
      .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
      .replace(/\*(.+?)\*/g, '<em>$1</em>')
      .replace(/`(.+?)`/g, '<code>$1</code>')
      .replace(/\[(.+?)\]\((.+?)\)/g, '<a href="$2">$1</a>');
    const lines = md.split(/\r?\n/);
    const out = [];
    let list = null;
    let para = [];
    const flush = () => { if (para.length) { out.push(`<p>${inline(para.join(' '))}</p>`); para = []; } };
    const closeList = () => { if (list) { out.push(`</${list}>`); list = null; } };
    lines.forEach((l) => {
      let m;
      if ((m = l.match(/^(#{1,6})\s+(.*)/))) { flush(); closeList(); out.push(`<h${m[1].length}>${inline(m[2])}</h${m[1].length}>`); }
      else if ((m = l.match(/^\s*[-*+]\s+(.*)/))) { flush(); if (list !== 'ul') { closeList(); out.push('<ul>'); list = 'ul'; } out.push(`<li>${inline(m[1])}</li>`); }
      else if ((m = l.match(/^\s*\d+[.)]\s+(.*)/))) { flush(); if (list !== 'ol') { closeList(); out.push('<ol>'); list = 'ol'; } out.push(`<li>${inline(m[1])}</li>`); }
      else if (/^\s*$/.test(l)) { flush(); closeList(); }
      else if (/^---+$/.test(l.trim())) { flush(); closeList(); out.push('<hr>'); }
      else para.push(l.trim());
    });
    flush(); closeList();
    return out.join('');
  }

  Conv.sanitizeHtml = function (html) {
    const doc = new DOMParser().parseFromString(`<body>${html}</body>`, 'text/html');
    doc.querySelectorAll('script, style, iframe, object, embed, link, meta, form, input, button, textarea, select').forEach((n) => n.remove());
    doc.querySelectorAll('*').forEach((n) => {
      Array.from(n.attributes).forEach((a) => {
        if (/^on/i.test(a.name)) n.removeAttribute(a.name);
        if ((a.name === 'href' || a.name === 'src') && /^\s*javascript:/i.test(a.value)) n.removeAttribute(a.name);
      });
    });
    return doc.body.innerHTML;
  };

  /* ======================================================================
     Punto de entrada: archivo → paquete
     ====================================================================== */
  Conv.importFile = async function (file, opts) {
    const kind = App.fileKind(file);
    const name = file.name;
    const bundle = { name, kind };
    const buf = await file.arrayBuffer();
    if (kind === 'pdf') {
      bundle.pdfBytes = new Uint8Array(buf);
    } else if (kind === 'docx') {
      try {
        const r = await Conv.docxToHtml(buf);
        bundle.html = r.html;
        bundle.meta = { pageSize: r.pageSize };
      } catch (err) {
        console.warn('Lector propio falló, se usa mammoth', err);
        await App.lib('mammoth');
        const r = await window.mammoth.convertToHtml({ arrayBuffer: buf }, { styleMap: ['u => u'] });
        bundle.html = r.value;
      }
    } else if (kind === 'xlsx') {
      bundle.sheets = await Conv.xlsxToSheets(buf, name);
    } else if (kind === 'pptx') {
      bundle.deck = await Conv.pptxToDeck(buf);
    } else if (kind === 'image') {
      const url = await App.readAsDataURL(file);
      const norm = await App.normalizeImage(url, 3000, false);
      bundle.images = [norm];
    } else if (kind === 'html') {
      const text = new TextDecoder().decode(buf);
      const doc = new DOMParser().parseFromString(text, 'text/html');
      bundle.html = Conv.sanitizeHtml(doc.body ? doc.body.innerHTML : text);
    } else if (kind === 'txt') {
      let text = new TextDecoder('utf-8').decode(buf);
      if (text.includes('�')) text = new TextDecoder('windows-1252').decode(buf);
      bundle.html = Conv.textToHtml(text, name);
    } else if (kind === 'doc' || kind === 'ppt') {
      throw App.userError('Los formatos antiguos .doc y .ppt (Office 97-2003) no se pueden leer en el navegador. Ábrelo en Word/PowerPoint y guárdalo como .docx o .pptx.');
    } else {
      throw App.userError('Formato no compatible: ' + name);
    }
    void opts;
    return bundle;
  };
})();
