/* Completar documentos PDF — app 100% local (sin servidor, sin npm).
 * Librerías globales cargadas desde /lib:
 *   pdfjsLib (visor), PDFLib (generación), XLSX (lectura de datos), JSZip (zip)
 */
(() => {
  'use strict';

  const { PDFDocument, rgb, degrees } = PDFLib;
  pdfjsLib.GlobalWorkerOptions.workerSrc = 'lib/pdf.worker.min.js';

  // ---------- Fuentes estándar de PDF (no requieren archivos .ttf) ----------
  const FONTS = {
    'Helvetica':             { label: 'Helvetica',              css: 'Helvetica, Arial, sans-serif', weight: 'normal', style: 'normal' },
    'Helvetica-Bold':        { label: 'Helvetica Negrita',      css: 'Helvetica, Arial, sans-serif', weight: 'bold',   style: 'normal' },
    'Helvetica-Oblique':     { label: 'Helvetica Itálica',      css: 'Helvetica, Arial, sans-serif', weight: 'normal', style: 'italic' },
    'Helvetica-BoldOblique': { label: 'Helvetica Negrita Itál.', css: 'Helvetica, Arial, sans-serif', weight: 'bold',  style: 'italic' },
    'Times-Roman':           { label: 'Times',                  css: '"Times New Roman", Times, serif', weight: 'normal', style: 'normal' },
    'Times-Bold':            { label: 'Times Negrita',          css: '"Times New Roman", Times, serif', weight: 'bold',   style: 'normal' },
    'Times-Italic':          { label: 'Times Itálica',          css: '"Times New Roman", Times, serif', weight: 'normal', style: 'italic' },
    'Times-BoldItalic':      { label: 'Times Negrita Itálica',  css: '"Times New Roman", Times, serif', weight: 'bold',   style: 'italic' },
    'Courier':               { label: 'Courier',                css: '"Courier New", Courier, monospace', weight: 'normal', style: 'normal' },
    'Courier-Bold':          { label: 'Courier Negrita',        css: '"Courier New", Courier, monospace', weight: 'bold',   style: 'normal' },
  };

  // ---------- Estado ----------
  const state = {
    pdfBytes: null,      // Uint8Array del modelo
    pdfName: '',
    pdfDoc: null,        // documento pdf.js
    pageCount: 0,
    page: 0,             // índice de página visible
    zoom: 'fit',         // 'fit' o número
    viewport: null,
    renderTask: null,

    workbook: null,
    dataName: '',
    sheets: [],          // [{name, rows, columns, checked}]
    rows: [],
    columns: [],
    record: 0,           // registro mostrado en la vista previa

    labels: [],          // {id, column, page, x, y, size, font, color, align, maxWidth}
    selectedId: null,
    drag: null,
    nextId: 1,
  };

  const metrics = {};    // fuentes estándar embebidas en un doc auxiliar, para medir anchos

  // ---------- DOM ----------
  const $ = (id) => document.getElementById(id);
  const el = {
    pdfInput: $('pdfInput'), pdfInfo: $('pdfInfo'),
    dataInput: $('dataInput'), dataInfo: $('dataInfo'), sheetsBox: $('sheetsBox'), sheetsList: $('sheetsList'),
    columnsList: $('columnsList'),
    props: $('props'), propsEmpty: $('propsEmpty'),
    pColumn: $('pColumn'), pFont: $('pFont'), pSize: $('pSize'), pColor: $('pColor'),
    pAlign: $('pAlign'), pMaxWidth: $('pMaxWidth'), pPos: $('pPos'), pDelete: $('pDelete'),
    fileNameCol: $('fileNameCol'), filePrefix: $('filePrefix'),
    genBoth: $('genBoth'), genCombined: $('genCombined'), genZip: $('genZip'),
    progressWrap: $('progressWrap'), progress: $('progress'), progressText: $('progressText'),
    warnings: $('warnings'),
    pagePrev: $('pagePrev'), pageNext: $('pageNext'), pageLabel: $('pageLabel'),
    recPrev: $('recPrev'), recNext: $('recNext'), recLabel: $('recLabel'),
    zoomIn: $('zoomIn'), zoomOut: $('zoomOut'), zoomFit: $('zoomFit'), zoomLabel: $('zoomLabel'),
    scroll: $('canvasScroll'), stack: $('canvasStack'), empty: $('emptyState'),
    pdfCanvas: $('pdfCanvas'), overlay: $('overlayCanvas'),
  };

  // ---------- Utilidades ----------
  const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  const round1 = (v) => Math.round(v * 10) / 10;
  const sleep0 = () => new Promise((r) => setTimeout(r, 0));

  function hexToRgb(hex) {
    const n = parseInt(hex.replace('#', ''), 16);
    return rgb(((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255);
  }

  /** Reemplaza caracteres que las fuentes estándar (WinAnsi) no pueden codificar. */
  function safeText(font, text, onReplace) {
    try { font.encodeText(text); return text; } catch (_) { /* sigue */ }
    let out = '';
    for (const ch of text) {
      try { font.encodeText(ch); out += ch; continue; } catch (_) { /* sigue */ }
      const plain = ch.normalize('NFD').replace(/[̀-ͯ]/g, '');
      let ok = false;
      if (plain && plain !== ch) { try { font.encodeText(plain); out += plain; ok = true; } catch (_) { /* nada */ } }
      if (!ok) out += '?';
      if (onReplace) onReplace(ch);
    }
    return out;
  }

  function textWidth(fontName, text, size) {
    const f = metrics[fontName];
    if (!f) return text.length * size * 0.5;
    return f.widthOfTextAtSize(safeText(f, text), size);
  }

  /** Tamaño final: si hay ancho máximo y el texto no entra, se achica. */
  function fittedSize(label, text, widthFn) {
    let size = label.size;
    if (label.maxWidth > 0 && text) {
      const w = widthFn(text, size);
      if (w > label.maxWidth) size = size * (label.maxWidth / w);
    }
    return size;
  }

  function cellText(row, column) {
    if (!row) return '';
    const v = row[column];
    return v === undefined || v === null ? '' : String(v).trim();
  }

  function labelText(label) {
    const row = state.rows[state.record];
    const t = cellText(row, label.column);
    return t || `{{${label.column}}}`;
  }

  function selected() { return state.labels.find((l) => l.id === state.selectedId) || null; }

  function download(data, filename, type) {
    const blob = data instanceof Blob ? data : new Blob([data], { type });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = filename;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  }

  function sanitizeFileName(name) {
    return name.replace(/[\\/:*?"<>|\u0000-\u001f]/g, '').replace(/\s+/g, ' ').trim().slice(0, 120);
  }

  // ---------- Carga del PDF ----------
  el.pdfInput.addEventListener('change', async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const doc = await pdfjsLib.getDocument({ data: bytes.slice() }).promise;
      state.pdfBytes = bytes;
      state.pdfName = file.name;
      state.pdfDoc = doc;
      state.pageCount = doc.numPages;
      state.page = 0;
      state.labels.forEach((l) => { l.page = clamp(l.page, 0, doc.numPages - 1); });
      el.pdfInfo.textContent = `${file.name} — ${doc.numPages} página${doc.numPages > 1 ? 's' : ''}`;
      el.empty.classList.add('hidden');
      el.stack.classList.remove('hidden');
      await renderPage();
      refreshUI();
    } catch (err) {
      console.error(err);
      alert('No se pudo abrir el PDF: ' + err.message);
    } finally {
      e.target.value = '';
    }
  });

  // ---------- Carga de datos ----------
  el.dataInput.addEventListener('change', async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    try {
      const ext = file.name.split('.').pop().toLowerCase();
      state.workbook = null;
      state.sheets = [];
      state.dataName = file.name;

      if (ext === 'txt') {
        loadTxt(await file.text());
      } else {
        const wb = ext === 'csv'
          ? XLSX.read(await file.text(), { type: 'string' })
          : XLSX.read(new Uint8Array(await file.arrayBuffer()), { type: 'array' });
        state.workbook = wb;
        state.sheets = wb.SheetNames.map((name) => ({ name, ...parseSheet(wb.Sheets[name]), checked: false }));
        // Por defecto: la primera hoja con datos
        const first = state.sheets.find((s) => s.rows.length) || state.sheets[0];
        if (first) first.checked = true;
        applySheets();
      }
      renderSheets();
      afterDataLoaded();
    } catch (err) {
      console.error(err);
      alert('No se pudo leer el archivo de datos: ' + err.message);
    } finally {
      e.target.value = '';
    }
  });

  /** Lista de hojas con casillas. Solo se muestra si el archivo tiene más de una. */
  function renderSheets() {
    el.sheetsBox.classList.toggle('hidden', state.sheets.length < 2);
    el.sheetsList.innerHTML = '';
    state.sheets.forEach((s) => {
      const item = document.createElement('label');
      item.className = 'sheet-item' + (s.checked ? ' checked' : '') + (s.rows.length ? '' : ' no-data');
      item.innerHTML = '<input type="checkbox"><span class="sname"></span><span class="scount"></span>';
      const cb = item.querySelector('input');
      cb.checked = s.checked;
      item.querySelector('.sname').textContent = s.name;
      item.querySelector('.scount').textContent = s.rows.length ? `${s.rows.length} registro${s.rows.length !== 1 ? 's' : ''}` : 'vacía';
      cb.addEventListener('change', () => {
        s.checked = cb.checked;
        applySheets();
        renderSheets();
        afterDataLoaded();
      });
      el.sheetsList.appendChild(item);
    });
  }

  /** Junta los registros de las hojas tildadas. Columnas = unión, en orden de aparición. */
  function applySheets() {
    const chosen = state.sheets.filter((s) => s.checked);
    const cols = [];
    chosen.forEach((s) => s.columns.forEach((c) => { if (!cols.includes(c)) cols.push(c); }));
    state.columns = cols;
    state.rows = chosen.flatMap((s) => s.rows);
  }

  function updateDataInfo() {
    if (!state.dataName) return;
    const chosen = state.sheets.filter((s) => s.checked).map((s) => s.name);
    const sheetsTxt = state.sheets.length > 1
      ? (chosen.length ? ` — ${chosen.length === 1 ? 'hoja' : 'hojas'} ${chosen.map((n) => `"${n}"`).join(', ')}` : ' — ninguna hoja elegida')
      : '';
    el.dataInfo.textContent = `${state.dataName}${sheetsTxt}: ${state.rows.length} registro${state.rows.length !== 1 ? 's' : ''}, ${state.columns.length} columna${state.columns.length !== 1 ? 's' : ''}`;
  }

  function loadTxt(raw) {
    const lines = raw.replace(/^﻿/, '').split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    const first = lines[0] || '';
    const delim = first.includes('\t') ? '\t' : first.includes(';') ? ';' : null;
    if (delim) {
      // TXT con columnas: primera línea = encabezados
      const headers = first.split(delim).map((h, i) => h.trim() || `Columna ${i + 1}`);
      state.columns = headers;
      state.rows = lines.slice(1).map((l) => {
        const parts = l.split(delim);
        const row = {};
        headers.forEach((h, i) => { row[h] = (parts[i] || '').trim(); });
        return row;
      });
    } else {
      // Un nombre por línea
      state.columns = ['Nombre'];
      state.rows = lines.map((l) => ({ Nombre: l }));
    }
  }

  function parseSheet(ws) {
    const all = XLSX.utils.sheet_to_json(ws, { defval: '', raw: false });
    const rows = all.filter((r) => Object.values(r).some((v) => String(v).trim() !== ''));
    const headerRow = (XLSX.utils.sheet_to_json(ws, { header: 1, raw: false })[0] || []);
    const columns = all.length ? Object.keys(all[0]) : headerRow.map(String);
    return { rows, columns };
  }

  function afterDataLoaded() {
    state.record = 0;
    updateDataInfo();
    // Columna para nombre de archivo: preferir algo tipo "nombre"
    const guess = state.columns.find((c) => /nombre|name|apellido|alumno|participante/i.test(c)) || state.columns[0] || '';
    el.fileNameCol.innerHTML = state.columns.map((c) => `<option ${c === guess ? 'selected' : ''}>${escapeHtml(c)}</option>`).join('');
    renderColumns();
    refreshUI();
    drawOverlay();
  }

  function renderColumns() {
    el.columnsList.innerHTML = '';
    state.columns.forEach((col) => {
      const placed = state.labels.some((l) => l.column === col);
      const item = document.createElement('div');
      item.className = 'col-item' + (placed ? ' placed' : '');
      const sample = cellText(state.rows[0], col);
      item.innerHTML = `<span class="name"></span><span class="sample"></span><button title="Agregar etiqueta de esta columna al documento">${placed ? '+ otra' : '+'}</button>`;
      item.querySelector('.name').textContent = col;
      item.querySelector('.sample').textContent = sample ? `ej: ${sample}` : '';
      item.querySelector('button').addEventListener('click', () => addLabel(col));
      el.columnsList.appendChild(item);
    });
  }

  function escapeHtml(s) {
    return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  }

  // ---------- Etiquetas ----------
  function addLabel(column) {
    if (!state.pdfDoc || !state.viewport) { alert('Primero cargá el PDF modelo.'); return; }
    const vp = state.viewport;
    const onPage = state.labels.filter((l) => l.page === state.page).length;
    const [x, y] = vp.convertToPdfPoint(vp.width / 2, vp.height / 2 + onPage * 40 * vp.scale);
    const label = {
      id: state.nextId++, column, page: state.page,
      x: round1(x), y: round1(y),
      size: 28, font: 'Times-Bold', color: '#1a1a1a', align: 'center', maxWidth: 0,
    };
    state.labels.push(label);
    state.selectedId = label.id;
    renderColumns();
    refreshUI();
    drawOverlay();
    el.overlay.focus();
  }

  function deleteSelected() {
    const l = selected();
    if (!l) return;
    state.labels = state.labels.filter((x) => x !== l);
    state.selectedId = null;
    renderColumns();
    refreshUI();
    drawOverlay();
  }

  // ---------- Panel de propiedades ----------
  el.pFont.innerHTML = Object.entries(FONTS).map(([k, f]) => `<option value="${k}">${f.label}</option>`).join('');

  function syncProps() {
    const l = selected();
    el.props.classList.toggle('hidden', !l);
    el.propsEmpty.classList.toggle('hidden', !!l);
    if (!l) return;
    const cols = state.columns.includes(l.column) ? state.columns : [l.column, ...state.columns];
    el.pColumn.innerHTML = cols.map((c) => `<option ${c === l.column ? 'selected' : ''}>${escapeHtml(c)}</option>`).join('');
    el.pFont.value = l.font;
    el.pSize.value = l.size;
    el.pColor.value = l.color;
    el.pMaxWidth.value = l.maxWidth;
    el.pAlign.querySelectorAll('button').forEach((b) => b.classList.toggle('active', b.dataset.align === l.align));
    el.pPos.textContent = `x ${l.x} · y ${l.y} · pág ${l.page + 1}`;
  }

  function bindProp(input, key, parse, evt = 'input') {
    input.addEventListener(evt, () => {
      const l = selected();
      if (!l) return;
      const v = parse(input.value);
      if (v === null) return;
      l[key] = v;
      if (key === 'column') renderColumns();
      drawOverlay();
    });
  }
  bindProp(el.pColumn, 'column', (v) => v, 'change');
  bindProp(el.pFont, 'font', (v) => v, 'change');
  bindProp(el.pSize, 'size', (v) => { const n = parseFloat(v); return n > 0 ? n : null; });
  bindProp(el.pColor, 'color', (v) => v);
  bindProp(el.pMaxWidth, 'maxWidth', (v) => { const n = parseFloat(v); return n >= 0 ? n : 0; });
  el.pAlign.addEventListener('click', (e) => {
    const b = e.target.closest('button');
    const l = selected();
    if (!b || !l) return;
    l.align = b.dataset.align;
    syncProps();
    drawOverlay();
  });
  el.pDelete.addEventListener('click', deleteSelected);

  // ---------- Visor ----------
  async function renderPage() {
    if (!state.pdfDoc) return;
    const page = await state.pdfDoc.getPage(state.page + 1);
    const base = page.getViewport({ scale: 1 });
    let scale = state.zoom;
    if (scale === 'fit') {
      const avail = el.scroll.clientWidth - 48;
      scale = clamp(avail / base.width, 0.2, 4);
    }
    const vp = page.getViewport({ scale });
    state.viewport = vp;
    const dpr = window.devicePixelRatio || 1;

    for (const c of [el.pdfCanvas, el.overlay]) {
      c.width = Math.floor(vp.width * dpr);
      c.height = Math.floor(vp.height * dpr);
      c.style.width = `${vp.width}px`;
      c.style.height = `${vp.height}px`;
    }
    el.stack.style.width = `${vp.width}px`;
    el.stack.style.height = `${vp.height}px`;

    if (state.renderTask) { try { state.renderTask.cancel(); } catch (_) { /* nada */ } }
    const ctx = el.pdfCanvas.getContext('2d');
    state.renderTask = page.render({ canvasContext: ctx, viewport: vp, transform: dpr !== 1 ? [dpr, 0, 0, dpr, 0, 0] : null });
    try { await state.renderTask.promise; } catch (err) { if (err && err.name !== 'RenderingCancelledException') throw err; }
    el.zoomLabel.textContent = `${Math.round(scale * 100)}%`;
    drawOverlay();
    refreshUI();
  }

  function drawOverlay() {
    const vp = state.viewport;
    if (!vp) return;
    const dpr = window.devicePixelRatio || 1;
    const ctx = el.overlay.getContext('2d');
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, vp.width, vp.height);

    for (const l of state.labels) {
      l._bbox = null;
      if (l.page !== state.page) continue;
      const text = labelText(l);
      const size = fittedSize(l, text, (t, s) => textWidth(l.font, t, s));
      const px = size * vp.scale;
      const [vx, vy] = vp.convertToViewportPoint(l.x, l.y);
      const f = FONTS[l.font];

      ctx.font = `${f.style} ${f.weight} ${px}px ${f.css}`;
      ctx.textAlign = l.align;
      ctx.textBaseline = 'alphabetic';
      ctx.fillStyle = l.color;
      ctx.fillText(text, vx, vy);

      const w = textWidth(l.font, text, size) * vp.scale;
      const x0 = l.align === 'left' ? vx : l.align === 'center' ? vx - w / 2 : vx - w;
      const bbox = { x: x0 - 4, y: vy - px * 0.8 - 3, w: w + 8, h: px * 1.05 + 6 };
      l._bbox = bbox;
      l._v = [vx, vy];

      const isSel = l.id === state.selectedId;
      ctx.save();
      ctx.lineWidth = 1;
      ctx.strokeStyle = isSel ? '#2563eb' : 'rgba(37,99,235,.35)';
      ctx.setLineDash(isSel ? [5, 3] : [2, 3]);
      ctx.strokeRect(bbox.x, bbox.y, bbox.w, bbox.h);
      if (isSel) {
        ctx.setLineDash([]);
        ctx.fillStyle = '#2563eb';
        ctx.beginPath(); ctx.arc(vx, vy, 3, 0, Math.PI * 2); ctx.fill();
        if (l.maxWidth > 0) {
          const mw = l.maxWidth * vp.scale;
          const mx0 = l.align === 'left' ? vx : l.align === 'center' ? vx - mw / 2 : vx - mw;
          ctx.strokeStyle = 'rgba(220,38,38,.7)';
          ctx.setLineDash([4, 3]);
          ctx.beginPath();
          ctx.moveTo(mx0, vy + 6); ctx.lineTo(mx0 + mw, vy + 6);
          ctx.moveTo(mx0, vy + 2); ctx.lineTo(mx0, vy + 10);
          ctx.moveTo(mx0 + mw, vy + 2); ctx.lineTo(mx0 + mw, vy + 10);
          ctx.stroke();
        }
      }
      ctx.restore();
    }
    syncProps();
  }

  // ---------- Interacción con el mouse / teclado ----------
  function pointerPos(e) {
    const r = el.overlay.getBoundingClientRect();
    return { x: e.clientX - r.left, y: e.clientY - r.top };
  }
  function hitTest(p) {
    for (let i = state.labels.length - 1; i >= 0; i--) {
      const b = state.labels[i]._bbox;
      if (b && p.x >= b.x && p.x <= b.x + b.w && p.y >= b.y && p.y <= b.y + b.h) return state.labels[i];
    }
    return null;
  }

  el.overlay.addEventListener('pointerdown', (e) => {
    el.overlay.focus();
    const p = pointerPos(e);
    const hit = hitTest(p);
    state.selectedId = hit ? hit.id : null;
    if (hit) {
      state.drag = { id: hit.id, dx: p.x - hit._v[0], dy: p.y - hit._v[1] };
      el.overlay.setPointerCapture(e.pointerId);
    }
    drawOverlay();
  });

  el.overlay.addEventListener('pointermove', (e) => {
    const p = pointerPos(e);
    if (!state.drag) {
      el.overlay.style.cursor = hitTest(p) ? 'move' : 'default';
      return;
    }
    const l = selected();
    if (!l) return;
    const [x, y] = state.viewport.convertToPdfPoint(p.x - state.drag.dx, p.y - state.drag.dy);
    l.x = round1(x); l.y = round1(y);
    drawOverlay();
  });

  const endDrag = () => { state.drag = null; };
  el.overlay.addEventListener('pointerup', endDrag);
  el.overlay.addEventListener('pointercancel', endDrag);

  el.overlay.addEventListener('keydown', (e) => {
    const l = selected();
    if (!l) return;
    if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); deleteSelected(); return; }
    const step = e.shiftKey ? 10 : 1;
    const d = { ArrowLeft: [-step, 0], ArrowRight: [step, 0], ArrowUp: [0, -step], ArrowDown: [0, step] }[e.key];
    if (!d) return;
    e.preventDefault();
    const vp = state.viewport;
    const [vx, vy] = vp.convertToViewportPoint(l.x, l.y);
    const [x, y] = vp.convertToPdfPoint(vx + d[0] * vp.scale, vy + d[1] * vp.scale);
    l.x = round1(x); l.y = round1(y);
    drawOverlay();
  });

  // ---------- Navegación ----------
  el.pagePrev.addEventListener('click', () => { if (state.page > 0) { state.page--; renderPage(); } });
  el.pageNext.addEventListener('click', () => { if (state.page < state.pageCount - 1) { state.page++; renderPage(); } });
  el.recPrev.addEventListener('click', () => { if (state.record > 0) { state.record--; drawOverlay(); refreshUI(); } });
  el.recNext.addEventListener('click', () => { if (state.record < state.rows.length - 1) { state.record++; drawOverlay(); refreshUI(); } });
  el.zoomIn.addEventListener('click', () => { state.zoom = clamp((state.viewport ? state.viewport.scale : 1) * 1.2, 0.2, 5); renderPage(); });
  el.zoomOut.addEventListener('click', () => { state.zoom = clamp((state.viewport ? state.viewport.scale : 1) / 1.2, 0.2, 5); renderPage(); });
  el.zoomFit.addEventListener('click', () => { state.zoom = 'fit'; renderPage(); });

  let resizeT;
  window.addEventListener('resize', () => {
    if (state.zoom !== 'fit') return;
    clearTimeout(resizeT);
    resizeT = setTimeout(renderPage, 150);
  });

  function refreshUI() {
    el.pageLabel.textContent = state.pdfDoc ? `Página ${state.page + 1} / ${state.pageCount}` : 'Página –';
    el.pagePrev.disabled = !state.pdfDoc || state.page === 0;
    el.pageNext.disabled = !state.pdfDoc || state.page >= state.pageCount - 1;
    el.recLabel.textContent = state.rows.length ? `${state.record + 1} / ${state.rows.length}` : '–';
    el.recPrev.disabled = state.record <= 0;
    el.recNext.disabled = state.record >= state.rows.length - 1;
    const ready = !!state.pdfBytes && state.rows.length > 0 && state.labels.length > 0;
    [el.genBoth, el.genCombined, el.genZip].forEach((b) => { b.disabled = !ready || busy; });
  }

  // ---------- Generación ----------
  let busy = false;

  /** Crea un documento de salida con las páginas del modelo embebidas una sola vez. */
  async function createOutput(src) {
    const doc = await PDFDocument.create();
    const srcPages = src.getPages();
    const boxes = srcPages.map((p) => {
      const b = p.getCropBox();
      return { left: b.x, bottom: b.y, right: b.x + b.width, top: b.y + b.height };
    });
    const embedded = await doc.embedPages(srcPages, boxes);
    const rotations = srcPages.map((p) => ((p.getRotation().angle % 360) + 360) % 360);
    const fonts = {};
    const getFont = async (name) => (fonts[name] ||= await doc.embedFont(name));
    return { doc, embedded, boxes, rotations, getFont };
  }

  async function addRecord(out, row, rowIndex, warn) {
    for (let i = 0; i < out.embedded.length; i++) {
      const emb = out.embedded[i];
      const box = out.boxes[i];
      const rot = out.rotations[i];
      const page = out.doc.addPage([emb.width, emb.height]);
      page.drawPage(emb, { x: 0, y: 0 });
      if (rot) page.setRotation(degrees(rot));

      for (const l of state.labels.filter((x) => x.page === i)) {
        const raw = cellText(row, l.column);
        if (!raw) continue;
        const font = await out.getFont(l.font);
        const text = safeText(font, raw, (ch) => warn(`Fila ${rowIndex + 1}, "${l.column}": el carácter "${ch}" no existe en la fuente estándar y se reemplazó.`));
        const size = fittedSize(l, text, (t, s) => font.widthOfTextAtSize(t, s));
        const w = font.widthOfTextAtSize(text, size);
        const off = l.align === 'left' ? 0 : l.align === 'center' ? w / 2 : w;
        const rad = (rot * Math.PI) / 180;
        page.drawText(text, {
          x: l.x - box.left - off * Math.cos(rad),
          y: l.y - box.bottom - off * Math.sin(rad),
          size, font, color: hexToRgb(l.color),
          rotate: degrees(rot),
        });
      }
    }
  }

  function fileNames() {
    const col = el.fileNameCol.value;
    const prefix = el.filePrefix.value || '';
    const used = new Map();
    return state.rows.map((row, i) => {
      let base = sanitizeFileName(prefix + (cellText(row, col) || `registro ${i + 1}`)) || `registro ${i + 1}`;
      const key = base.toLowerCase();
      const n = (used.get(key) || 0) + 1;
      used.set(key, n);
      if (n > 1) base += ` (${n})`;
      return base + '.pdf';
    });
  }

  function setProgress(done, total, text) {
    el.progress.value = total ? (done / total) * 100 : 0;
    el.progressText.textContent = text;
  }

  async function generate({ combined, zip }) {
    if (busy) return;
    busy = true; refreshUI();
    const warnings = new Set();
    const warn = (m) => { if (warnings.size < 200) warnings.add(m); };
    el.warnings.classList.add('hidden');
    el.progressWrap.classList.remove('hidden');
    const total = state.rows.length;
    try {
      const src = await PDFDocument.load(state.pdfBytes, { ignoreEncryption: true });
      const base = sanitizeFileName(state.pdfName.replace(/\.pdf$/i, '')) || 'Documentos';

      if (combined) {
        const out = await createOutput(src);
        for (let i = 0; i < total; i++) {
          await addRecord(out, state.rows[i], i, warn);
          if (i % 10 === 0) { setProgress(i, total, `PDF único: ${i + 1} / ${total}`); await sleep0(); }
        }
        setProgress(total, total, 'Guardando PDF único…'); await sleep0();
        download(await out.doc.save(), `${base} - todos (${total}).pdf`, 'application/pdf');
      }

      if (zip) {
        const z = new JSZip();
        const names = fileNames();
        for (let i = 0; i < total; i++) {
          const out = await createOutput(src);
          await addRecord(out, state.rows[i], i, warn);
          z.file(names[i], await out.doc.save());
          if (i % 5 === 0) { setProgress(i, total, `Individuales: ${i + 1} / ${total}`); await sleep0(); }
        }
        const blob = await z.generateAsync({ type: 'blob' }, (m) => setProgress(m.percent, 100, `Comprimiendo ZIP… ${Math.round(m.percent)}%`));
        download(blob, `${base} - individuales.zip`);
      }

      setProgress(1, 1, `Listo: ${total} documento${total !== 1 ? 's' : ''}.`);
      if (warnings.size) {
        el.warnings.innerHTML = '<b>Avisos:</b><br>' + [...warnings].map(escapeHtml).join('<br>');
        el.warnings.classList.remove('hidden');
      }
    } catch (err) {
      console.error(err);
      setProgress(0, 1, 'Error: ' + err.message);
      alert('Error al crear los documentos: ' + err.message);
    } finally {
      busy = false; refreshUI();
    }
  }

  el.genBoth.addEventListener('click', () => generate({ combined: true, zip: true }));
  el.genCombined.addEventListener('click', () => generate({ combined: true, zip: false }));
  el.genZip.addEventListener('click', () => generate({ combined: false, zip: true }));

  // ---------- Inicio ----------
  (async () => {
    const tmp = await PDFDocument.create();
    for (const name of Object.keys(FONTS)) metrics[name] = await tmp.embedFont(name);
    refreshUI();
  })();

  // Exponer para pruebas / depuración desde la consola
  window.__app = { state, generate, addLabel };
})();
