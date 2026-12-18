// Notice board PDF: the "Seating Arrangement" sheet of the seating Excel file, as a PDF for the notice board.
// Two PDFs only (operator, 11 Dec 2026): everyone except the due fee students (monitoring students included), and
// everyone with the due fee students. No PDF per building or floor.
import { naturalCompare } from './engine.js';
import { fmtDateDMY, fmtTime, seatingLayout, smdBlocks } from './exporter.js';

const labelsOf = (meta) => (meta.slots && meta.slots.length
  ? meta.slots.map((s) => (s.label ? `${s.label}: ` : '') + fmtTime(s.start))
  : (meta.shifts || []).map(fmtTime));

// items: [{ result, meta }] as for the Excel file
export function noticeData(items) {
  return items.filter((x) => x.result.assigned.length).map(({ result, meta }) => ({
    meta, shiftLabels: labelsOf(meta), rows: result.assigned.slice().sort((a, b) => naturalCompare(a.Roll_Number, b.Roll_Number)),
  }));
}

const NAVY = [30, 58, 95], GREEN = [20, 83, 45], TITLE_BG = [219, 234, 254], SUB_BG = [224, 231, 255], HEAD_BG = [220, 252, 231], LINE = [156, 163, 175];
// All PDFs: Arial-style font (Helvetica); titles bold (main 14, others 12), table headings bold 10, table rows 10 not bold;
// rows alternate dark and light (operator, 12 Dec 2026)
const ALT = [229, 231, 235];
const tableStyle = { font: 'helvetica', fontStyle: 'normal', fontSize: 10, halign: 'center', valign: 'middle', textColor: [0, 0, 0], lineColor: LINE, lineWidth: 0.2, cellPadding: 1.4 };
const headStyle = { fillColor: HEAD_BG, textColor: GREEN, fontStyle: 'bold', fontSize: 10, lineColor: NAVY, lineWidth: 0.3 };

// One PDF for the whole day: every paper, online and offline together, sorted by roll number, in the columns of the
// Seating Arrangement sheet. keep = which students (e.g. no due fee students).
export function noticePdf(jsPDF, autoTable, data, { dateISO, dayTitle, keep = () => true, dateText = '' }) {
  const seen = new Set();
  const rows = data.flatMap((p) => p.rows).filter(keep)
    .filter((st) => { const k = `${st.Roll_Number}|${(st._shifts || []).join('/')}`; return seen.has(k) ? false : seen.add(k); })
    .sort((a, b) => naturalCompare(a.Roll_Number, b.Roll_Number));
  if (!rows.length) return null;
  const wide = seatingLayout(rows).heads.length >= 6; // multi-day: Date and two papers need landscape
  const doc = new jsPDF({ orientation: wide ? 'landscape' : 'portrait', unit: 'mm', format: 'a4', compress: true });
  const W = doc.internal.pageSize.getWidth(), M = 10;
  const band = (y, text, { size, bg, h }) => {
    doc.setFillColor(...bg); doc.setDrawColor(...NAVY); doc.setLineWidth(0.5); doc.rect(M, y, W - 2 * M, h, 'FD');
    doc.setFont('helvetica', 'bold'); doc.setFontSize(size); doc.setTextColor(...NAVY);
    doc.text(text, W / 2, y + h / 2, { align: 'center', baseline: 'middle', maxWidth: W - 2 * M - 4 });
    return y + h;
  };
  const on = rows.some((st) => st.Mode === 'Online'), off = rows.some((st) => st.Mode !== 'Online');
  const batches = [...new Set(data.flatMap((p) => String(p.meta.batchesLabel || '').split(', ').filter(Boolean)))];
  let y = band(M, dayTitle || 'Test Seating Arrangement', { size: 14, bg: TITLE_BG, h: 11 });
  y = band(y, `Mode: ${on && off ? 'Online+Offline Test' : on ? 'Online Test' : 'Offline Test'}`, { size: 12, bg: SUB_BG, h: 8 });
  y = band(y, `Batch: ${batches.join(', ')}`, { size: 12, bg: SUB_BG, h: 8 });
  y = band(y, dateText || `Date:- ${fmtDateDMY(dateISO)}`, { size: 12, bg: SUB_BG, h: 8 });
  // two side-by-side columns: first half on the left, second half on the right
  const { heads, cells } = seatingLayout(rows);
  const w = heads.length, half = Math.ceil(rows.length / 2);
  const cell = (st) => (st ? cells(st).map((v) => String(v ?? '')) : heads.map(() => ''));
  autoTable(doc, {
    startY: y, margin: { left: M, right: M }, head: [[...heads, '', ...heads]], body: Array.from({ length: half }, (_, i) => [...cell(rows[i]), '', ...cell(rows[i + half])]), theme: 'grid',
    styles: { ...tableStyle, cellPadding: 1.2 }, headStyles: { ...headStyle, lineWidth: 0.4 }, alternateRowStyles: { fillColor: ALT },
    columnStyles: { [w]: { cellWidth: 12, fillColor: [255, 255, 255], lineWidth: 0 } },
    didParseCell: (d) => { if (d.column.index === w) { d.cell.styles.lineWidth = 0; d.cell.styles.fillColor = [255, 255, 255]; } },
  });
  const n = doc.getNumberOfPages();
  for (let i = 1; i <= n; i++) {
    doc.setPage(i); doc.setFont('helvetica', 'bold'); doc.setFontSize(10); doc.setTextColor(120);
    doc.text(`${fmtDateDMY(dateISO)} · page ${i} of ${n}`, W / 2, doc.internal.pageSize.getHeight() - 5, { align: 'center' });
  }
  return doc.output('blob');
}

// ---------- Attendance PDF: one PDF for the whole day, as the Attendance sheet: every room on its own page, with a
// signature column for each shift of the paper (operator, 11 Dec 2026: one PDF, not one per room)
const MONTH = ['January','February','March','April','May','June','July','August','September','October','November','December'];
const dateLong = (iso) => { const [, m, d] = iso.split('-').map(Number); return `${d} ${MONTH[m - 1]}`; };
const inRoom = (rows, room) => rows.filter((s) => s.Building === room.building && String(s['Room No.']) === String(room.room));
const pdfBase = (jsPDF, orientation = 'portrait') => {
  const doc = new jsPDF({ orientation, unit: 'mm', format: 'a4', compress: true });
  const W = doc.internal.pageSize.getWidth(), M = 10;
  const band = (y, text, { size, bg, h, color = NAVY }) => {
    doc.setFillColor(...bg); doc.setDrawColor(...NAVY); doc.setLineWidth(0.4); doc.rect(M, y, W - 2 * M, h, 'FD');
    doc.setFont('helvetica', 'bold'); doc.setFontSize(size); doc.setTextColor(...color);
    doc.text(text, W / 2, y + h / 2, { align: 'center', baseline: 'middle', maxWidth: W - 2 * M - 4 });
    return y + h;
  };
  const footer = (label) => {
    const n = doc.getNumberOfPages();
    for (let i = 1; i <= n; i++) { doc.setPage(i); doc.setFont('helvetica', 'bold'); doc.setFontSize(10); doc.setTextColor(120); doc.text(`${label} · page ${i} of ${n}`, W / 2, doc.internal.pageSize.getHeight() - 5, { align: 'center' }); }
  };
  return { doc, W, M, band, footer };
};

export function attendancePdf(jsPDF, autoTable, items, { dateISO }) {
  const { doc, M, band, footer } = pdfBase(jsPDF);
  let pages = 0;
  for (const { result, meta } of items) {
    const rows = result.assigned;
    const starts = (meta.slots && meta.slots.length ? meta.slots.map((x) => x.start) : meta.shifts || []).filter(Boolean);
    const groups = [];
    starts.map(fmtTime).forEach((label, si) => {
      const paper = (meta.slots || [])[si]?.paper;
      const g = groups.find((x) => x.paper === paper);
      if (g) g.labels.push(label); else groups.push({ paper, labels: [label] });
    });
    for (const g of groups) for (const room of result.usedRooms) {
      const occ = inRoom(rows, room).filter((s) => !g.paper || s.Paper === g.paper).sort((a, b) => a['Seat No.'] - b['Seat No.']);
      if (!occ.length) continue;
      if (pages++) doc.addPage();
      const y = band(M, `${room.building}  |  Room ${room.room}  |  ${dateLong(meta.dateISO || dateISO)}  |  ${g.labels.join(' & ')}  (${occ.length} students)`, { size: 12, bg: TITLE_BG, h: 9 });
      autoTable(doc, {
        startY: y + 2, margin: { left: M, right: M }, theme: 'grid',
        head: [['Reg. No.', 'Student Name', 'Seat No.', ...g.labels.map((l) => `Signature (${l})`)]],
        body: occ.map((s) => [String(s.Roll_Number), String(s.Student_Name || ''), String(s['Seat No.']), ...g.labels.map(() => '')]),
        foot: [[{ content: `Total: ${occ.length} students`, colSpan: 3 + g.labels.length, styles: { halign: 'right' } }]],
        styles: tableStyle, headStyles: headStyle, footStyles: { fillColor: [254, 243, 199], textColor: [113, 63, 18], fontStyle: 'bold', fontSize: 10 },
        columnStyles: { 1: { halign: 'left' } }, alternateRowStyles: { fillColor: ALT }, showFoot: 'lastPage',
      });
    }
  }
  if (!pages) return null;
  footer(`Attendance · ${fmtDateDMY(dateISO)}`);
  return doc.output('blob');
}

// ---------- SMD PDF: one PDF, as the SMD sheet: per building, each room at each time with the students per paper code
export function smdPdf(jsPDF, autoTable, items, { dateISO, dayTitle }) {
  const codes = [...new Set(items.flatMap((x) => x.result.assigned.map((s) => s.CB)))].filter(Boolean).sort(naturalCompare);
  if (!items.some((x) => x.result.assigned.length)) return null;
  const { doc, M, band, footer } = pdfBase(jsPDF, codes.length > 5 ? 'landscape' : 'portrait');
  let y = band(M, `${dayTitle || 'Test'} · SMD · ${fmtDateDMY(dateISO)}`, { size: 14, bg: TITLE_BG, h: 11 }) + 3;
  const grand = codes.map(() => 0);
  const tot = { fontStyle: 'bold', fillColor: [219, 234, 254], halign: 'center' };
  for (const blk of smdBlocks(items.map(({ result, meta }) => ({ meta, rows: result.assigned, rooms: result.usedRooms })), dateISO)) {
    if (y > doc.internal.pageSize.getHeight() - 40) { doc.addPage(); y = M; }
    y = band(y, blk.b, { size: 12, bg: SUB_BG, h: 8 }) + 2;
    const bt = codes.map(() => 0);
    const body = blk.rows.map((x) => {
      const counts = codes.map((c) => x.occ.filter((s) => s.CB === c).length);
      counts.forEach((n, i) => { bt[i] += n; });
      return [blk.b, String(x.room), x.date, x.s1, x.s2 || '', ...counts.map((n) => (n ? String(n) : '')), String(x.occ.length)];
    });
    bt.forEach((n, i) => { grand[i] += n; });
    body.push([{ content: `${blk.b} Total`, colSpan: 5, styles: tot }, ...bt.map((n) => ({ content: String(n), styles: tot })), { content: String(bt.reduce((a, n) => a + n, 0)), styles: tot }]);
    autoTable(doc, {
      startY: y, margin: { left: M, right: M }, theme: 'grid',
      head: [['Building', 'Room No.', 'Date', 'Shift 1', 'Shift 2', ...codes, 'Grand Total']], body,
      styles: tableStyle, headStyles: headStyle, alternateRowStyles: { fillColor: ALT },
    });
    y = doc.lastAutoTable.finalY + 6;
  }
  autoTable(doc, {
    startY: y, margin: { left: M, right: M }, theme: 'grid',
    body: [[{ content: 'Grand Total', colSpan: 5 }, ...grand.map(String), String(grand.reduce((a, n) => a + n, 0))]],
    styles: { ...tableStyle, fillColor: SUB_BG, textColor: NAVY, fontStyle: 'bold', halign: 'center' },
  });
  footer(`SMD · ${fmtDateDMY(dateISO)}`);
  return doc.output('blob');
}

// ---------- Feedback sheet PDF (operator, 18 Dec 2026): the "Feedback List" sheet of the Excel file, same rows and look:
// Building Rooms | Student Count; a dark band per time, a light row per building, the room in bold, then each batch in it
export function feedbackPdf(jsPDF, autoTable, items, { dateISO, dayTitle }) {
  const P = items.filter((x) => x.result.assigned.length);
  if (!P.length) return null;
  const { doc, W, M, band, footer } = pdfBase(jsPDF);
  const y = band(M, `${dayTitle || 'Test'} · Feedback sheet · ${fmtDateDMY(dateISO)}`, { size: 14, bg: TITLE_BG, h: 11 }) + 3;
  const many = items.length > 1;
  const body = [], starts = []; // starts: index in body where each building block begins
  const row = (a, b, st) => body.push([{ content: a, styles: { halign: 'left', ...st } }, { content: String(b), styles: { halign: 'left', ...st } }]);
  let zebra = 0;
  const zfill = () => (zebra++ % 2 ? ALT : [255, 255, 255]);
  for (const { result, meta } of P) {
    if (many) starts.push(body.length);
    if (many) row(meta.paper || meta.title, result.assigned.length, { fontStyle: 'bold', fillColor: NAVY, textColor: [255, 255, 255], cellPadding: { top: 1.4, bottom: 1.4, left: 4, right: 4 } });
    for (const b of [...new Set(result.usedRooms.map((x) => x.building))]) {
      const inB = result.assigned.filter((st) => st.Building === b);
      if (!(starts.length && starts[starts.length - 1] === body.length - 1 && many && body[body.length - 1][0].styles.fillColor === NAVY)) starts.push(body.length);
      row(b, inB.length, { fontStyle: 'bold', fillColor: [224, 242, 254], textColor: NAVY, cellPadding: { top: 1.4, bottom: 1.4, left: 4, right: 4 } });
      for (const room of result.usedRooms.filter((x) => x.building === b)) {
        const occ = inRoom(result.assigned, room);
        if (!occ.length) continue;
        row(String(room.room), occ.length, { fontStyle: 'bold', fillColor: zfill() });
        const byBatch = {};
        occ.forEach((st) => { byBatch[st.Batch] = (byBatch[st.Batch] || 0) + 1; });
        for (const bt of Object.keys(byBatch).sort(naturalCompare)) row(bt, byBatch[bt], { fillColor: zfill() });
      }
    }
  }
  // three columns side by side on every page (operator, 18 Dec 2026), filled top to bottom, then the next column.
  // Each row's height is measured first so a column never runs over the page.
  const FS = 9, PAD = 1.1, GAP = 4, GAPH = 4, H = doc.internal.pageSize.getHeight(), BOTTOM = 14;
  const colW = (W - 2 * M - 2 * GAP) / 3, w0 = colW * 0.62, w1 = colW - w0;
  const lineH = (FS * 1.15 * 25.4) / 72;
  const rowH = (r) => {
    doc.setFont('helvetica', 'bold'); doc.setFontSize(FS);
    const pad = (st) => (typeof st.cellPadding === 'object' ? st.cellPadding : { top: PAD, bottom: PAD, left: PAD, right: PAD });
    const lines = (txt, w, st) => doc.splitTextToSize(String(txt), w - pad(st).left - pad(st).right).length;
    const p0 = pad(r[0].styles);
    return Math.max(lines(r[0].content, w0, r[0].styles), lines(r[1].content, w1, r[1].styles)) * lineH + p0.top + p0.bottom + 0.3;
  };
  const headH = rowH([{ content: 'Building Rooms', styles: {} }, { content: 'Student Count', styles: {} }]);
  // one building is finished before the next starts (operator, 18 Dec 2026): a building that does not fit in what is left
  // of a column starts at the top of the next column; only a building taller than a whole column is split
  const cols = [];
  let top = y, cur = [], used = 0, k = 0;
  const space = () => H - BOTTOM - top - headH;
  const next = () => { cols.push({ top, rows: cur }); cur = []; used = 0; k++; if (k % 3 === 0) top = M; };
  const blocks = starts.map((st, i) => body.slice(st, starts[i + 1] ?? body.length));
  for (const bl of blocks) {
    const hs = bl.map(rowH), total = hs.reduce((a, x) => a + x, 0);
    if (cur.length && used + GAPH + total > space() && total <= H - BOTTOM - M - headH) next();
    // a clear gap between two buildings in the same column (operator, 18 Dec 2026)
    if (cur.length) { cur.push([{ content: '', colSpan: 2, styles: { fillColor: false, lineWidth: 0, minCellHeight: GAPH, cellPadding: 0 } }]); used += GAPH; }
    bl.forEach((r, j) => { if (cur.length && used + hs[j] > space()) next(); cur.push(r); used += hs[j]; });
  }
  if (cur.length) cols.push({ top, rows: cur });
  cols.forEach((c, i) => {
    if (i > 0 && i % 3 === 0) doc.addPage();
    const left = M + (i % 3) * (colW + GAP);
    autoTable(doc, {
      startY: c.top, margin: { left, right: W - left - colW, top: M, bottom: 4 }, tableWidth: colW, theme: 'grid', pageBreak: 'avoid', rowPageBreak: 'avoid',
      head: [['Building Rooms', 'Student Count']], body: c.rows,
      styles: { ...tableStyle, fontSize: FS, cellPadding: PAD, overflow: 'linebreak' }, headStyles: { ...headStyle, fontSize: FS, fillColor: [221, 235, 247], textColor: NAVY, halign: 'center' },
      columnStyles: { 0: { cellWidth: w0 }, 1: { cellWidth: w1 } },
    });
    doc.setPage(doc.getNumberOfPages());
  });
  footer(`Feedback sheet · ${fmtDateDMY(dateISO)}`);
  return doc.output('blob');
}
