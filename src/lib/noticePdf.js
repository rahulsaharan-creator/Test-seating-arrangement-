// Notice board PDF: the "Seating Arrangement" sheet of the seating Excel file, as a PDF for the notice board.
// Two PDFs only (operator, 11 Dec 2026): everyone except the due fee students (monitoring students included), and
// everyone with the due fee students. No PDF per building or floor.
import { naturalCompare } from './engine.js';
import { fmtDateDMY, fmtTime, seatingLayout } from './exporter.js';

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

// One PDF for the whole day: every paper, online and offline together, sorted by roll number, in the columns of the
// Seating Arrangement sheet. keep = which students (e.g. no due fee students).
export function noticePdf(jsPDF, autoTable, data, { dateISO, dayTitle, keep = () => true }) {
  const seen = new Set();
  const rows = data.flatMap((p) => p.rows).filter(keep)
    .filter((st) => { const k = `${st.Roll_Number}|${(st._shifts || []).join('/')}`; return seen.has(k) ? false : seen.add(k); })
    .sort((a, b) => naturalCompare(a.Roll_Number, b.Roll_Number));
  if (!rows.length) return null;
  const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4', compress: true });
  const W = doc.internal.pageSize.getWidth(), M = 10;
  const band = (y, text, { size, bg, h }) => {
    doc.setFillColor(...bg); doc.setDrawColor(...NAVY); doc.setLineWidth(0.5); doc.rect(M, y, W - 2 * M, h, 'FD');
    doc.setFont('helvetica', 'bold'); doc.setFontSize(size); doc.setTextColor(...NAVY);
    doc.text(text, W / 2, y + h / 2, { align: 'center', baseline: 'middle', maxWidth: W - 2 * M - 4 });
    return y + h;
  };
  const on = rows.some((st) => st.Mode === 'Online'), off = rows.some((st) => st.Mode !== 'Online');
  const batches = [...new Set(data.flatMap((p) => String(p.meta.batchesLabel || '').split(', ').filter(Boolean)))];
  let y = band(M, dayTitle || 'Test Seating Arrangement', { size: 15, bg: TITLE_BG, h: 11 });
  y = band(y, `Mode: ${on && off ? 'Online+Offline Test' : on ? 'Online Test' : 'Offline Test'}`, { size: 10, bg: SUB_BG, h: 7 });
  y = band(y, `Batch: ${batches.join(', ')}`, { size: 10, bg: SUB_BG, h: 7 });
  y = band(y, `Date:- ${fmtDateDMY(dateISO)}`, { size: 10, bg: SUB_BG, h: 7 });
  // two side-by-side columns: first half on the left, second half on the right
  const { heads, cells } = seatingLayout(rows);
  const w = heads.length, half = Math.ceil(rows.length / 2);
  const cell = (st) => (st ? cells(st).map((v) => String(v ?? '')) : heads.map(() => ''));
  autoTable(doc, {
    startY: y, margin: { left: M, right: M }, head: [[...heads, '', ...heads]], body: Array.from({ length: half }, (_, i) => [...cell(rows[i]), '', ...cell(rows[i + half])]), theme: 'grid',
    styles: { font: 'helvetica', fontSize: 9, halign: 'center', valign: 'middle', textColor: [51, 51, 51], lineColor: LINE, lineWidth: 0.2, cellPadding: 1.2 },
    headStyles: { fillColor: HEAD_BG, textColor: GREEN, fontStyle: 'bold', fontSize: 9, lineColor: NAVY, lineWidth: 0.4 },
    columnStyles: { [w]: { cellWidth: 4, fillColor: [255, 255, 255], lineWidth: 0 } },
    didParseCell: (d) => { if (d.column.index === w) { d.cell.styles.lineWidth = 0; d.cell.styles.fillColor = [255, 255, 255]; } },
  });
  const n = doc.getNumberOfPages();
  for (let i = 1; i <= n; i++) {
    doc.setPage(i); doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.setTextColor(120);
    doc.text(`${fmtDateDMY(dateISO)} · page ${i} of ${n}`, W / 2, doc.internal.pageSize.getHeight() - 5, { align: 'center' });
  }
  return doc.output('blob');
}
