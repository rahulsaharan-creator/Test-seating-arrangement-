// Excel file of a multi-day online test (MDT): Student_list, Seating Arrangement, Attendance per paper (Paper 2 on its
// own sheet, same seats), SMD and Allocation_Report. Same look as the one-day file (Arial, bands, light/dark rows).
import { naturalCompare } from './engine.js';
import { style, titleRow, textFormat, C, med, asNum, roomVal, MONTHS, seatingLayout, fmtDateDMY } from './exporter.js';

const flat = { horizontal: 'center', vertical: 'middle' };
const left = { horizontal: 'left', vertical: 'middle' };
const dLong = (iso) => { const [, m, d] = iso.split('-').map(Number); return `${d} ${MONTHS[m - 1]}`; };
const clock = (t) => { const m = /(\d+):(\d+)\s*(AM|PM)/i.exec(t || ''); return m ? ((Number(m[1]) % 12) + (m[3].toUpperCase() === 'PM' ? 12 : 0)) * 60 + Number(m[2]) : 0; };
const modeOf = (rs) => { const on = rs.some((x) => x.Mode === 'Online'), off = rs.some((x) => x.Mode !== 'Online'); return on && off ? 'Online+Offline Test' : on ? 'Online Test' : 'Offline Test'; };
const byRoll = (a, b) => naturalCompare(String(a.Roll_Number), String(b.Roll_Number));
const byLab = (labs) => (a, b) => labs.findIndex((l) => l.room === a) - labs.findIndex((l) => l.room === b);

function headRow(ws, r, labels) {
  labels.forEach((h, i) => { const c = ws.getCell(r, i + 1); c.value = h; style(c, { bold: true, size: 11, color: C.green, bg: C.headFill, border: med, align: flat }); });
}
function dataRow(ws, r, values, aligns = {}) {
  values.forEach((v, i) => { const c = ws.getCell(r, i + 1); c.value = v; style(c, { align: aligns[i] || flat }); });
}

/**
 * d: { rows: seated students (with CB = paper code), unseated, report, dates, papers: 1|2, title, batchesLabel, labs }
 */
export function buildWorkbookMdt(ExcelJS, d) {
  const wb = new ExcelJS.Workbook();
  const two = Number(d.papers) === 2;
  const rows = d.rows.slice().sort(byRoll);
  const unseated = d.unseated || [];
  const labOrder = byLab(d.labs || []);

  // ---- Student_list
  {
    const ws = wb.addWorksheet('Student_list');
    const heads = ['Roll_Number', 'Student_Name', 'Gender', 'Course', 'Batch', 'Date', 'Paper 1 time', ...(two ? ['Paper 2 time'] : []), 'Building', 'Room / lab', 'Seat No.', 'Mode', 'Paper code', 'Flag'];
    headRow(ws, 1, heads);
    rows.forEach((s, i) => dataRow(ws, i + 2, [asNum(s.Roll_Number), s.Student_Name, s.Gender, s.Course, s.Batch, fmtDateDMY(s._date), s.Paper_1_Time, ...(two ? [s.Paper_2_Time] : []), s.Building, s['Room No.'], s['Seat No.'], s.Mode, s.CB || '', s.Flag || ''], { 1: left }));
    ws.columns.forEach((c, i) => { c.width = [12, 28, 9, 12, 9, 12, 12, 12, 10, 12, 9, 9, 12, 12][i] || 12; });
    ws.views = [{ state: 'frozen', ySplit: 1 }];
  }

  // ---- Seating Arrangement: everyone by roll number, two columns side by side
  {
    const ws = wb.addWorksheet('Seating Arrangement');
    const { heads, widths, cells } = seatingLayout(rows);
    const w = heads.length, last = w * 2 + 1;
    let r = 1;
    titleRow(ws, r, d.title, last, { bold: true, size: 14, color: C.navy, bg: C.titleFill, border: med }); ws.getRow(r++).height = 24;
    titleRow(ws, r, `Mode: ${modeOf(rows)} (multi-day)`, last, { bold: true, size: 12, color: C.navy, bg: C.subFill, border: med }); ws.getRow(r++).height = 23.85;
    titleRow(ws, r, `Batch: ${d.batchesLabel}`, last, { bold: true, size: 12, color: C.navy, bg: C.bTotFill, border: med }); ws.getRow(r++).height = 23.85;
    titleRow(ws, r, `Dates:- ${d.dates.map(fmtDateDMY).join(', ')}`, last, { bold: true, size: 12, color: C.navy, bg: C.bTotFill, border: med, align: left }); ws.getRow(r++).height = 23.85;
    heads.forEach((h, k) => [k + 1, k + w + 2].forEach((col) => { const c = ws.getCell(r, col); c.value = h; style(c, { bold: true, size: 11, color: C.green, bg: C.headFill, border: med }); }));
    ws.getRow(r++).height = 19.8;
    const half = Math.ceil(rows.length / 2);
    for (let i = 0; i < half; i++, r++) {
      [rows[i], rows[i + half]].forEach((st, side) => { if (!st) return; cells(st).forEach((v, k) => { const c = ws.getCell(r, side * (w + 1) + k + 1); c.value = v; style(c, { align: flat }); }); });
    }
    [...widths, 2, ...widths].forEach((x, i) => { ws.getColumn(i + 1).width = x; });
    ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '5:5' };
  }

  // ---- Attendance: one sheet per paper; per date, per time, per lab
  for (const pn of two ? [1, 2] : [1]) {
    const ws = wb.addWorksheet(two ? `Attendance_Paper${pn}` : 'Attendance');
    const key = pn === 1 ? 'Paper_1_Time' : 'Paper_2_Time';
    let r = 1;
    for (const date of d.dates) {
      const day = rows.filter((s) => s._date === date);
      const times = [...new Set(day.map((s) => s[key]).filter(Boolean))].sort((a, b) => clock(a) - clock(b));
      for (const t of times) {
        const at = day.filter((s) => s[key] === t);
        const labs = [...new Set(at.map((s) => s['Room No.']))].sort(labOrder);
        for (const lab of labs) {
          const occ = at.filter((s) => s['Room No.'] === lab).sort((a, b) => a['Seat No.'] - b['Seat No.']);
          titleRow(ws, r, `${occ[0].Building}  |  ${lab}  |  ${dLong(date)}  |  Paper ${pn} · ${t}  (${occ.length} students)`, 4, { bold: true, size: 12, color: C.navy, bg: C.titleFill, align: flat });
          ws.getRow(r++).height = 21.75;
          headRow(ws, r, ['Reg. No.', 'Student Name', 'Seat No.', `Signature (${t})`]); ws.getRow(r++).height = 19.8;
          for (const s of occ) { dataRow(ws, r, [asNum(s.Roll_Number), s.Student_Name, s['Seat No.'], ''], { 1: left }); ws.getRow(r++).height = 16.8; }
          titleRow(ws, r, `Total: ${occ.length} students`, 4, { bold: true, color: C.brown, bg: C.totFill, align: { horizontal: 'right', vertical: 'middle' } });
          ws.getRow(r).height = 16.8; r += 2;
        }
      }
    }
    [12, 30, 10, 22].forEach((x, i) => { ws.getColumn(i + 1).width = x; });
    ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
  }

  // ---- SMD: per date, students per lab and slot by paper code
  {
    const ws = wb.addWorksheet('SMD');
    const codes = [...new Set(rows.map((s) => s.CB).filter(Boolean))].sort(naturalCompare);
    const ncol = 3 + codes.length + 1;
    let r = 1;
    const grand = codes.map(() => 0);
    for (const date of d.dates) {
      const day = rows.filter((s) => s._date === date);
      if (!day.length) continue;
      titleRow(ws, r++, `${dLong(date)}`, ncol, { bold: true, size: 12, color: C.navy, bg: C.titleFill });
      headRow(ws, r++, ['Room / lab', 'Building', 'Time', ...codes, 'Total']);
      const groups = [...new Set(day.map((s) => `${s['Room No.']}|${s._shifts.join(' + ')}`))].sort((a, b) => labOrder(a.split('|')[0], b.split('|')[0]) || clock(a.split('|')[1]) - clock(b.split('|')[1]));
      const dt = codes.map(() => 0);
      for (const g of groups) {
        const [lab, time] = g.split('|');
        const occ = day.filter((s) => s['Room No.'] === lab && s._shifts.join(' + ') === time);
        const n = codes.map((c) => occ.filter((s) => s.CB === c).length);
        n.forEach((x, i) => { dt[i] += x; grand[i] += x; });
        dataRow(ws, r++, [lab, occ[0].Building, time, ...n.map((x) => x || ''), occ.length]);
      }
      [`${dLong(date)} Total`, '', '', ...dt, day.length].forEach((v, j) => { const c = ws.getCell(r, j + 1); c.value = v; style(c, { bold: true, color: C.navy, bg: C.bTotFill, border: med }); });
      r += 2;
    }
    ['Grand Total', '', '', ...grand, rows.length].forEach((v, j) => { const c = ws.getCell(r, j + 1); c.value = v; style(c, { bold: true, size: 12, color: C.navy, bg: C.subFill, border: med }); });
    ws.getColumn(1).width = 14; ws.getColumn(2).width = 10; ws.getColumn(3).width = 20;
    for (let i = 4; i <= ncol; i++) ws.getColumn(i).width = 11;
  }

  // ---- Allocation_Report
  {
    const ws = wb.addWorksheet('Allocation_Report');
    const rep = d.report || { splits: [], over: [], totals: [] };
    let r = 1;
    const band = (text) => { titleRow(ws, r, text, 8, { bold: true, size: 12, color: C.navy, bg: C.titleFill, border: med, align: left }); ws.getRow(r++).height = 21.75; };
    titleRow(ws, r, `${d.title} · Allocation report`, 8, { bold: true, size: 14, color: C.navy, bg: C.titleFill, border: med }); ws.getRow(r++).height = 24; r++;
    band('Summary');
    for (const [k, v] of [['Students in the test', rows.length + unseated.length], ['Seated', rows.length], ['Not seated', unseated.length], ...(rep.over.length ? [['Lab slots above working systems', rep.over.length]] : []), ['Batches split over labs or dates', rep.splits.length]]) dataRow(ws, r++, [k, v], { 0: left });
    r++;
    band(`Not seated (${unseated.length})`);
    if (unseated.length) { headRow(ws, r++, ['Roll_Number', 'Student_Name', 'Gender', 'Batch', 'Reason']); for (const s of unseated.slice().sort(byRoll)) dataRow(ws, r++, [asNum(s.Roll_Number), s.Student_Name, s.Gender, s.Batch, s.Reason], { 1: left, 4: left }); } else dataRow(ws, r++, ['Every student has a seat.'], { 0: left });
    r++;
    if (rep.over.length) {
      band(`Labs above working systems (${rep.over.length})`);
    if (rep.over.length) { headRow(ws, r++, ['Date', 'Time', 'Building', 'Lab', 'Working systems', 'Seated', 'Over by', 'Limit']); for (const o of rep.over) dataRow(ws, r++, [fmtDateDMY(o.date), o.slots, o.building, roomVal(o.lab), o.working, o.seated, o.over, o.limit]); } else dataRow(ws, r++, ['No lab above its working systems.'], { 0: left });
    r++;
    }
    band(`Rule breaks (${rep.splits.length})`);
    if (rep.splits.length) for (const t of rep.splits) dataRow(ws, r++, [t], { 0: left }); else dataRow(ws, r++, ['None: every batch is in one lab on one date.'], { 0: left });
    r++;
    band('Seats per date, time and room');
    headRow(ws, r++, ['Date', 'Time', 'Type', 'Building', 'Room / lab', 'Seats', 'Seated', 'Girls allowed']);
    for (const t of rep.totals) dataRow(ws, r++, [fmtDateDMY(t.date), t.slots, t.kind, t.building, roomVal(t.lab), t.working, t.seated, t.girls ? 'Yes' : 'No']);
    [14, 20, 10, 10, 12, 15, 9, 13].forEach((x, i) => { ws.getColumn(i + 1).width = x; });
  }
  return textFormat(wb);
}
