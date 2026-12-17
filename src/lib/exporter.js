// Builds the output workbook in the same layout as the 4-Nov example sheet.
import { naturalCompare } from './engine.js';

const C = {
  navy: 'FF1E3A5F', green: 'FF14532D', brown: 'FF713F12', text: 'FF333333',
  titleFill: 'FFDBEAFE', subFill: 'FFE0E7FF', headFill: 'FFDCFCE7', totFill: 'FFFEF9C3',
  bTotFill: 'FFE0F2FE', white: 'FFFFFFFF', grey: 'FFE5E7EB',
};
const MARGINS = { left: 0.19685, right: 0.19685, top: 0.19685, bottom: 0.19685, header: 0.19685, footer: 0.19685 };
const fill = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
const thin = { style: 'thin', color: { argb: 'FF9CA3AF' } };
const med = { style: 'medium', color: { argb: 'FF1E3A5F' } };
const box = (s) => ({ top: s, left: s, bottom: s, right: s });
const center = { horizontal: 'center', vertical: 'middle', wrapText: true };

function style(cell, { bold = false, size = 10, color = C.text, bg = C.white, border = thin, align = center } = {}) {
  cell.font = { name: 'Arial', bold, size, color: { argb: color } };
  cell.fill = fill(bg);
  cell.alignment = align;
  if (border) cell.border = box(border);
}
const asNum = (v) => (/^\d+$/.test(String(v)) ? Number(v) : v);
const roomVal = asNum;

export const fmtTime = (hhmm) => {
  if (!hhmm || typeof hhmm !== 'string') return '';
  if (/\b(AM|PM)\b/i.test(hhmm)) return hhmm; // already a 12-hour label ('9:00 AM')
  const [h, m] = hhmm.split(':').map(Number);
  const ap = h >= 12 ? 'PM' : 'AM';
  return `${((h + 11) % 12) + 1}:${String(m).padStart(2, '0')} ${ap}`;
};
// '9:00 AM' -> minutes since midnight (to sort a student's rows by time)
const clock = (t) => { const m = /(\d+):(\d+)\s*(AM|PM)/i.exec(t || ''); return m ? ((Number(m[1]) % 12) + (m[3].toUpperCase() === 'PM' ? 12 : 0)) * 60 + Number(m[2]) : 0; };
const MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];
const parseDate = (iso) => { const [y, m, d] = iso.split('-').map(Number); return { y, m, d }; };
export const fmtDateDMY = (iso) => { const { y, m, d } = parseDate(iso); return `${String(d).padStart(2,'0')}-${String(m).padStart(2,'0')}-${y}`; };
const fmtDateLong = (iso) => { const { m, d } = parseDate(iso); return `${d} ${MONTHS[m - 1]}`; };

// Same text format as the PDFs (operator, 12 Dec 2026): Arial everywhere; main titles bold 14, other title bands
// bold 12, column headings bold 10, rows 10 (totals stay bold)
function textFormat(wb) {
  wb.eachSheet((ws) => ws.eachRow({ includeEmpty: false }, (row) => row.eachCell({ includeEmpty: true }, (c) => {
    const f = c.font || {}, sz = Number(f.size) || 10;
    c.font = { ...f, name: 'Arial', ...(sz >= 14 ? { size: 14, bold: true } : sz >= 12 ? { size: 12, bold: true } : { size: 10 }) };
  })));
  // Data rows alternate light and dark, as in the PDFs: a row is data when none of its cells is bold and none has a
  // coloured fill; each table starts light again after a heading or total row. Empty cells without a border (the gap
  // column) stay white.
  const isWhite = (c) => { const a = c.fill && c.fill.fgColor && c.fill.fgColor.argb; return !a || a === C.white || a === C.grey; };
  wb.eachSheet((ws) => {
    if (ws.name === 'Feedback List') return; // has its own light/dark rows (rooms and their batches together)
    let k = 0;
    ws.eachRow({ includeEmpty: true }, (row) => {
      const cells = []; row.eachCell({ includeEmpty: false }, (c) => cells.push(c));
      const data = cells.length && cells.every((c) => !(c.font && c.font.bold) && isWhite(c));
      if (!data) { k = 0; return; }
      const bg = k++ % 2 ? C.grey : C.white;
      row.eachCell({ includeEmpty: true }, (c) => { if (c.value !== null && c.value !== undefined && c.value !== '' || c.border) c.fill = fill(bg); });
    });
  });
  return wb;
}

function titleRow(ws, row, text, cols, opts) {
  ws.mergeCells(row, 1, row, cols);
  const c = ws.getCell(row, 1);
  c.value = text;
  style(c, opts);
  for (let i = 2; i <= cols; i++) style(ws.getCell(row, i), opts);
}

const labelsOf = (meta) => (meta.slots && meta.slots.length
  ? meta.slots.map((s) => (s.label ? `${s.label}: ` : '') + fmtTime(s.start))
  : (meta.shifts || []).map(fmtTime));
// SMD groups: one per test time ("9:00 AM to 12:00 PM", both shifts when two), seatings at the same time joined,
// only the rooms and labs with students, buildings in the order they are used.
// A multi-day test has no slots or shifts in its meta: each student's own date and times (_date, _shifts, already
// 12-hour labels like '6:00 AM') make the groups, so different dates and times never share a row.
const hhmm = (mins) => `${String(Math.floor(mins / 60)).padStart(2, '0')}:${String(mins % 60).padStart(2, '0')}`;
export function smdTimes(items) {
  const lbl = (m) => (m.slots && m.slots.length ? m.slots.map((x) => (x.end ? `${fmtTime(x.start)} to ${fmtTime(x.end)}` : fmtTime(x.start))).join(' & ') : (m.shifts || []).map(fmtTime).join(' & ')) || m.paper || 'Test';
  const map = new Map();
  const add = (k, make, rows, rooms) => {
    const g = map.get(k) || make();
    g.rows.push(...rows);
    for (const rm of rooms) if (!g.rooms.some((x) => x.building === rm.building && String(x.room) === String(rm.room))) g.rooms.push(rm);
    map.set(k, g);
  };
  for (const it of items) {
    if (!it.rows.length) continue;
    const meta = it.meta || {};
    const byRow = !(meta.slots || []).length && !(meta.shifts || []).length;
    if (byRow) {
      // per-student date and times (multi-day test); rows without either keep the old single group
      const parts = new Map();
      for (const st of it.rows) {
        const sh = (st._shifts || []).filter(Boolean);
        const k = st._date || sh.length ? `@${st._date || ''}|${sh.join(' & ')}` : lbl(meta);
        if (!parts.has(k)) parts.set(k, { sh, date: st._date || '', rows: [] });
        parts.get(k).rows.push(st);
      }
      for (const [k, x] of parts) {
        const mdt = k.startsWith('@');
        add(k, () => (mdt
          ? { time: x.sh.join(' & ') || meta.paper || 'Test', date: x.date, mins: clock(x.sh[0]), start: x.sh.length ? hhmm(clock(x.sh[0])) : '', s1: x.sh[0] || '', s2: x.sh[1] || '', rows: [], rooms: [] }
          : { time: k, start: '', s1: '', s2: '', rows: [], rooms: [] }), x.rows, it.rooms);
      }
      continue;
    }
    const k = lbl(meta);
    const sl = (meta.slots || []).length ? meta.slots.map((x) => x.start) : (meta.shifts || []);
    add(k, () => ({ time: k, start: sl[0] || '', s1: sl[0] ? fmtTime(sl[0]) : '', s2: sl[1] ? fmtTime(sl[1]) : '', rows: [], rooms: [] }), it.rows, it.rooms);
  }
  const has = (rows, rm) => rows.some((st) => st.Building === rm.building && String(st['Room No.']) === String(rm.room));
  // one-day groups: by their zero-padded HH:MM start, as before; multi-day groups: by date, then clock minutes
  const order = (a, b) => String(a.date || '').localeCompare(String(b.date || ''))
    || (a.mins != null && b.mins != null ? a.mins - b.mins : String(a.start).localeCompare(String(b.start)));
  return [...map.values()].sort(order).map((g) => {
    const rooms = g.rooms.filter((rm) => has(g.rows, rm));
    const out = { ...g, rooms, blds: [...new Set(rooms.map((x) => x.building))] };
    delete out.mins;
    if (!out.date) delete out.date;
    return out;
  });
}
// SMD layout (operator, 17 Dec 2026, from their sample sheet): one block per building; a row for each room at each
// time with Date, Shift 1, Shift 2, the students of each paper code and the total; building total; grand total
export function smdBlocks(items, dateISO) {
  const times = smdTimes(items);
  // '2026-12-15' -> '15 Dec'; '' for an empty or odd date
  const short = (iso) => { const [, m, d] = String(iso || '').split('-').map(Number); return MONTHS[m - 1] ? `${d} ${MONTHS[m - 1].slice(0, 3)}` : ''; };
  const day = short(dateISO);
  const blds = [];
  for (const g of times) for (const b of g.blds) if (!blds.includes(b)) blds.push(b);
  return blds.map((b) => ({ b, rows: times.flatMap((g) => g.rooms.filter((r) => r.building === b).map((room) => {
    const occ = g.rows.filter((st) => st.Building === room.building && String(st['Room No.']) === String(room.room));
    return { room: room.room, date: occ[0]?._date ? short(occ[0]._date) : day, s1: g.s1, s2: g.s2, occ };
  })) }));
}
const inRoom = (rows, room) => rows.filter((s) => s.Building === room.building && String(s['Room No.']) === String(room.room));

/** One paper's workbook. meta: { title, dateISO, slots: [{ label, start, end }], batchesLabel, modeLabel } */
// Capacity printed in the sheets is the original one (room.base when the test changed it); the seat layout uses the
// seats really set for the test
const capOf = (room) => Number(room.base ?? room.capacity);

const flat = { horizontal: 'center', vertical: 'middle' }; // no wrap: Excel keeps the row height as set
// "9:00 AM" -> "9AM", "9:30 AM" -> "9:30AM"
const shortTime = (t) => String(t || '').replace(':00', '').replace(/\s+/g, '');
/**
 * Columns of the Seating Arrangement sheet and the notice board PDF (operator, 11 Dec 2026):
 * online only: Reg. No., Room No., Seat No. and the time of each shift (Shift 1, Shift 2), no building;
 * with offline students: Reg. No., Building, Room No., Seat No. and one Time column ("9AM/2PM" for two shifts).
 */
export function seatingLayout(rows) {
  // multi-day test: every student has a date; Reg. No., Date, Room No., Seat No., Paper 1, Paper 2 (12 Dec 2026)
  if (rows.some((st) => st._date)) {
    const two = rows.some((st) => (st._shifts || []).length > 1);
    const times = two ? ['Paper 1', 'Paper 2'] : ['Time'];
    const dm = (iso) => { const [, m, d] = String(iso).split('-').map(Number); return `${d} ${MONTHS[m - 1].slice(0, 3)}`; };
    const bld = rows.some((st) => st.Mode !== 'Online'); // offline rooms need the building
    return { heads: ['Reg. No.', 'Date', ...(bld ? ['Building'] : []), 'Room No.', 'Seat No.', ...times], widths: [9.66, 8, ...(bld ? [9] : []), 10.66, 8, ...times.map(() => 10)],
      cells: (st) => [asNum(st.Roll_Number), dm(st._date), ...(bld ? [st.Building] : []), roomVal(st['Room No.']), st['Seat No.'], ...times.map((_, i) => shortTime((st._shifts || [])[i] || ''))] };
  }
  const offline = rows.some((st) => st.Mode !== 'Online');
  const nShift = Math.max(1, ...rows.map((st) => (st._shifts || []).length));
  if (!offline) {
    const times = nShift > 1 ? Array.from({ length: nShift }, (_, i) => `Shift ${i + 1}`) : ['Time'];
    return { heads: ['Reg. No.', 'Room No.', 'Seat No.', ...times], widths: [9.66, 10.66, 10.11, ...times.map(() => 11)],
      cells: (st) => [asNum(st.Roll_Number), roomVal(st['Room No.']), st['Seat No.'], ...times.map((_, i) => (st._shifts || [])[i] || '')] };
  }
  return { heads: ['Reg. No.', 'Building', 'Room No.', 'Seat No.', 'Time'], widths: [9.66, 10.55, 10.66, 10.11, 12],
    cells: (st) => [asNum(st.Roll_Number), st.Building, roomVal(st['Room No.']), st['Seat No.'], (st._shifts || []).map(shortTime).join('/')] };
}

export function buildWorkbook(ExcelJS, result, meta) {
  return buildWorkbookAll(ExcelJS, [{ result, meta }], { dateISO: meta.dateISO, dayTitle: meta.title });
}

/**
 * One workbook for every paper of the day. items: [{ result, meta }] (meta.paper = paper name); day: { dateISO, dayTitle }.
 * With several papers each sheet has a Paper column or one block per paper.
 */
export function buildWorkbookAll(ExcelJS, items, day) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Seating Arrangement Automation';
  const many = items.length > 1;
  const P = items.map(({ result, meta }) => ({
    meta, result, name: meta.paper || meta.title,
    rows: result.assigned.slice().sort((a, b) => naturalCompare(a.Roll_Number, b.Roll_Number)),
    rooms: result.usedRooms, shiftLabels: labelsOf(meta), shiftStarts: (meta.slots && meta.slots.length ? meta.slots.map((x) => x.start) : meta.shifts || []).filter(Boolean),
  }));
  const dateISO = day.dateISO || items[0]?.meta.dateISO;
  const dateVal = (() => { const { y, m, d } = parseDate(dateISO); return new Date(Date.UTC(y, m - 1, d)); })();
  const shiftCols = Array.from({ length: Math.max(2, ...P.flatMap((p) => p.rows.map((x) => (x._shifts || p.shiftLabels).length))) }, (_, i) => `Shift ${i + 1}`);
  const paperCol = many || P.some((p) => p.rows.some((x) => x.Paper)) ? ['Paper'] : [];
  const head = (ws, row, labels, opts = { bold: true, size: 11, color: C.green, bg: C.headFill, border: med }) => labels.forEach((h, i) => { const c = ws.getCell(row, i + 1); c.value = h; style(c, opts); });

  // ---------- Raw_Data
  {
    const ws = wb.addWorksheet('Raw_Data');
    // Building, Room No. and the students in it (operator, 11 Dec 2026: no Paper and no Seating Capacity column)
    ws.columns = [{ width: 12 }, { width: 12 }, { width: 18 }];
    head(ws, 1, ['Building', 'Room No.', 'Students Allotted']);
    let r = 2;
    for (const p of P) for (const room of p.rooms) {
      [room.building, roomVal(room.room), room.used].forEach((v, j) => { const c = ws.getCell(r, j + 1); c.value = v; style(c); });
      r++;
    }
    ws.views = [{ state: 'frozen', ySplit: 1 }];
  }

  // ---------- Student_list (the main sheet: every student of every paper)
  {
    const ws = wb.addWorksheet('Student_list');
    // no Paper column; the SMD paper code in "Paper code" (operator, 11 Dec 2026)
    const heads = ['Roll_Number', 'Student_Name', 'Gender', 'Course', 'Batch', 'Medium', 'Date', ...shiftCols, 'Building', 'Room No.', 'Seat No.', 'Paper code', 'Mode', 'Flag'];
    ws.columns = heads.map((h) => ({ header: h, key: h, width: h === 'Student_Name' ? 30 : h === 'Paper' ? 24 : 12 }));
    ws.getRow(1).eachCell((c) => style(c, { bold: true, size: 11, color: C.green, bg: C.headFill }));
    const all = P.flatMap((p) => p.rows.map((r) => ({ r, p }))).sort((a, b) => naturalCompare(a.r.Roll_Number, b.r.Roll_Number));
    for (const { r, p } of all) {
      ws.addRow({
        ...r, Roll_Number: asNum(r.Roll_Number), Date: dateVal, 'Paper code': r.CB,
        ...Object.fromEntries(shiftCols.map((c, i) => [c, (r._shifts || p.shiftLabels)[i] || ''])), 'Room No.': roomVal(r['Room No.']),
      });
    }
    ws.getColumn('Date').numFmt = 'dd-mm-yyyy';
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: heads.length } };
    ws.views = [{ state: 'frozen', ySplit: 1 }];
  }

  // ---------- Seating Arrangement (two side-by-side columns, sorted by roll number; one block per paper)
  // Two sheets, as in the 22 Nov Impulse sheet: "Seating Arrangement" leaves out the due fee students,
  // "Seating Arrangement (All)" has everyone (due fee, monitoring and all others).
  const seatingSheet = (sheetName, keep) => {
    const ws = wb.addWorksheet(sheetName);
    // One list for the whole day (operator, 21 Nov 2026): every paper, online and offline together, sorted by roll number.
    // Papers at different times (2 Dec 2026): a Time column shows when each student sits; a student with two papers at
    // different times gets one row per time (each with its own seat).
    const timeOf = (st) => (st._shifts || []).join(' / ');
    const lay = seatingLayout(P.flatMap((p) => p.rows).filter(keep));
    const seen = new Set();
    const rows = P.flatMap((p) => p.rows).filter(keep).filter((st) => { const k = `${st.Roll_Number}|${timeOf(st)}`; return seen.has(k) ? false : seen.add(k); })
      .sort((a, b) => naturalCompare(a.Roll_Number, b.Roll_Number) || clock(a._shifts?.[0]) - clock(b._shifts?.[0]));
    const { heads, widths, cells } = lay;
    const w = heads.length, last = 2 * w + 1;
    ws.columns = [...widths, 10.78, ...widths].map((x) => ({ width: x }));
    const on = rows.some((st) => st.Mode === 'Online'), off = rows.some((st) => st.Mode !== 'Online');
    const modeLabel = on && off ? 'Online+Offline Test' : on ? 'Online Test' : 'Offline Test';
    const batches = [...new Set(P.flatMap((p) => String(p.meta.batchesLabel || '').split(', ').filter(Boolean)))];
    let r = 1;
    titleRow(ws, r, day.dayTitle || P[0]?.meta.title || 'Seating Arrangement', last, { bold: true, size: 22, color: C.navy, bg: C.titleFill, border: med });
    ws.getRow(r).height = 24; r++;
    ws.getRow(r).height = 23.85; titleRow(ws, r++, `Mode: ${modeLabel}`, last, { bold: true, size: 13, color: C.navy, bg: C.subFill, border: med });
    ws.getRow(r).height = 23.85; titleRow(ws, r++, `Batch: ${batches.join(', ')}`, last, { bold: true, size: 12, color: C.navy, bg: C.bTotFill, border: med });
    const left = { horizontal: 'left', vertical: 'middle', wrapText: true };
    // only the date of the paper (the times are in the columns)
    titleRow(ws, r, `Date:- ${fmtDateDMY(dateISO)}`, last, { bold: true, size: 12, color: C.navy, bg: C.bTotFill, border: med, align: left });
    ws.getRow(r).height = 23.85; r++;
    ws.getRow(r).height = 19.8;
    heads.forEach((h, k) => {
      [k + 1, k + w + 2].forEach((col) => { const c = ws.getCell(r, col); c.value = h; style(c, { bold: true, size: 11, color: C.green, bg: C.headFill, border: med }); });
    });
    r++;
    const half = Math.ceil(rows.length / 2);
    for (let k = 0; k < half; k++) {
      [[rows[k], 1], [rows[k + half], w + 2]].forEach(([st, col]) => {
        if (!st) return;
        cells(st).forEach((v, jj) => { const c = ws.getCell(r + k, col + jj); c.value = v; style(c); });
      });
    }
    ws.pageSetup = { orientation: 'portrait', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: MARGINS, printTitlesRow: '5:5' };
  };
  seatingSheet('Seating Arrangement', (st) => st.Flag !== 'Due fee');
  // with due fee students only when the planner has due fee students in this seating
  if (P.some((p) => p.rows.some((st) => st.Flag === 'Due fee'))) seatingSheet('Seating Arrangement (All)', () => true);

  // ---------- Attendance: one sheet, a block per paper and room, each on its own page. A paper sat in two shifts has
  // one block per room with a signature column for each shift (the students keep the same seat).
  {
    const most = Math.max(1, ...P.map((p) => {
      const n = {}; for (const sl of p.meta.slots || []) n[sl.paper || ''] = (n[sl.paper || ''] || 0) + 1;
      return Math.max(1, ...Object.values(n));
    }));
    // named as in the 22 Nov Impulse sheet: Attendance_2Shift when a paper is sat in two shifts
    const ws = wb.addWorksheet(most > 1 ? `Attendance_${most}Shift` : 'Attendance');
    ws.columns = [{ width: 9.66 }, { width: 38.3 }, { width: 9.11 }, ...Array.from({ length: most }, (_, i) => ({ width: most > 1 ? (i ? 20.66 : 20.3) : 40.5 }))];
    let r = 1;
    for (const p of P) {
      // Shifts grouped by paper (slots carry the paper name when a test has several papers)
      const groups = [];
      p.shiftStarts.map(fmtTime).forEach((label, si) => {
        const paper = (p.meta.slots || [])[si]?.paper;
        const g = groups.find((x) => x.paper === paper);
        if (g) g.labels.push(label); else groups.push({ paper, labels: [label] });
      });
      for (const g of groups) for (const room of p.rooms) {
        const occ = inRoom(p.rows, room).filter((s) => !g.paper || s.Paper === g.paper).sort((a, b) => a['Seat No.'] - b['Seat No.']);
        if (g.paper && !occ.length) continue;
        const ncol = 3 + g.labels.length;
        titleRow(ws, r++, `${room.building}  |  Room ${room.room}  |  ${fmtDateLong(dateISO)}  |  ${g.labels.join(' & ')}  (${occ.length} students)`, ncol,
          { bold: true, size: 12, color: C.navy, bg: C.titleFill, align: flat });
        ws.getRow(r - 1).height = 21.75;
        head(ws, r, ['Reg. No.', 'Student Name', 'Seat No.', ...g.labels.map((l) => `Signature  (${l})`)], { bold: true, size: 11, color: C.green, bg: C.headFill, align: flat });
        ws.getRow(r++).height = 19.8;
        occ.forEach((s, k) => {
          const bg = k % 2 ? C.grey : C.white;
          [asNum(s.Roll_Number), s.Student_Name, s['Seat No.'], ...g.labels.map(() => null)].forEach((v, j) => { const c = ws.getCell(r, j + 1); c.value = v; style(c, { color: 'FF000000', bg, align: j === 1 ? { horizontal: 'left', vertical: 'middle' } : flat }); });
          ws.getRow(r).height = 16.8;
          r++;
        });
        titleRow(ws, r, `Total: ${occ.length} students`, ncol, { bold: true, color: C.brown, bg: C.totFill, align: { horizontal: 'right', vertical: 'middle' } });
        ws.getRow(r).height = 16.8;
        ws.getRow(r).addPageBreak();
        r += 3;
      }
    }
    ws.pageSetup = { orientation: 'portrait', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: MARGINS };
  }

  // ---------- SMD: block per building, a row per room per time (Date, Shift 1, Shift 2), students per paper code
  {
    const ws = wb.addWorksheet('SMD');
    const phases = [...new Set(P.flatMap((p) => p.rows.map((x) => x.CB)))].filter(Boolean).sort(naturalCompare);
    const ncol = 6 + phases.length;
    ws.columns = [{ width: 12 }, { width: 12 }, { width: 10 }, { width: 11 }, { width: 11 }, ...phases.map(() => ({ width: 11 })), { width: 13 }];
    let r = 1;
    const grand = phases.map(() => 0);
    const totRow = (label, nums, all, o) => {
      [label, null, null, null, null, ...nums, all].forEach((v, j) => { const c = ws.getCell(r, j + 1); if (v != null) c.value = v; style(c, o); });
      ws.mergeCells(r, 1, r, 5);
      r++;
    };
    for (const blk of smdBlocks(P.map((p) => ({ meta: p.meta, rows: p.rows, rooms: p.rooms })), dateISO)) {
      titleRow(ws, r++, `🏢  ${blk.b}`, ncol, { bold: true, size: 12, color: C.navy, bg: C.titleFill });
      head(ws, r++, ['Building', 'Room No.', 'Date', 'Shift 1', 'Shift 2', ...phases, 'Grand Total']);
      const bt = phases.map(() => 0);
      for (const x of blk.rows) {
        const counts = phases.map((c) => x.occ.filter((st) => st.CB === c).length);
        counts.forEach((n, i) => { bt[i] += n; });
        [blk.b, roomVal(x.room), x.date, x.s1, x.s2 || null, ...counts.map((n) => n || null), x.occ.length].forEach((v, j) => { const c = ws.getCell(r, j + 1); c.value = v; style(c); });
        r++;
      }
      totRow(`${blk.b} Total`, bt, bt.reduce((a, n) => a + n, 0), { bold: true, color: C.navy, bg: C.bTotFill, border: med });
      bt.forEach((n, i) => { grand[i] += n; });
      r++;
    }
    totRow('Grand Total', grand, grand.reduce((a, n) => a + n, 0), { bold: true, size: 11, color: C.navy, bg: C.subFill, border: med });
  }

  // ---------- Feedback List: per building, each room, and the batches in it with their student count
  {
    const ws = wb.addWorksheet('Feedback List');
    ws.columns = [{ width: 20 }, { width: 18.7 }];
    let r = 1;
    const put = (a, b, o) => { [a, b].forEach((v, jj) => { const c = ws.getCell(r, jj + 1); c.value = v; style(c, o); }); r++; };
    put('Building Rooms', 'Student Count', { bold: true, size: 11, color: C.navy, bg: 'FFDDEBF7' });
    let zebra = 0;
    const leftIn = { horizontal: 'left', vertical: 'middle', indent: 1 };
    for (const p of P) {
      if (many) put(p.name, p.rows.length, { bold: true, size: 11, color: C.white, bg: C.navy, align: leftIn });
      for (const b of [...new Set(p.rooms.map((x) => x.building))]) {
        const inB = p.rows.filter((st) => st.Building === b);
        put(b, inB.length, { bold: true, size: 11, color: C.navy, bg: 'FFE0F2FE', align: leftIn });
        for (const room of p.rooms.filter((x) => x.building === b)) {
          const occ = inRoom(p.rows, room);
          if (!occ.length) continue;
          put(roomVal(room.room), occ.length, { bold: true, bg: zebra++ % 2 ? C.grey : C.white, align: { horizontal: 'left', vertical: 'middle' } });
          const byBatch = {};
          occ.forEach((st) => { byBatch[st.Batch] = (byBatch[st.Batch] || 0) + 1; });
          for (const bt of Object.keys(byBatch).sort(naturalCompare)) put(bt, byBatch[bt], { bg: zebra++ % 2 ? C.grey : C.white, align: { horizontal: 'left', vertical: 'middle' } });
        }
      }
    }
    ws.views = [{ state: 'frozen', ySplit: 1 }];
  }

  // ---------- Master_List: building entrance display (notice board), every paper on one sheet
  noticeBoard(wb.addWorksheet('Master_List'), P.map((p) => ({ title: p.meta.title, rows: p.rows, rooms: p.rooms, shiftLabels: p.shiftLabels })), { dateISO, dayTitle: day.dayTitle });

  // ---------- Not_Seated (only when someone could not get a seat)
  const unseated = P.flatMap((p) => p.result.unseated.map((s) => ({ ...s, Paper: p.name })));
  if (unseated.length) {
    const ws = wb.addWorksheet('Not_Seated');
    ws.columns = ['Roll_Number', 'Student_Name', 'Batch', 'Course', ...paperCol, 'Reason'].map((h) => ({ header: h, key: h, width: h === 'Student_Name' || h === 'Paper' ? 30 : 14 }));
    ws.getRow(1).eachCell((c) => style(c, { bold: true, color: C.brown, bg: C.totFill }));
    unseated.forEach((s) => ws.addRow({ ...s, Reason: s.Reason || 'No seat available' }));
  }

  return textFormat(wb);
}

// Notice board: one sheet per building entrance, rooms with roll-number ranges. With several papers,
// each paper is a section on the same sheet (Operations prints one notice board for the day).
function noticeBoard(ws, papers, meta) {
  ws.columns = [{ width: 12 }, { width: 11 }, { width: 11 }, { width: 12 }, { width: 15 }, { width: 15 }, { width: 30 }];
  const many = papers.length > 1;
  titleRow(ws, 1, `${many ? meta.dayTitle || 'Test' : papers[0]?.title || meta.dayTitle || 'Test'} — NOTICE BOARD`, 7, { bold: true, size: 16, color: C.navy, bg: C.titleFill, border: med });
  titleRow(ws, 2, `Date: ${fmtDateDMY(meta.dateISO)}${many ? '' : `   Time: ${(papers[0]?.shiftLabels || []).join(' & ')}`}   —   Students check Room No. & Seat No. here`, 7,
    { bold: true, size: 11, color: C.navy, bg: C.subFill });
  let r = 4;
  for (const p of papers) {
    if (many) { titleRow(ws, r++, `${p.title}  |  ${p.shiftLabels.join(' & ')}`, 7, { bold: true, size: 13, color: C.white, bg: C.navy }); }
    for (const b of [...new Set(p.rooms.map((x) => x.building))]) {
      titleRow(ws, r++, b, 7, { bold: true, size: 12, color: C.navy, bg: C.titleFill });
      ['Building', 'Room No.', 'Strength', 'Allotted', 'Reg. No. From', 'Reg. No. To', 'Batches'].forEach((h, i) => { const c = ws.getCell(r, i + 1); c.value = h; style(c, { bold: true, color: C.green, bg: C.headFill }); });
      r++;
      for (const room of p.rooms.filter((x) => x.building === b)) {
        const occ = p.rows.filter((s) => s.Building === b && String(s['Room No.']) === String(room.room)).sort((x, y) => naturalCompare(x.Roll_Number, y.Roll_Number));
        const batches = [...new Set(occ.map((s) => s.Batch))].sort().join(', ');
        [b, roomVal(room.room), capOf(room), occ.length, asNum(occ[0]?.Roll_Number), asNum(occ[occ.length - 1]?.Roll_Number), batches]
          .forEach((v, j) => { const c = ws.getCell(r, j + 1); c.value = v ?? null; style(c); });
        r++;
      }
      r++;
    }
    r++;
  }
}

/** One workbook with a single notice board for every paper of the day. items: [{ result, meta }] */
export function buildNoticeBoard(ExcelJS, items, dayMeta) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Seating Arrangement Automation';
  const papers = items.filter((x) => x.result.assigned.length).map(({ result, meta }) => ({
    title: meta.title,
    rows: result.assigned,
    rooms: result.usedRooms,
    shiftLabels: (meta.slots || []).map((s) => (s.label ? `${s.label}: ` : '') + fmtTime(s.start)),
  }));
  noticeBoard(wb.addWorksheet('Notice_Board'), papers, dayMeta);
  return textFormat(wb);
}

export { style, titleRow, textFormat, C, med, fill, asNum, roomVal, MONTHS };
