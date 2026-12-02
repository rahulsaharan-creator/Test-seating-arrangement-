// Excel output check with made-up students. Run: node tests/export.mjs
import fs from 'fs';
import ExcelJS from 'exceljs';
import defaults from '../src/data/defaults.json' with { type: 'json' };
import { allocate } from '../src/lib/engine.js';
import { buildWorkbook, buildWorkbookAll, buildNoticeBoard } from '../src/lib/exporter.js';
let fails = 0; const ok = (c, m) => { console.log(`${c ? 'ok  ' : 'FAIL'} - ${m}`); if (!c) fails++; };
const mk = (n, batch, start) => Array.from({ length: n }, (_, i) => ({ Roll_Number: String(start + i), Student_Name: `Demo ${start + i}`, Gender: i % 3 ? 'Male' : 'Female', Course: 'Demo', Batch: batch, Medium: 'Hindi' }));
const order = ['GP', 'M1', 'M2'];
const cfg = { rooms: defaults.rooms, labs: defaults.labs, buildingOrder: order, girlsOk: { M2: false }, flags: { 1000: 'Monitoring' }, pins: { Monitoring: ['GP|1'] }, cbOf: { XA1: 'Group A' }, seed: 4 };
const p1 = allocate([...mk(300, 'XA1', 1000), ...mk(200, 'XA2', 2000)], { ...cfg, batchMode: { XA2: 'Online' } });
const taken = Object.fromEntries(p1.usedRooms.map((r) => [`${r.building}|${r.room}`, r.taken + r.used]));
const p2 = allocate(mk(250, 'ZB1', 5000), { ...cfg, taken, seed: 5 });
const meta1 = { title: 'Demo - Paper 1', dateISO: '2026-11-15', shifts: ['07:00', '10:30'], slots: [{ label: 'Shift 1', start: '07:00', end: '10:00' }, { label: 'Shift 2', start: '10:30', end: '13:30' }], batchesLabel: 'XA', modeLabel: 'Offline + Online Test' };
const meta2 = { ...meta1, title: 'Demo - Paper 2', slots: [{ label: '', start: '08:00', end: '11:00' }] };
const wb = buildWorkbook(ExcelJS, p1, meta1);
const names = wb.worksheets.map((w) => w.name);
// Two shifts: one attendance block per room (not one per shift), with a signature column for each shift
let blocks = 0, sigCols = 0; wb.worksheets.find((w) => w.name.startsWith('Attendance')).eachRow((r) => { const v = String(r.getCell(1).value || ''); if (v.includes('Room') && v.includes('7:00 AM') && v.includes('10:30 AM')) blocks++; if (r.getCell(1).value === 'Reg. No.') sigCols = Math.max(sigCols, r.values.filter((x) => String(x).startsWith('Signature')).length); });
ok(blocks === p1.usedRooms.length && sigCols === 2, `two shifts: one attendance block per room (${blocks} for ${p1.usedRooms.length} rooms) with 2 signature columns (${names.join(', ')})`);
const sl = wb.getWorksheet('Student_list'); const head = sl.getRow(1).values;
ok(head.includes('Flag'), 'Student_list has a Flag column');
const smd = wb.getWorksheet('SMD'); let sawGroup = false; smd.eachRow((r) => { if (r.values.includes('Group A')) sawGroup = true; });
ok(sawGroup, 'SMD sheet uses the batch group "Group A"');
ok(p2.assigned.every((s) => !p1.assigned.some((t) => t.Building === s.Building && t['Room No.'] === s['Room No.'] && t['Seat No.'] === s['Seat No.'])), 'overlapping paper never reuses a seat');
const nb = buildNoticeBoard(ExcelJS, [{ result: p1, meta: meta1 }, { result: p2, meta: meta2 }], { dateISO: '2026-11-15', dayTitle: 'Demo test' });
let sections = 0; nb.getWorksheet('Notice_Board').eachRow((r) => { if (String(r.getCell(1).value || '').startsWith('Demo - Paper')) sections++; });
ok(sections === 2, 'one notice board with both papers');
const all = buildWorkbookAll(ExcelJS, [{ result: p1, meta: { ...meta1, paper: 'Paper 1' } }, { result: p2, meta: { ...meta2, paper: 'Paper 2' } }], { dateISO: '2026-11-15', dayTitle: 'Demo test' });
const sl2 = all.getWorksheet('Student_list');
ok(sl2.rowCount - 1 === p1.assigned.length + p2.assigned.length && sl2.getRow(1).values.includes('Paper'), 'one workbook: Student_list has every student of both papers and a Paper column');
ok(all.worksheets.filter((w) => w.name.startsWith('Attendance')).length === 1, 'one workbook: a single Attendance sheet');
fs.mkdirSync('tests/out', { recursive: true });
await wb.xlsx.writeFile('tests/out/demo_paper1.xlsx'); await nb.xlsx.writeFile('tests/out/demo_notice_board.xlsx'); await all.xlsx.writeFile('tests/out/demo_all_papers.xlsx');
// Capacity changed for one test: the sheets show the original capacity and the students seated
{
  const rooms = defaults.rooms.map((r) => (r.building === 'GP' && String(r.room) === '1' ? { ...r, base: Number(r.capacity), capacity: Number(r.capacity) + 5 } : r));
  const pr = allocate(mk(60, 'XA1', 1), { ...cfg, rooms, flags: {}, pins: {} });
  const w = buildWorkbook(ExcelJS, pr, meta2);
  const room = pr.usedRooms.find((r) => r.building === 'GP' && String(r.room) === '1');
  let row = null; w.getWorksheet('Raw_Data').eachRow((r) => { if (r.getCell(1).value === 'GP' && String(r.getCell(2).value) === '1') row = r; });
  ok(room && row && row.getCell(3).value === room.base && row.getCell(4).value === room.used, `Raw_Data shows the original capacity ${room?.base} and ${room?.used} seated (test used ${room?.capacity} seats)`);
}
// Papers at different times: the day list has a Time column, one row per student per time
{
  const a = allocate(mk(40, 'TA1', 7000).map((x) => ({ ...x, _shifts: ['9:00 AM'] })), { ...cfg, flags: {}, pins: {}, seed: 2 });
  const b = allocate(mk(40, 'TA1', 7000).map((x) => ({ ...x, _shifts: ['2:00 PM'] })), { ...cfg, flags: {}, pins: {}, seed: 3 });
  const w = buildWorkbookAll(ExcelJS, [{ result: a, meta: { ...meta2, paper: 'Paper 1' } }, { result: b, meta: { ...meta2, paper: 'Paper 2', slots: [{ label: '', start: '14:00', end: '17:00' }] } }], { dateISO: '2026-11-15', dayTitle: 'Demo test' });
  const ws = w.getWorksheet('Seating Arrangement (All)');
  const head = ws.getRow(5).values.filter(Boolean);
  let n = 0, times = new Set(); ws.eachRow((r, i) => { if (i > 5) for (const c of [1, 7]) if (r.getCell(c).value) { n++; times.add(r.getCell(c + 4).value); } });
  ok(head.filter((h) => h === 'Time').length === 2 && n === 80 && times.has('9:00 AM') && times.has('2:00 PM'), `two times: Time column (${head.join(', ')}), ${n} rows for 40 students x 2 papers`);
}
console.log(fails ? `${fails} FAILED` : 'All export checks passed'); process.exit(fails ? 1 : 0);
