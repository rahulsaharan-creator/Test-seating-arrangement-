// Multi-day online test: slots, pairs, girls rules, specials, working systems and the limit (made-up students)
import assert from 'node:assert';
import ExcelJS from 'exceljs';
import { isGirl } from '../src/lib/engine.js';
import { allocateMdt } from '../src/lib/multiday.js';
import { buildWorkbookMdt } from '../src/lib/mdtExport.js';

const labs = [
  { building: 'M1', room: 'LAB-1', capacity: 60, note: 'Total systems 66' },
  { building: 'LAB2', room: 'LAB-2', capacity: 100, note: 'Total systems 110' },
  { building: 'M3', room: 'LAB-3', capacity: 120, note: '' },
];
let roll = 1000;
const batch = (b, n, girls) => Array.from({ length: n }, (_, i) => ({ Roll_Number: String(roll++), Student_Name: `S${roll}`, Batch: b, Course: 'X', Gender: i < girls ? 'F' : 'M' }));
const students = [...batch('AE1', 50, 20), ...batch('AE2', 55, 30), ...batch('BH1', 90, 0), ...batch('BH2', 80, 0), ...batch('SP1', 30, 10)];
const dates = ['2026-12-15', '2026-12-16'];
const cfg = { dates, papers: 2, labs, special: ['SP1'], specialDate: '2026-12-15', systems: { '2026-12-16|1000|M1|LAB-1': 0 } };
const r = allocateMdt(students, cfg);
assert.equal(r.assigned.length + r.unseated.length, students.length, 'everyone placed or listed');
assert.equal(r.assigned.filter((s) => isGirl(s) && (s['Room No.'] === 'LAB-2' || s._shifts.includes('5:30 PM'))).length, 0, 'no girls in LAB-2 or at 5:30 PM');
const seen = new Set();
for (const s of r.assigned) for (const t of s._shifts) { const k = `${s.Date}|${t}|${s['Room No.']}|${s['Seat No.']}`; assert.ok(!seen.has(k), `seat used twice ${k}`); seen.add(k); }
const reg = r.assigned.filter((s) => s.Batch !== 'SP1');
assert.ok(reg.every((s) => ['6:00 AM|2:00 PM', '10:00 AM|5:30 PM'].includes(s._shifts.join('|'))), 'two papers: only the two pairs');
const sp = r.assigned.filter((s) => s.Batch === 'SP1');
assert.ok(sp.every((s) => s._shifts.join('|') === '9:00 AM|2:00 PM' && s.Date === '2026-12-15'), 'specials 9:00 AM + 2:00 PM on their date');
const spLabs = new Set(sp.map((s) => s['Room No.']));
assert.ok(!reg.some((s) => s.Date === '2026-12-15' && s._shifts[0] === '10:00 AM' && spLabs.has(s['Room No.'])), 'special lab closed at 10:00 AM');
assert.ok(!reg.some((s) => s.Date === '2026-12-16' && s['Room No.'] === 'LAB-1' && s._shifts[0] === '10:00 AM'), 'closed slot (0) gets nobody');
for (const b of ['AE1', 'AE2', 'BH1', 'BH2']) { const k = new Set(r.assigned.filter((s) => s.Batch === b).map((s) => `${s.Date}|${s['Room No.']}`)); assert.equal(k.size, 1, `${b} in one lab on one date`); }
// one paper: single slots, girls never at 5:30 PM
const one = allocateMdt(students, { ...cfg, papers: 1 });
assert.ok(one.assigned.every((s) => s._shifts.length === 1) && !one.assigned.some((s) => isGirl(s) && s._shifts[0] === '5:30 PM'), 'one paper: one slot, girls not at 5:30 PM');
// too few working systems: above working up to the limit, then not seated
const tight = allocateMdt(students, { ...cfg, labs: labs.slice(0, 1), dates: ['2026-12-15'], systems: Object.fromEntries(labs.flatMap((l) => ['0600', '1000', '1400', '1730', '0900'].map((s) => [`2026-12-15|${s}|${l.building}|${l.room}`, 40]))) });
assert.ok(tight.report.over.length > 0 && tight.report.over.every((o) => o.seated <= o.limit), 'above working systems, never above the limit');
assert.ok(tight.unseated.length > 0 && tight.unseated.every((s) => s.Reason), 'the rest are listed with the reason');
// like RPT: places at capacity (no going above), labs first then classrooms (offline)
const rooms = [{ building: 'GP', room: '1', capacity: 40, mode: 'Offline' }, { building: 'GP', room: '2', capacity: 40, mode: 'Offline' }];
const both = allocateMdt(students, { dates: ['2026-12-15'], papers: 2, labs: [{ ...labs[0], mode: 'Online' }, ...rooms], noOverflow: true });
assert.ok(both.report.over.length === 0 && both.assigned.some((s) => s.Mode === 'Offline') && both.assigned.some((s) => s.Mode === 'Online'), 'online and offline places, never above capacity');
assert.ok(both.unseated.length > 0, 'too few seats: the rest listed');
const wb = buildWorkbookMdt(ExcelJS, { rows: r.assigned, unseated: r.unseated, report: r.report, dates, papers: 2, title: 'Demo', batchesLabel: 'AE, BH', labs });
assert.deepEqual(wb.worksheets.map((w) => w.name), ['Student_list', 'Seating Arrangement', 'Attendance_Paper1', 'Attendance_Paper2', 'SMD', 'Allocation_Report']);
console.log('multiday: all checks passed');
