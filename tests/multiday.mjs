// Multi-day online test: slots, pairs, girls rules, specials, working systems and the limit (made-up students)
import assert from 'node:assert';
import ExcelJS from 'exceljs';
import { isGirl } from '../src/lib/engine.js';
import { allocateMdt, labLimit } from '../src/lib/multiday.js';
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
// noOverflow side by side: the same tight input (one lab, 40 working systems per slot, SP1 special) with and without it
{
  const tcfg = { ...cfg, labs: labs.slice(0, 1), dates: ['2026-12-15'], systems: Object.fromEntries(['0600', '1000', '1400', '1730', '0900'].map((s) => [`2026-12-15|${s}|M1|LAB-1`, 40])) };
  const wide = allocateMdt(students, tcfg), cap = allocateMdt(students, { ...tcfg, noOverflow: true });
  const pairA = (x) => x.units.find((u) => u.pair === 'A'), spU = (x) => x.units.find((u) => u.kind === 'special');
  assert.ok(wide.report.over.length > 0 && wide.units.some((u) => u.list.length > u.cap), 'without noOverflow: above working systems');
  assert.equal(cap.report.over.length, 0, 'with noOverflow: nobody above working systems');
  assert.ok(cap.units.every((u) => u.list.length <= u.cap), 'with noOverflow: every lab slot seats at most its working systems');
  const sp = spU(wide).list.length;
  assert.equal(sp, 30, 'SP1 in the special unit');
  assert.equal(pairA(wide).cap, 40 - sp, 'pair A: the 2:00 PM working systems less the special seats');
  assert.equal(pairA(wide).limit, Math.max(40 - sp, labLimit(labs[0]) - sp), 'pair A limit without noOverflow: total systems less the special seats');
  assert.equal(pairA(cap).limit, pairA(cap).cap, 'pair A limit with noOverflow: its working systems');
  assert.equal(spU(wide).limit, labLimit(labs[0]), 'special unit limit without noOverflow: total systems');
  assert.equal(spU(cap).limit, spU(cap).cap, 'special unit limit with noOverflow: its working systems');
  for (const x of [wide, cap]) {
    const seats = x.assigned.filter((s) => s.Slot === 'Pair A').map((s) => s['Seat No.']);
    assert.equal(Math.min(...seats), sp + 1, 'pair A seats start after the special seats');
    assert.ok(x.unseated.length > 0 && x.unseated.every((s) => s.Reason), 'not seated: each with a reason');
  }
  assert.ok(cap.unseated.length > wide.unseated.length, 'with noOverflow more students are left without a seat');
  // a special batch bigger than its working systems: above them up to total systems, or not seated with noOverflow
  const big = Array.from({ length: 50 }, (_, i) => ({ Roll_Number: String(9000 + i), Student_Name: 'S', Batch: 'SP9', Gender: 'M' }));
  const scfg = { ...tcfg, papers: 1, special: ['SP9'] };
  const sw = allocateMdt(big, scfg), sc = allocateMdt(big, { ...scfg, noOverflow: true });
  assert.ok(spU(sw).list.length === 50 && !sw.unseated.length, 'special batch above working systems, within total systems');
  assert.ok(spU(sc).list.length === 40 && sc.unseated.length === 10 && sc.unseated.every((s) => s.Reason === 'Special batch: no seat left at 9:00 AM'), 'noOverflow: special batch held to working systems, the rest not seated with the reason');
}
// Excel file without an unseated list does not fail
assert.ok(buildWorkbookMdt(ExcelJS, { rows: r.assigned, report: r.report, dates, papers: 2, title: 'Demo', batchesLabel: 'AE', labs }).getWorksheet('Allocation_Report'), 'no unseated list: Excel file still built');
console.log('multiday: all checks passed');
