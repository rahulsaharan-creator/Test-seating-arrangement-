// Notice board PDF: two PDFs only (without due fee students, and with them), one list for the whole day
import assert from 'node:assert';
import { jsPDF } from 'jspdf';
import * as AT from 'jspdf-autotable';
const autoTable = typeof AT.default === 'function' ? AT.default : AT.default.default;
import { noticeData, noticePdf, attendancePdf, smdPdf } from '../src/lib/noticePdf.js';
import { smdTimes, smdBlocks, fmtTime } from '../src/lib/exporter.js';

const st = (r, flag = '') => ({ Roll_Number: String(r), Building: 'GP', 'Room No.': '1', 'Seat No.': r, Mode: 'Offline', Flag: flag, _shifts: ['9:00 AM'] });
const assigned = [st(3), st(1, 'Monitoring'), st(2, 'Due fee')];
const data = noticeData([{ result: { assigned, usedRooms: [] }, meta: { title: 'T', slots: [], batchesLabel: 'P1' } }]);
assert.deepEqual(data[0].rows.map((s) => s.Roll_Number), ['1', '2', '3']);
const pdf = (keep) => noticePdf(jsPDF, autoTable, data, { dateISO: '2026-12-11', dayTitle: 'Demo', keep });
assert.ok(pdf((s) => s.Flag !== 'Due fee'), 'PDF without due fee students');
assert.ok(pdf(() => true), 'PDF with due fee students');
assert.equal(pdf((s) => s.Flag === 'nobody'), null, 'no students: no PDF');
const items = [{ result: { assigned: assigned.map((x) => ({ ...x, Student_Name: 'Demo', CB: 'P1' })), usedRooms: [{ building: 'GP', room: '1', capacity: 40, used: 3 }] }, meta: { title: 'T', slots: [{ start: '09:00', end: '12:00' }, { start: '14:00', end: '17:00' }] } }];
assert.ok(attendancePdf(jsPDF, autoTable, items, { dateISO: '2026-12-11' }), 'one attendance PDF');
assert.ok(smdPdf(jsPDF, autoTable, items, { dateISO: '2026-12-11', dayTitle: 'Demo' }), 'one SMD PDF');

// ---------- SMD groups and blocks (what the SMD sheet and the SMD PDF are built from)
// fmtTime: 24-hour 'HH:MM' to a 12-hour label; a 12-hour label stays as it is; anything else gives ''
assert.equal(fmtTime('14:00'), '2:00 PM');
assert.equal(fmtTime('09:30'), '9:30 AM');
assert.equal(fmtTime('6:00 AM'), '6:00 AM', 'a 12-hour label is not changed');
assert.equal(fmtTime(5), '', 'not a string: empty');
assert.equal(fmtTime(''), '');
{
  // one-day test: three papers at 10:30, 07:00 (two items, joined) and 09:00 + 14:00 (two shifts)
  const s = (roll, b, room, cb) => ({ Roll_Number: String(roll), Building: b, 'Room No.': room, 'Seat No.': 1, CB: cb, Mode: 'Offline' });
  const R = (b, room) => ({ building: b, room, capacity: 40 });
  const items = [
    { meta: { paper: 'Late', slots: [{ start: '10:30', end: '13:30' }] }, rows: [s(1, 'GP', '2', 'A')], rooms: [R('GP', '2')] },
    { meta: { paper: 'Two shifts', slots: [{ start: '09:00', end: '12:00' }, { start: '14:00', end: '17:00' }] },
      rows: [s(2, 'GP', '1', 'A'), s(3, 'GP', '1', 'B'), s(4, 'M1', '5', 'B')], rooms: [R('GP', '1'), R('GP', '3'), R('M1', '5')] },
    { meta: { paper: 'Early', slots: [{ start: '07:00', end: '10:00' }] }, rows: [s(5, 'M1', '5', 'A')], rooms: [R('M1', '5')] },
    { meta: { paper: 'Early too', slots: [{ start: '07:00', end: '10:00' }] }, rows: [s(6, 'M1', '6', 'B')], rooms: [R('M1', '6')] },
    { meta: { paper: 'Nobody', slots: [{ start: '08:00', end: '11:00' }] }, rows: [], rooms: [R('PC', '1')] },
  ];
  const t = smdTimes(items);
  assert.deepEqual(t.map((g) => g.time), ['7:00 AM to 10:00 AM', '9:00 AM to 12:00 PM & 2:00 PM to 5:00 PM', '10:30 AM to 1:30 PM'], 'one group per time, by start time; a paper with no students is left out');
  assert.deepEqual(t[0].rooms.map((r) => r.room), ['5', '6'], 'papers at the same time are joined');
  assert.deepEqual([t[1].s1, t[1].s2], ['9:00 AM', '2:00 PM'], 'two shifts: Shift 1 and Shift 2');
  assert.deepEqual([t[0].s1, t[0].s2], ['7:00 AM', ''], 'one shift: Shift 2 empty');
  assert.ok(!t[1].rooms.some((r) => r.room === '3'), 'a room without students is left out');
  const blocks = smdBlocks(items, '2026-12-11');
  assert.deepEqual(blocks.map((b) => b.b), ['M1', 'GP'], 'buildings in the order they are first used');
  assert.deepEqual(blocks[0].rows.map((x) => `${x.room}|${x.s1}|${x.occ.length}`), ['5|7:00 AM|1', '6|7:00 AM|1', '5|9:00 AM|1']);
  assert.deepEqual(blocks[1].rows.map((x) => `${x.room}|${x.s1}|${x.s2}|${x.occ.length}`), ['1|9:00 AM|2:00 PM|2', '2|10:30 AM||1']);
  assert.ok(blocks.every((b) => b.rows.every((x) => x.date === '11 Dec')), 'one-day test: every row has the test date');
  const all = items.reduce((a, x) => a + x.rows.length, 0);
  assert.equal(blocks.reduce((a, b) => a + b.rows.reduce((n, x) => n + x.occ.length, 0), 0), all, 'building totals add up to the grand total');
}
{
  // multi-day test: no slots or shifts in the meta; each student's own date and times make the rows
  const s = (roll, date, shifts, cb = 'P1') => ({ Roll_Number: String(roll), Building: 'M1', 'Room No.': 'LAB-1', 'Seat No.': 1, CB: cb, Mode: 'Online', _date: date, _shifts: shifts });
  const lab = { building: 'M1', room: 'LAB-1', capacity: 60 };
  const day1 = [s(1, '2026-12-15', ['10:00 AM', '5:30 PM']), s(2, '2026-12-15', ['6:00 AM', '2:00 PM']), s(3, '2026-12-15', ['9:00 AM', '2:00 PM'], 'SP'), s(4, '2026-12-15', ['6:00 AM', '2:00 PM'], 'P2')];
  const day2 = [s(5, '2026-12-16', ['6:00 AM', '2:00 PM'])];
  const meta = (d) => ({ paper: d, slots: [], shifts: [] });
  const items = [{ meta: meta('15-12-2026'), rows: day1, rooms: [lab] }, { meta: meta('16-12-2026'), rows: day2, rooms: [lab] }];
  const rows = smdBlocks(items, '2026-12-15')[0].rows.map((x) => `${x.date}|${x.s1}|${x.s2}|${x.occ.length}`);
  assert.deepEqual(rows, ['15 Dec|6:00 AM|2:00 PM|2', '15 Dec|9:00 AM|2:00 PM|1', '15 Dec|10:00 AM|5:30 PM|1', '16 Dec|6:00 AM|2:00 PM|1'],
    'multi-day: a row per lab per date per time, by clock time (10:00 AM after 6:00 AM), dates never merged');
  // both dates in one item: still one row per date
  const one = smdBlocks([{ meta: meta('all'), rows: [...day1, ...day2], rooms: [lab] }], '2026-12-15')[0].rows;
  assert.deepEqual(one.map((x) => x.date), ['15 Dec', '15 Dec', '15 Dec', '16 Dec']);
  assert.equal(one.reduce((a, x) => a + x.occ.length, 0), 5, 'every student counted once');
  const mdtItems = items.map(({ meta: m, rows: r, rooms }) => ({ meta: m, result: { assigned: r.map((x) => ({ ...x, Student_Name: 'Demo' })), usedRooms: rooms } }));
  assert.ok(smdPdf(jsPDF, autoTable, mdtItems, { dateISO: '2026-12-15', dayTitle: 'Demo' }), 'multi-day SMD PDF');
}
console.log('notice: all checks passed');

// Feedback sheet PDF builds (18 Dec 2026)
{
  const { feedbackPdf } = await import('../src/lib/noticePdf.js');
  const st = Array.from({ length: 30 }, (_, i) => ({ Roll_Number: String(i + 1), Batch: i < 20 ? 'AE1' : 'AE2', Building: 'GP', 'Room No.': i < 15 ? '1' : '2', CB: 'P1' }));
  const blob = feedbackPdf(jsPDF, autoTable, [{ result: { assigned: st, usedRooms: [{ building: 'GP', room: '1' }, { building: 'GP', room: '2' }] }, meta: { paper: 'P' } }], { dateISO: '2026-12-19', dayTitle: 'T' });
  if (!blob) throw new Error('feedback PDF not built');
  console.log('notice: feedback PDF check passed');
}
