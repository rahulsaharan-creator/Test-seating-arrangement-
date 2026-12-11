// Notice board PDF: two PDFs only (without due fee students, and with them), one list for the whole day
import assert from 'node:assert';
import { jsPDF } from 'jspdf';
import * as AT from 'jspdf-autotable';
const autoTable = typeof AT.default === 'function' ? AT.default : AT.default.default;
import { noticeData, noticePdf, attendancePdf, smdPdf } from '../src/lib/noticePdf.js';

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
console.log('notice: all checks passed');
