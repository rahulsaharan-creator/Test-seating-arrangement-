// File readers with made-up files built in memory: admission list, room list, roll-number list.
// Run: node tests/readers.mjs (export.mjs also runs it, so it is part of npm test)
import assert from 'node:assert';
import ExcelJS from 'exceljs';
import { readAdmissions, readRooms, readRollList, parseRolls, canonBuilding } from '../src/lib/readers.js';
import { labLimit } from '../src/lib/multiday.js';

const file = async (sheets) => {
  const wb = new ExcelJS.Workbook();
  for (const [name, rows] of Object.entries(sheets)) { const ws = wb.addWorksheet(name); rows.forEach((r) => ws.addRow(r)); }
  return Buffer.from(await wb.xlsx.writeBuffer());
};
const rejects = async (p, text) => { let msg = ''; try { await p; } catch (e) { msg = e.message; } assert.ok(msg.includes(text), `error "${text}" (got "${msg}")`); };

// ---------- Admission list: header aliases, a title row above the headers, inactive and duplicate rows
{
  const buf = await file({
    Notes: [['Admission list'], ['nothing here']],
    Data: [
      ['Matrix admissions'],
      ['Reg No', 'Name of Student', 'Gender', 'Course', 'Batch', 'Medium', 'Status', "Father's Full Name", 'Mobile No. (Parent)', 'Date of Birth'],
      [1001, 'Asha', 'F', 'Demo', ' XA1 ', 'Hindi', 'Active', 'Ram', '98765 43210', '2010-05-31'],
      [1002, 'Ravi', 'M', 'Demo', 'XA1', 'English', 'Left', 'Shyam', '', ''],
      [1001, 'Asha again', 'F', 'Demo', 'XA1', 'Hindi', 'Active', '', '', ''],
      [1003, 'No batch', 'M', 'Demo', null, 'Hindi', 'Active', '', '', ''],
      [1004, 'Kiran', 'M', 'Demo', 'XB2', 'Hindi', null, '', '', ''],
    ],
  });
  const adm = await readAdmissions(ExcelJS, buf);
  assert.equal(adm.sheet, 'Data', 'the sheet with Roll and Batch headers is read');
  assert.deepEqual(adm.students.map((s) => s.Roll_Number), ['1001', '1004'], 'active, first copy, with a batch');
  assert.equal(adm.inactive, 1, 'one inactive student');
  assert.equal(adm.duplicates, 1, 'one duplicate roll number');
  const a = adm.students[0];
  assert.deepEqual([a.Student_Name, a.Batch, a.Father_Name, a.Contact_Number, a.DOB], ['Asha', 'XA1', 'Ram', '98765 43210', '2010-05-31'], 'aliases: Reg No, Name of Student, Father, Mobile, Date of Birth; batch trimmed');
  await rejects(readAdmissions(ExcelJS, await file({ S: [['Name', 'Class'], ['A', '6']] })), 'Could not find a sheet with "Roll_Number" and "Batch" columns.');
}

// ---------- Room list: Room_Capacity (PC-LAB is a lab, "Self..." rooms off, Floor column), LAB_Capacity, Room_List columns
{
  const buf = await file({
    Room_Capacity: [
      ['Building', 'Room No.', 'Seating Capacity', 'Note', 'Floor'],
      ['gp', '1', 40, null, 'Ground'],
      ['m3 old', '2', 30, 'Self study', null],
      ['PC', 'PC-LAB', 50, null, null],
      ['GP', '3', 'n/a', null, null],
    ],
    LAB_Capacity: [['Building', 'Lab', 'Capacity', 'Total systems'], ['M1', 'LAB-1', 60, 66], ['mhs2', 'LAB-4', 30, null]],
    Room_List: [['GP | Room No. 1'], ['Row', 'Seats'], ['1', 'A', 'B', 'C'], ['2', 'A', 'B']],
  });
  const { rooms, labs } = await readRooms(ExcelJS, buf);
  assert.deepEqual(rooms.map((r) => `${r.building}|${r.room}|${r.capacity}|${r.enabled}`), ['GP|1|40|true', 'M3 Old|2|30|false'], 'building names cleaned, "Self" rooms switched off, bad capacity skipped');
  assert.equal(rooms[0].floor, 'Ground', 'Floor column read');
  assert.ok(!('floor' in rooms[1]), 'no floor: no floor field');
  assert.equal(rooms[0].cols, 4, 'seat columns from Room_List');
  assert.deepEqual(labs.map((l) => `${l.building}|${l.room}|${l.capacity}`), ['PC|PC-LAB|50', 'M1|LAB-1|60', 'MHS-2|LAB-4|30'], 'PC-LAB and the LAB_Capacity labs');
  assert.equal(labs[1].note, 'Total systems 66', 'total systems kept as a note');
  assert.equal(labLimit(labs[1]), 66, 'the note gives the lab limit');
  assert.equal(labs[2].note, '', 'no total systems: empty note');
  await rejects(readRooms(ExcelJS, await file({ Room_Capacity: [['Building', 'Room No.', 'Seating Capacity']] })), 'No rooms found.');
}

// ---------- Roll-number lists and pasted roll numbers
{
  const headed = await file({ List: [['Sr', 'Roll_Number'], [1, 1001], [2, 'ab'], [3, 1002], [4, 1001]] });
  assert.deepEqual(await readRollList(ExcelJS, headed), ['1001', '1002'], 'column headed Roll: short values and repeats dropped');
  const bare = await file({ List: [[2001], [2002]] });
  assert.deepEqual(await readRollList(ExcelJS, bare), ['2001', '2002'], 'no heading: first column');
  await rejects(readRollList(ExcelJS, await file({ List: [['Roll_Number']] })), 'No roll numbers found.');
  assert.deepEqual(parseRolls('1001, 1002\n1003;1001  '), ['1001', '1002', '1003']);
  assert.deepEqual(parseRolls(null), []);
  assert.equal(canonBuilding(' mhs1 '), 'MHS-1');
  assert.equal(canonBuilding('New Block '), 'New Block');
}
console.log('readers: all checks passed');
