// Rule checks for the seating engine with made-up students. Run: node tests/engine.mjs
import { allocate, capacity, isGirl, sameBatchNeighbours, orderSeats, keepRelativesApart, relativeNeighbours, dobKey } from '../src/lib/engine.js';

let fails = 0;
const ok = (c, m) => { console.log(`${c ? 'ok  ' : 'FAIL'} - ${m}`); if (!c) fails++; };

const mk = (n, batch, girlsEvery = 3, start = 1) => Array.from({ length: n }, (_, i) => ({
  Roll_Number: String(start + i), Student_Name: `Demo ${start + i}`, Gender: (girlsEvery && i % girlsEvery === 0) ? 'Female' : 'Male',
  Course: 'Demo', Batch: batch, Medium: 'English',
}));
const room = (building, r, capacity) => ({ building, room: String(r), capacity, enabled: true });
const basic = (res, n) => {
  ok(res.assigned.length + res.unseated.length === n, `everyone accounted for (${res.assigned.length} seated, ${res.unseated.length} not)`);
  ok(new Set(res.assigned.map((s) => s.Roll_Number)).size === res.assigned.length, 'no student seated twice');
  ok(new Set(res.assigned.map((s) => `${s.Building}|${s['Room No.']}|${s['Seat No.']}`)).size === res.assigned.length, 'no seat used twice');
  ok(res.usedRooms.every((r) => r.taken + r.used <= r.capacity), 'no room over capacity');
};

// 1. Building order chosen by Operations; buildings not chosen are not used; rooms fill one after another
{
  const st = [...mk(50, 'XA1'), ...mk(40, 'XB1', 3, 101)];
  const rooms = [room('GP', 1, 30), room('GP', 2, 30), room('M1', 1, 40), room('PC', 1, 100)];
  const res = allocate(st, { rooms, labs: [], buildingOrder: ['M1', 'GP'], seed: 7 });
  console.log('\n1. Building order');
  basic(res, 90);
  ok(!res.assigned.some((s) => s.Building === 'PC'), 'PC not chosen, so not used');
  ok(res.usedRooms[0].building === 'M1' && res.usedRooms[0].used === 40, 'M1 (first in order) filled first');
  ok(res.usedRooms.find((r) => r.building === 'GP' && r.room === '1').used === 30, 'GP room 1 full before room 2');
  ok(new Set(res.usedRooms[0].occupants.map((s) => s.Batch)).size === 2, 'batches mixed inside a room');
}

// 2. Girls allowed: no girls in a building marked No, and enough seats kept for them elsewhere
{
  const st = mk(20, 'XA1', 4); // 5 girls, 15 boys
  const rooms = [room('GP', 1, 10), room('PC', 1, 10)];
  const res = allocate(st, { rooms, labs: [], buildingOrder: ['GP', 'PC'], girlsOk: { PC: false }, seed: 3 });
  console.log('\n2. Girls allowed');
  basic(res, 20);
  ok(!res.assigned.some((s) => s.Building === 'PC' && isGirl(s)), 'no girl in PC');
  ok(res.unseated.length === 0, 'all 5 girls found a seat in GP');
  // tight case: GP 10 seats, 12 girls -> 2 girls cannot sit; boys still fill PC
  const st2 = [...mk(12, 'XA1', 1), ...mk(8, 'XB1', 0, 101)];
  const r2 = allocate(st2, { rooms, labs: [], buildingOrder: ['GP', 'PC'], girlsOk: { PC: false }, seed: 3 });
  ok(r2.unseated.length === 2 && r2.unseated.every(isGirl), '12 girls, 10 girl seats: 2 girls not seated, with a reason');
  ok(r2.warnings.some((w) => /girls/.test(w)), 'warning mentions girls');
  // girls-only reservation when a girls-allowed building comes first
  const st3 = mk(20, 'XA1', 2); // 10 girls
  const r3 = allocate(st3, { rooms: [room('GP', 1, 12), room('PC', 1, 12)], labs: [], buildingOrder: ['GP', 'PC'], girlsOk: { PC: false }, seed: 9 });
  ok(r3.unseated.length === 0 && r3.assigned.filter((s) => s.Building === 'GP').filter(isGirl).length === 10, 'GP first: keeps its seats for all 10 girls');
}

// 3. Online / Offline per batch, with single students moved
{
  const st = [...mk(10, 'XA1'), ...mk(10, 'XB1', 3, 101)];
  const labs = [{ building: 'M3', room: 'LAB-3', capacity: 30, enabled: true }];
  const res = allocate(st, { rooms: [room('M3', 1, 30)], labs, buildingOrder: ['M3'], batchMode: { XA1: 'Online' }, studentMode: { 1: 'Offline', 101: 'Online' }, seed: 1 });
  console.log('\n3. Online and Offline');
  basic(res, 20);
  const m = Object.fromEntries(res.assigned.map((s) => [s.Roll_Number, s.Mode]));
  ok(m['2'] === 'Online' && m['102'] === 'Offline', 'batch mode used');
  ok(m['1'] === 'Offline' && m['101'] === 'Online', 'a student\'s own choice wins over the batch');
  ok(res.assigned.filter((s) => s.Mode === 'Online').every((s) => s['Room No.'] === 'LAB-3'), 'online students only in the lab');
}

// 4. Special groups go to the rooms kept for them
{
  const st = mk(60, 'XA1');
  const flags = { 1: 'Monitoring', 2: 'Monitoring', 3: 'Due fee', 4: 'Due fee', 5: 'Due fee' };
  const rooms = [room('GP', 1, 30), room('GP', 2, 30), room('GP', 3, 10)];
  const res = allocate(st, { rooms, labs: [], buildingOrder: ['GP'], flags, pins: { Monitoring: ['GP|3'], 'Due fee': ['GP|3'] }, seed: 5 });
  console.log('\n4. Monitoring and due fee rooms');
  basic(res, 60);
  const where = Object.fromEntries(res.assigned.map((s) => [s.Roll_Number, `${s.Building}|${s['Room No.']}`]));
  ok(['1', '2', '3', '4', '5'].every((r) => where[r] === 'GP|3'), 'monitoring and due fee students in GP room 3');
  ok(res.assigned.find((s) => s.Roll_Number === '1').Flag === 'Monitoring', 'flag carried to the sheet');
  ok(res.usedRooms.find((r) => r.room === '1').used === 30, 'others fill normal rooms first');
  // kept room is theirs only: its free seats stay empty and the others move on to the next building
  const r2 = allocate(mk(64, 'XA1'), { rooms: [...rooms, room('M1', 1, 50)], labs: [], buildingOrder: ['GP', 'M1'], flags, pins: { Monitoring: ['GP|3'] }, seed: 5 });
  ok(r2.usedRooms.find((r) => r.building === 'GP' && r.room === '3').used === 2 && r2.assigned.filter((s) => s.Building === 'M1').length === 2, 'a kept room holds only its own students; the others go to the next building');
  // shared (pinShare): its free seats go to the others before the next building
  const r3 = allocate(mk(64, 'XA1'), { rooms: [...rooms, room('M1', 1, 50)], labs: [], buildingOrder: ['GP', 'M1'], flags, pins: { Monitoring: ['GP|3'] }, pinShare: { Monitoring: true }, seed: 5 });
  ok(r3.usedRooms.find((r) => r.building === 'GP' && r.room === '3').used === 4 && !r3.assigned.some((s) => s.Building === 'M1') && ['1', '2'].every((x) => r3.assigned.find((s) => s.Roll_Number === x)['Room No.'] === '3'), 'a shared room seats its own students first, then fills with others');
}

// 5. SMD groups and overlapping papers
{
  const st = [...mk(5, 'XA1'), ...mk(5, 'ZB1', 3, 101)];
  const res = allocate(st, { rooms: [room('GP', 1, 20)], labs: [], buildingOrder: ['GP'], cbOf: { XA1: 'Group A' }, taken: { 'GP|1': 8 }, seed: 2 });
  console.log('\n5. SMD groups and taken seats');
  basic(res, 10);
  ok(res.assigned.find((s) => s.Batch === 'XA1').CB === 'Group A' && res.assigned.find((s) => s.Batch === 'ZB1').CB === 'Z-Phase', 'CB from batch groups, default by first letter');
  ok(Math.min(...res.assigned.map((s) => s['Seat No.'])) === 9, 'seats start after the 8 used by an overlapping paper');
  const cap = capacity({ rooms: [room('GP', 1, 20), room('PC', 1, 30)], buildingOrder: ['GP', 'PC'], girlsOk: { PC: false } }, 'Offline');
  ok(cap.seats === 50 && cap.girlSeats === 20, 'capacity counts girls-allowed seats separately');
}

// 6. Bigger run: 3,000 students, many rooms
{
  const st = Array.from({ length: 30 }, (_, b) => mk(100, `B${b}`, 3, b * 1000)).flat();
  const rooms = Array.from({ length: 60 }, (_, i) => room(['GP', 'M1', 'M2', 'PC'][i % 4], i, 50 + (i % 5) * 5));
  const t = Date.now();
  const res = allocate(st, { rooms, labs: [], buildingOrder: ['GP', 'M1', 'M2', 'PC'], girlsOk: { PC: false }, seed: 11 });
  console.log(`\n6. 3,000 students in ${Date.now() - t} ms`);
  basic(res, 3000);
  ok(!res.assigned.some((s) => s.Building === 'PC' && isGirl(s)), 'no girl in PC');
}

// 7. Online first: labs fill first, special batch before others; the rest of the online students sit offline
{
  const st = [...mk(30, 'XA1', 0), ...mk(30, 'XB1', 0, 101), ...mk(20, 'XC1', 0, 201)];
  const labs = [{ ...room('GP', 'LAB', 40), girls: true }];
  const rooms = [room('GP', 1, 60)];
  const flags = Object.fromEntries(mk(30, 'XB1', 0, 101).map((s) => [s.Roll_Number, 'Special batch']));
  const res = allocate(st, { rooms, labs, buildingOrder: ['GP'], batchMode: { XA1: 'Online', XB1: 'Online', XC1: 'Offline' }, flags, seed: 5 });
  console.log('\n7. Online first');
  basic(res, 80);
  const on = res.assigned.filter((s) => s.Mode === 'Online');
  ok(on.length === 40, 'labs filled (40 online)');
  ok(on.filter((s) => s.Batch === 'XB1').length === 30, 'every special batch student online');
  ok(res.movedOffline === 20 && res.unseated.length === 0, '20 online students moved offline, none unseated');
  ok(res.assigned.filter((s) => s.Batch === 'XA1' && s.Mode === 'Online').length === 10, 'XA1 split: 10 online, the rest offline');
}

// 8. Mixed seat order: no two students of the same batch side by side when batches allow it
{
  const st = [...mk(20, 'XA1'), ...mk(20, 'XB1', 3, 101), ...mk(20, 'XC1', 3, 201)];
  const rooms = [room('GP', 1, 30), room('GP', 2, 30)];
  const mixed = allocate(st, { rooms, labs: [], buildingOrder: ['GP'], seed: 3 });
  const roll = allocate(st, { rooms, labs: [], buildingOrder: ['GP'], seed: 3, seatOrder: 'roll' });
  console.log('\n8. Seat order');
  basic(mixed, 60);
  ok(sameBatchNeighbours(mixed.assigned) === 0, 'mixed: no same-batch neighbours');
  ok(sameBatchNeighbours(roll.assigned) > 0, 'roll order: same-batch neighbours exist (old behaviour kept as an option)');
}

// 9. More seat orders and brothers and sisters apart
{
  console.log('\n9. Seat orders by name, father, date of birth; relatives apart');
  const st = [
    { Roll_Number: '3', Student_Name: 'Charu', Father_Name: 'Ram', DOB: '2008-05-01', Contact_Number: '9000000001', Batch: 'A' },
    { Roll_Number: '1', Student_Name: 'Amit', Father_Name: 'Ram', DOB: '31-12-2007', Contact_Number: '9000000001', Batch: 'A' },
    { Roll_Number: '2', Student_Name: 'Bina', Father_Name: 'Shyam', DOB: '15/06/2008', Contact_Number: '9000000002', Batch: 'A' },
    { Roll_Number: '4', Student_Name: 'Dev', Father_Name: 'Mohan', DOB: '2008-01-20', Contact_Number: '9000000003', Batch: 'A' },
  ];
  ok(orderSeats(st, 'name').map((s) => s.Student_Name).join() === 'Amit,Bina,Charu,Dev', 'by student name');
  ok(orderSeats(st, 'father')[0].Father_Name === 'Mohan', "by father's name");
  ok(orderSeats(st, 'dob')[0].Student_Name === 'Amit' && dobKey('31-12-2007') === 20071231, 'by date of birth, dd-mm-yyyy read correctly');
  const byFather = orderSeats(st, 'father');
  ok(relativeNeighbours(byFather) > 0 && relativeNeighbours(keepRelativesApart(byFather)) === 0, 'brothers and sisters moved apart');
}

// 10. Two sort layers: father's name, then student name (Amit and Charu share father Ram)
{
  console.log('\n10. Seat order in two layers');
  const st = [
    { Roll_Number: '1', Student_Name: 'Charu', Father_Name: 'Ram', DOB: '2008-01-01' },
    { Roll_Number: '2', Student_Name: 'Amit', Father_Name: 'Ram', DOB: '2008-01-01' },
    { Roll_Number: '3', Student_Name: 'Bina', Father_Name: 'Mohan', DOB: '2007-01-01' },
  ];
  ok(orderSeats(st, 'father', 'name').map((s) => s.Student_Name).join() === 'Bina,Amit,Charu', 'father then name: ties sorted by name');
  ok(orderSeats(st, 'father').map((s) => s.Student_Name).join() === 'Bina,Charu,Amit', 'father only: ties stay in roll order');
  ok(orderSeats(st, 'dob', 'name').map((s) => s.Student_Name).join() === 'Bina,Amit,Charu', 'date of birth then name');
}

console.log('\nExact seats: no room left half empty');
{
  // 15 seats where girls may sit, then a 5-seat boys-only room; 5 girls and 15 boys = 20 seats for 20 students
  const st = Array.from({ length: 20 }, (_, i) => ({ Roll_Number: String(500 + i), Batch: i % 2 ? 'A1' : 'B1', Gender: i < 5 ? 'F' : 'M' }));
  for (let seed = 1; seed <= 30; seed++) {
    const r = allocate(st, { rooms: [{ building: 'GP', room: '1', capacity: 15, enabled: true }, { building: 'PC', room: '1', capacity: 5, enabled: true }], labs: [], buildingOrder: ['GP', 'PC'], girlsOk: { PC: false }, seed });
    if (r.unseated.length || r.usedRooms.some((x) => x.used < x.capacity)) { ok(false, `seed ${seed}: boys-only room left half empty`); break; }
    if (seed === 30) ok(true, 'boys kept for the boys-only room (30 shuffles, every seat filled)');
  }
  const r = allocate(st, { rooms: [{ building: 'GP', room: '1', capacity: 12, enabled: true }, { building: 'GP', room: '2', capacity: 8, enabled: true }], labs: [], buildingOrder: ['GP'], seatOrder: 'name', seed: 2 });
  ok(!r.unseated.length && r.usedRooms.every((x) => x.used === x.capacity), 'seats equal to students: every room full (name order)');
}

// 11. Special batch rooms (picked per test) and a lab used for offline students
{
  console.log('\n11. Special batch rooms first; lab used offline keeps its no-girls rule');
  const mk = (n, batch, from, girl = () => false) => Array.from({ length: n }, (_, i) => ({ Roll_Number: String(from + i), Student_Name: `S${from + i}`, Gender: girl(i) ? 'F' : 'M', Batch: batch }));
  const st = [...mk(10, 'TOP', 1), ...mk(30, 'B', 100)];
  const flags = Object.fromEntries(st.filter((x) => x.Batch === 'TOP').map((x) => [x.Roll_Number, 'Special batch']));
  const rooms = [{ building: 'A', room: '1', capacity: 20, enabled: true }, { building: 'B', room: '9', capacity: 20, enabled: true }];
  const r = allocate(st, { rooms, labs: [], buildingOrder: ['A', 'B'], flags, pins: { 'Special batch': ['B|9'] }, seed: 3 });
  ok(r.assigned.filter((x) => x.Batch === 'TOP').every((x) => x.Building === 'B'), 'special batch students sit in the building picked for them (B), not the first building in order');
  ok(r.assigned.filter((x) => x.Building === 'A').length === 20 && r.assigned.filter((x) => x.Building === 'B').length === 20, 'other students fill building A first, then the seats left in B');
  const g = [...mk(6, 'G', 500, () => true), ...mk(6, 'M', 600)];
  const lab = { building: 'A', room: 'LAB1', capacity: 6, enabled: true, girls: false };
  const r2 = allocate(g, { rooms: [{ building: 'A', room: '1', capacity: 6, enabled: true }, lab], labs: [], buildingOrder: ['A'], seed: 2 });
  ok(r2.assigned.filter((x) => x['Room No.'] === 'LAB1').every((x) => x.Gender === 'M'), 'a no-girls lab used for offline students gets boys only');
}

// Two-layer seat order: roll number, then mixed batches: inside a room no two of one batch side by side
{
  const people = [...mk(20, 'A', 0, 1), ...mk(20, 'B', 0, 21)];
  const res = allocate(people, { rooms: [room('GP', 1, 40)], labs: [], buildingOrder: ['GP'], seatOrder: 'roll', seatOrder2: 'mixed', seed: 1 });
  ok(sameBatchNeighbours(res.assigned) === 0, 'roll number then mixed batches: no same-batch neighbours');
  const a = res.assigned.filter((s) => s.Batch === 'A').sort((x, y) => x['Seat No.'] - y['Seat No.']).map((s) => Number(s.Roll_Number));
  ok(a.every((v, k) => !k || v > a[k - 1]), 'roll number order kept inside the batch');
  ok(orderSeats(people, 'roll', 'none').length === 40, 'No second rule leaves the first rule alone');
}


// 12. Special batch groups (groupPins): own labs / rooms first, "only" keeps others out, overflow sits with everyone else
{
  console.log('\n12. Special batch groups (groupPins)');
  const mk = (n, batch, from) => Array.from({ length: n }, (_, i) => ({ Roll_Number: String(from + i), Student_Name: `S${from + i}`, Gender: 'M', Batch: batch }));
  const rooms = [{ building: 'A', room: '1', capacity: 20, enabled: true }, { building: 'B', room: '9', capacity: 20, enabled: true }];
  const top = mk(10, 'TOP', 1), rest = mk(30, 'R', 100);
  const cfg = (only, list = top) => ({ rooms, labs: [], buildingOrder: ['A', 'B'], groupPins: [{ name: 'TOP', keys: ['B|9'], rolls: list.map((x) => x.Roll_Number), only }], seed: 3 });
  const cnt = (r, b, bt) => r.assigned.filter((x) => x.Building === b && x.Batch === bt).length;
  const shared = allocate([...top, ...rest], cfg(false));
  basic(shared, 40);
  ok(cnt(shared, 'B', 'TOP') === 10 && cnt(shared, 'A', 'R') === 20 && cnt(shared, 'B', 'R') === 10, 'group in its own room (B 9); others fill A, then the seats left in B 9');
  const only = allocate([...top, ...rest], cfg(true));
  ok(cnt(only, 'B', 'TOP') === 10 && cnt(only, 'B', 'R') === 0 && cnt(only, 'A', 'R') === 20, 'a room kept only for one special batch takes nobody else');
  ok(only.unseated.length === 10 && only.warnings.includes('Classrooms are full: 10 offline students not seated. Switch on more rooms or buildings.'), 'the others who do not fit are not seated, with the warning');
  const big = mk(25, 'TOP', 1);
  for (const o of [false, true]) {
    const r = allocate([...big, ...mk(10, 'R', 100)], cfg(o, big));
    ok(cnt(r, 'B', 'TOP') === 20 && cnt(r, 'A', 'TOP') === 5 && cnt(r, 'A', 'R') === 10 && !r.unseated.length, `group too big${o ? ' (only)' : ''}: 20 in its room, 5 seated with everyone else`);
    ok(r.warnings.includes('TOP: 5 offline students did not fit in the labs and rooms picked for them and were seated with everyone else.'), `group too big${o ? ' (only)' : ''}: warning`);
  }
  // Online: the group takes its lab; special batch students take lab seats before everyone else; the rest go offline
  const G = mk(5, 'G', 1), Sp = mk(5, 'S', 50), R = mk(15, 'R', 100);
  const r = allocate([...G, ...Sp, ...R], { rooms: [{ building: 'A', room: '1', capacity: 20, enabled: true }], labs: [{ building: 'A', room: 'L1', capacity: 10, enabled: true }, { building: 'A', room: 'L2', capacity: 10, enabled: true }],
    buildingOrder: ['A'], batchMode: { G: 'Online', S: 'Online', R: 'Online' }, flags: Object.fromEntries(Sp.map((x) => [x.Roll_Number, 'Special batch'])),
    groupPins: [{ name: 'G', keys: ['A|L2'], rolls: G.map((x) => x.Roll_Number) }], seed: 4 });
  basic(r, 25);
  ok(r.assigned.filter((x) => x.Batch === 'G').every((x) => x['Room No.'] === 'L2'), 'online group in its own lab (L2)');
  ok(r.assigned.filter((x) => x.Batch === 'S').every((x) => x.Mode === 'Online'), 'special batch students get lab seats first');
  ok(r.assigned.filter((x) => x.Mode === 'Offline').length === 5 && r.assigned.filter((x) => x.Mode === 'Offline').every((x) => x.Batch === 'R') && r.movedOffline === 5, 'labs full: 5 of the others seated offline');
  ok(r.warnings.includes('Labs are full: 5 online students are seated offline.'), 'labs full: warning');
}

// 13. Brothers and sisters apart inside allocate (config.apart)
{
  console.log('\n13. config.apart');
  const fam = Array.from({ length: 10 }, (_, i) => ({ Roll_Number: String(i + 1), Batch: 'A', Gender: 'M', Father_Name: `F${Math.floor(i / 2)}` }));
  const run = (apart) => allocate(fam, { rooms: [room('GP', 1, 10)], labs: [], buildingOrder: ['GP'], seatOrder: 'roll', apart, seed: 1 }).assigned.sort((a, b) => a['Seat No.'] - b['Seat No.']);
  const off = run(false), on = run(true);
  ok(relativeNeighbours(off) === 5, 'without apart: roll order keeps each pair side by side (5)');
  ok(relativeNeighbours(on) < relativeNeighbours(off) && relativeNeighbours(on) === relativeNeighbours(keepRelativesApart(off)), `with apart: the room is reordered (${relativeNeighbours(on)} left)`);
  ok(on.map((s) => s['Seat No.']).join() === '1,2,3,4,5,6,7,8,9,10', 'with apart: seats still 1 to 10');
}

console.log(fails ? `\n${fails} FAILED` : '\nAll checks passed');
process.exit(fails ? 1 : 0);
