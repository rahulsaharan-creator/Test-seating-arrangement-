// Multi-day online test (MDT), a third test type beside PRT and RPT (operator, 12 Dec 2026; flow in
// mockups/multi-day-online-flow.html). The test runs over several dates in fixed lab slots. Every student gets one
// date, one slot (or one pair of slots for 2 papers), one lab and one seat.
//
// Rules:
// 1. Each date × slot × lab has its own working systems; 0 = slot closed, nobody goes there.
// 2. Girls never in a no-girls lab (LAB-2, or a building with "Girls allowed" unticked), never at 5:30 PM.
// 3. Two papers: same day, same lab, same seat, exactly one slot empty between them, so only two pairs:
//    A = 6:00 AM + 2:00 PM, B = 10:00 AM + 5:30 PM. A pair seats the smaller of its two slots' working systems.
//    Girls only in pair A. One paper: every slot stands alone.
// 4. Special batches: Paper 1 at 9:00 AM, Paper 2 at 2:00 PM, on the special date, no gap rule. A lab used at 9:00 AM
//    is closed at 10:00 AM that day; their 2:00 PM seats come out of that lab's 2:00 PM working systems.
// 5. Order: special batches, then batches with girls, then boys-only batches (first where girls cannot go).
//    A batch stays whole in one lab on one date where it can; dates fill in order.
// 6. Students left after the working systems are seated above them, up to the lab's limit (its total systems).
//    With cfg.noOverflow (12 Dec 2026: no working systems, places at their capacity, like RPT) nobody goes above.
//    Places: labs (mode 'Online') and classrooms (mode 'Offline'), in the order given: labs first.
// 7. Anyone still left is not seated, with the reason. Splits and labs above working systems go to the report.
import { isGirl, naturalCompare, orderSeats, roomKey } from './engine.js';

export const MDT_SLOTS = [
  { id: '0600', start: '06:00', label: '6:00 AM' },
  { id: '0900', start: '09:00', label: '9:00 AM', special: true },
  { id: '1000', start: '10:00', label: '10:00 AM' },
  { id: '1400', start: '14:00', label: '2:00 PM' },
  { id: '1730', start: '17:30', label: '5:30 PM' },
];
const L = Object.fromEntries(MDT_SLOTS.map((s) => [s.id, s.label]));
export const MDT_PAIRS = [
  { id: 'A', slots: ['0600', '1400'], girls: true },
  { id: 'B', slots: ['1000', '1730'], girls: false },
];
// Total systems of a lab: the "Total systems" note of the lab list, else its capacity
export const labLimit = (lab) => { const m = /Total systems\s*(\d+)/i.exec(lab.note || ''); return Math.max(Number(lab.capacity) || 0, m ? Number(m[1]) : 0); };
export const labGirls = (lab, girlsOk = {}) => !/^LAB-?2$/i.test(String(lab.room).trim()) && girlsOk[lab.building] !== false;
// working systems of one lab at one slot of one date: the number typed, else the lab's capacity
export const working = (systems, date, slot, lab) => {
  const v = systems && systems[`${date}|${slot}|${roomKey(lab)}`];
  return v === undefined || v === null || v === '' ? Number(lab.capacity) || 0 : Math.max(0, Number(v) || 0);
};

/**
 * cfg: { dates: [iso], papers: 1|2, labs: [{building, room, capacity, note}], girlsOk, systems, special: [batch],
 *        specialDate, seatOrder, seatOrder2, flags: {roll: flag} }
 * students: every student of the test (special batches included)
 * Returns { assigned, unseated, units, report: { splits, over, totals } }
 */
export function allocateMdt(students, cfg) {
  const { dates, labs, girlsOk = {}, systems = {}, flags = {} } = cfg;
  const lim = (lab, cap) => (cfg.noOverflow ? cap : Math.max(cap, labLimit(lab)));
  const two = Number(cfg.papers) === 2;
  const special = new Set(cfg.special || []);
  const spDate = cfg.specialDate && dates.includes(cfg.specialDate) ? cfg.specialDate : dates[0];
  const ws = (d, s, lab) => working(systems, d, s, lab);
  const assigned = [], unseated = [], splits = [];
  const byBatch = (list) => { const m = new Map(); for (const s of list) { if (!m.has(s.Batch)) m.set(s.Batch, []); m.get(s.Batch).push(s); } return [...m.entries()].sort((a, b) => naturalCompare(a[0], b[0])); };

  // ---- 1. special batches: one unit per lab on the special date
  const spUnits = labs.map((lab) => {
    const cap = two ? Math.min(ws(spDate, '0900', lab), ws(spDate, '1400', lab)) : ws(spDate, '0900', lab);
    return { key: `S|${spDate}|${roomKey(lab)}`, date: spDate, lab, kind: 'special', slots: two ? ['0900', '1400'] : ['0900'], cap, limit: cap > 0 ? lim(lab, cap) : 0, girls: labGirls(lab, girlsOk), list: [] };
  });
  const spStudents = students.filter((s) => special.has(s.Batch));
  const regular = students.filter((s) => !special.has(s.Batch));

  // place one batch: whole in the first unit that fits (girls only where allowed), else split over the units in order
  const place = (batch, list, units, useLimit) => {
    const room = (u) => (useLimit ? u.limit : u.cap) - u.list.length;
    const hasG = list.some(isGirl);
    const ok = (u) => u.cap > 0 && (!hasG || u.girls);
    const whole = units.find((u) => ok(u) && room(u) >= list.length);
    if (whole) { whole.list.push(...list); return []; }
    // split: girls only into girls units; keep to as few units as possible, same date first
    let left = list.slice();
    const used = [];
    for (const u of units.filter((x) => x.cap > 0).sort((a, b) => (a.lab.mode === 'Offline') - (b.lab.mode === 'Offline') || room(b) - room(a))) { // labs before classrooms
      if (!left.length) break;
      const fits = left.filter((s) => u.girls || !isGirl(s));
      const n = Math.min(room(u), fits.length);
      if (n <= 0) continue;
      const take = new Set(fits.slice(0, n));
      u.list.push(...left.filter((s) => take.has(s)));
      left = left.filter((s) => !take.has(s));
      used.push(u);
    }
    if (used.length > 1) splits.push(`${batch}: split over ${used.map((u) => `${u.lab.room} (${u.date}${u.pair ? `, pair ${u.pair}` : u.slot ? `, ${L[u.slot]}` : ''})`).join(', ')}`);
    return left;
  };
  let spLeft = [];
  for (const [b, list] of byBatch(spStudents)) spLeft.push(...place(b, list, spUnits, false));
  for (const [b, list] of byBatch(spLeft)) { spLeft = spLeft.filter((s) => s.Batch !== b); spLeft.push(...place(b, list, spUnits, true)); }
  for (const s of spLeft) unseated.push({ ...s, Reason: isGirl(s) ? 'Special batch: no girls seat left at 9:00 AM' : 'Special batch: no seat left at 9:00 AM' });
  const spUsed = (date, lab) => { const u = spUnits.find((x) => x.date === date && x.lab === lab); return u ? u.list.length : 0; };

  // ---- 2. regular units: pairs (2 papers) or single slots (1 paper) for every date and lab
  const units = [];
  for (const date of dates) for (const lab of labs) {
    const sp = date === spDate ? spUsed(date, lab) : 0;
    const g = labGirls(lab, girlsOk);
    if (two) {
      for (const p of MDT_PAIRS) {
        const blocked = p.id === 'B' && sp > 0; // lab used at 9:00 AM: closed at 10:00 AM
        const w = p.slots.map((s) => ws(date, s, lab) - (s === '1400' ? sp : 0));
        const open = !blocked && p.slots.every((s) => ws(date, s, lab) > 0);
        const cap = open ? Math.max(0, Math.min(...w)) : 0;
        units.push({ key: `${date}|${p.id}|${roomKey(lab)}`, date, lab, pair: p.id, slots: p.slots, cap, limit: open ? (cfg.noOverflow ? cap : Math.max(cap, labLimit(lab) - sp)) : 0, girls: g && p.girls, offset: p.id === 'A' ? sp : 0, list: [] });
      }
    } else {
      for (const s of MDT_SLOTS.filter((x) => !x.special)) {
        const blocked = s.id === '1000' && sp > 0;
        const cap = blocked ? 0 : ws(date, s.id, lab);
        units.push({ key: `${date}|${s.id}|${roomKey(lab)}`, date, lab, slot: s.id, slots: [s.id], cap, limit: cap > 0 ? lim(lab, cap) : 0, girls: g && s.id !== '1730', offset: 0, list: [] });
      }
    }
  }
  // a batch stays in one lab on one date: its girls in the girls slots, its boys first in the slots girls cannot use
  // (pair B / 5:30 PM / LAB-2) of that lab and date, then the rest. Dates and labs fill in order.
  // labs first on every day, classrooms (offline) only after all the labs are full
  const offl = (u) => (u.lab.mode === 'Offline' ? 1 : 0);
  units.sort((a, b) => offl(a) - offl(b));
  const labDays = []; for (const o of [0, 1]) for (const date of dates) for (const lab of labs) if ((lab.mode === 'Offline' ? 1 : 0) === o) labDays.push(units.filter((u) => u.date === date && u.lab === lab));
  const placeGroup = (batch, list, useLimit) => {
    const room = (u) => Math.max(0, (useLimit ? u.limit : u.cap) - u.list.length) * (u.cap > 0 ? 1 : 0);
    const girls = list.filter(isGirl), boys = list.filter((x) => !isGirl(x));
    const fill = (people, us) => { let i = 0; for (const u of us) { const n = Math.min(room(u), people.length - i); if (n > 0) { u.list.push(...people.slice(i, i + n)); i += n; } } return people.slice(i); };
    const fits = (us) => us.filter((u) => u.girls).reduce((a, u) => a + room(u), 0) >= girls.length && us.reduce((a, u) => a + room(u), 0) >= list.length;
    const put = (us) => { const gu = us.filter((u) => u.girls).sort((a, b) => room(b) - room(a)), bu = us.filter((u) => !u.girls).sort((a, b) => room(b) - room(a)); fill(girls, gu); const rest = fill(boys, bu); fill(rest, gu); };
    const isOff = (g) => g[0] && g[0].lab.mode === 'Offline';
    // 1. whole in one lab on one day
    const grp = labDays.find((g) => !isOff(g) && fits(g));
    if (grp) { put(grp); return []; }
    // 2. too big for any one lab: split over the labs of one day (operator, 12 Dec 2026: split over labs before halls)
    for (const date of dates) {
      const us = units.filter((u) => u.date === date && u.lab.mode !== 'Offline');
      if (!fits(us)) continue;
      put(us);
      const used = [...new Set(us.filter((u) => u.list.some((x) => x.Batch === batch)).map((u) => u.lab.room))];
      if (used.length > 1) splits.push(`${batch}: split over ${used.join(', ')} on ${date} (no single lab had room for the whole batch)`);
      return [];
    }
    // 3. classrooms (offline): whole in one room on one day
    const off = labDays.find((g) => isOff(g) && fits(g));
    if (off) { put(off); return []; }
    return place(batch, list, units, useLimit);
  };
  const groups = byBatch(regular);
  const ordered = [...groups.filter(([, l]) => l.some(isGirl)), ...groups.filter(([, l]) => !l.some(isGirl))];
  const left = [];
  for (const [b, list] of ordered) left.push(...placeGroup(b, list, false));
  // ---- 3. above working systems, up to the limit: first the lab and date that already hold the batch
  const still = [];
  for (const [b, list] of byBatch(left)) {
    const mine = labDays.filter((g) => g.some((u) => u.list.some((x) => x.Batch === b)));
    const hold = labDays.slice(); labDays.sort((x, y) => mine.includes(y) - mine.includes(x));
    still.push(...placeGroup(b, list, true));
    labDays.splice(0, labDays.length, ...hold);
  }
  for (const s of still) unseated.push({ ...s, Reason: isGirl(s) ? 'No girls seat left (girls: 6:00 AM + 2:00 PM, not LAB-2) on any day' : 'No seat left on any day' });

  // ---- seats: same seat for both papers; specials take the first seats at 2:00 PM, so pair A starts after them
  const all = [...spUnits, ...units];
  for (const u of all) {
    const list = orderSeats(u.list.slice().sort((a, b) => naturalCompare(String(a.Roll_Number), String(b.Roll_Number))), cfg.seatOrder || 'roll', cfg.seatOrder2 || '');
    u.list = list;
    const times = u.slots.map((s) => L[s]);
    list.forEach((s, i) => assigned.push({
      ...s, Mode: u.lab.mode || 'Online', Building: u.lab.building, 'Room No.': u.lab.room, 'Seat No.': (u.offset || 0) + i + 1,
      Date: u.date, _date: u.date, _shifts: times, Paper_1_Time: times[0], Paper_2_Time: times[1] || '',
      Slot: u.kind === 'special' ? 'Special' : u.pair ? `Pair ${u.pair}` : times[0],
      Flag: flags[s.Roll_Number] || (special.has(s.Batch) ? 'Special batch' : ''),
    }));
  }
  const over = all.filter((u) => u.list.length > u.cap).map((u) => ({ date: u.date, slots: u.slots.map((s) => L[s]).join(' + '), lab: u.lab.room, building: u.lab.building, working: u.cap, seated: u.list.length, over: u.list.length - u.cap, limit: u.limit }));
  const totals = all.filter((u) => u.cap > 0 || u.list.length).map((u) => ({ date: u.date, slots: u.slots.map((s) => L[s]).join(' + '), kind: u.kind === 'special' ? 'Special' : u.pair ? `Pair ${u.pair}` : 'Single', lab: u.lab.room, building: u.lab.building, working: u.cap, seated: u.list.length, girls: u.girls }));
  return { assigned, unseated, units: all, report: { splits, over, totals } };
}
