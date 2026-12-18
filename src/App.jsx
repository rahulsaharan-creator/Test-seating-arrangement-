import React, { Fragment, useEffect, useMemo, useRef, useState } from 'react';
import defaults from './data/defaults.json';
import { allocate, naturalCompare, isGirl, roomKey, SEAT_ORDERS, makeRng, shuffle } from './lib/engine.js';
import { buildWorkbookAll, fmtDateDMY, fmtTime } from './lib/exporter.js';
import { buildWorkbookMdt } from './lib/mdtExport.js';
import { noticeData, noticePdf, attendancePdf, smdPdf, feedbackPdf } from './lib/noticePdf.js';
import { allocateMdt, MDT_SLOTS, labGirls } from './lib/multiday.js';
import { readAdmissions, readRooms, readRollList, parseRolls } from './lib/readers.js';
import { groupPhases, seatSummary, fillPreview, rptFill, girlSwap } from './lib/plan.js';
import { useMotion, Num, Seats3D, DoneMark, Scene } from './motion.jsx';
import './ux.css';

const loadExcel = () => import('exceljs').then((m) => m.default || m);
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const STORE = 'seating-settings-v1';
const LAST = 'seating-last-test-v5';
const GAP = 30; // minutes: a room is used again only when the next paper starts at least 30 minutes after the last one ends

const allBuildingsOf = (rooms, labs, order = []) => [...new Set([...order, ...rooms.map((r) => r.building), ...labs.map((r) => r.building)])];
const freshSettings = () => {
  const rooms = JSON.parse(JSON.stringify(defaults.rooms));
  const labs = JSON.parse(JSON.stringify(defaults.labs)).map((l) => ({ ...l, girls: true }));
  const order = allBuildingsOf(rooms, labs, defaults.buildingOrder);
  return { rooms, labs, buildingOrder: order, buildingsOn: order.slice(), girlsOk: {}, cbGroups: [], pins: {}, girlsLate: { on: null, after: '17:30' }, seatOrder: '', apart: null };
};
function loadSettings() {
  try {
    const s = JSON.parse(localStorage.getItem(STORE));
    if (s && s.rooms) {
      const f = freshSettings();
      // Capacity changes now belong to one test (paper.cap / paper.labCap): the saved room list keeps the original capacity
      const orig = (r) => { const { base, ...x } = r; return base != null ? { ...x, capacity: Number(base) } : x; };
      const labs = (s.labs || f.labs).map((l) => orig({ girls: true, ...l }));
      const rooms = s.rooms.map(orig);
      const order = allBuildingsOf(rooms, labs, s.buildingOrder || f.buildingOrder);
      // Seating rules and the rooms kept for monitoring / due fee students are never carried over: the operator
      // answers them for every seating (nothing is pre-selected)
      const { seatOrder, seatOrder2, apart, pins, phaseText, ...keep } = s;
      return { ...f, ...keep, rooms, labs, buildingOrder: order, buildingsOn: s.buildingsOn || order.slice(), girlsLate: { on: null, after: (s.girlsLate && s.girlsLate.after) || '17:30' }, pins: {}, apart: null, seatOrder: '' };
    }
  } catch { /* storage unavailable or empty */ }
  return freshSettings();
}
// The admission list file is kept in this browser (IndexedDB) until the operator replaces or removes it
const IDB = 'seating-files';
const idb = () => new Promise((res, rej) => { const r = indexedDB.open(IDB, 1); r.onupgradeneeded = () => r.result.createObjectStore('files'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
async function fileSave(key, v) {
  try { const db = await idb(); await new Promise((res, rej) => { const t = db.transaction('files', 'readwrite'); if (v == null) t.objectStore('files').delete(key); else t.objectStore('files').put(v, key); t.oncomplete = res; t.onerror = () => rej(t.error); }); } catch { /* storage unavailable */ }
}
async function fileLoad(key) {
  try { const db = await idb(); return await new Promise((res) => { const g = db.transaction('files').objectStore('files').get(key); g.onsuccess = () => res(g.result || null); g.onerror = () => res(null); }); } catch { return null; }
}
// A batch code used in two courses (RR7 in IMPULSE and in IMPULSE OLD) is two batches: it is shown and seated as
// "RR7 (IMPULSE)" and "RR7 (IMPULSE OLD)", so each course keeps all its students
function splitShared(r) {
  const cs = {};
  for (const s of r.students) (cs[s.Batch] ||= new Set()).add(String(s.Course || '').trim());
  const shared = new Set(Object.keys(cs).filter((b) => cs[b].size > 1));
  if (!shared.size) return r;
  return { ...r, shared: [...shared].sort(naturalCompare), students: r.students.map((s) => (shared.has(s.Batch) ? { ...s, Batch: `${s.Batch} (${String(s.Course || '').trim() || 'Other'})` } : s)) };
}
const uid = () => Math.random().toString(36).slice(2, 8);
// A test: its courses and one or more papers (stored as slots).
// A paper (slot): name, 1 or 2 shifts and their times, mode (Online / Offline / Both), phases, batches
// (online ones listed in online when the mode is Both), labs, buildings and removed rooms.
const newSlot = (start = '09:00', end = '12:00') => {
  const s2 = hhmm(mins(end) + 120);
  return { id: uid(), name: '', mode: '', phases: [], start, end, two: false, s2: { start: s2, end: hhmm(mins(s2) + (mins(end) - mins(start))) }, batches: [], online: [], off: [], labs: null, buildings: null, roomsOff: [] };
};
// A time slot in 1 shift, or in 2 shifts with the same seating (a student keeps one seat; an attendance sheet per shift)
const slotLabel = (s) => (s.two ? `${range(s)} and ${range(s.s2)}` : range(s));
const slotOk = (s) => shiftOk(s) && (!s.two || (shiftOk(s.s2) && mins(s.s2.start) >= mins(s.end)));
const slotName = (p, s) => (s.name || '').trim() || `Paper ${p.slots.indexOf(s) + 1}`;
// Papers of a test that sit at the same time (or less than GAP minutes apart) are seated together in one seating;
// papers at different times each get their own seating on the same labs and rooms (seats are used again).
const shiftsOfSlot = (s) => (s.two ? [{ start: s.start, end: s.end }, s.s2] : [{ start: s.start, end: s.end }]);
const slotsClash = (a, b) => shiftsOfSlot(a).some((x) => shiftsOfSlot(b).some((y) => clash(x, y)));
function timeGroupsOf(p) {
  const used = p.slots.filter((s) => s.batches.length).sort((a, b) => mins(a.start) - mins(b.start));
  const out = [];
  for (const s of used) {
    // RPT special batches seated separately: always their own seating (their labs are blocked for the others at that time)
    if (s.top) { out.push([s]); continue; }
    // join every group this paper clashes with (a paper can link two groups)
    const hit = out.filter((g) => !g.some((x) => x.top) && g.some((x) => slotsClash(x, s)));
    const merged = hit.flat().concat([s]);
    for (const g of hit) out.splice(out.indexOf(g), 1);
    out.push(merged);
  }
  return out.map((g) => g.sort((a, b) => mins(a.start) - mins(b.start))).sort((a, b) => mins(a[0].start) - mins(b[0].start));
}
const newPaper = () => ({ id: uid(), name: '', courses: [], slots: [newSlot()], done: false });
// The test setup always starts empty (test type, papers, courses, phases, batches, times): nothing is carried over from
// an earlier test. Only the admission page (step 1) keeps what was entered before.
function initialTest() {
  try { localStorage.removeItem(LAST); } catch { /* ignore */ }
  return { title: '', date: '', papers: [newPaper()] };
}
// Work in progress stays in this browser (like the Counselling Planner): a refresh opens the same step with the same
// test, papers, lists and paper codes; the seating is made again with the same shuffle, so every seat is the same
const PROGRESS = 'seating-progress-v2';
// progress saved by the earlier version (v1: online batches listed) is carried over, so an update never loses work
const saved = (() => {
  try {
    const v2 = JSON.parse(localStorage.getItem(PROGRESS));
    const v1 = JSON.parse(localStorage.getItem('seating-progress-v1'));
    const empty = (x) => !x || !x.test || !(x.test.papers || []).some((p) => (p.courses || []).length);
    if (!empty(v2) || empty(v1)) { if (v1 && !empty(v2)) localStorage.removeItem('seating-progress-v1'); return v2 || null; }
    const papers = (v1.test.papers || []).map((p) => ({ ...p, slots: (p.slots || []).map((x) => ({ ...x, off: x.off || (x.mode === 'Both' ? (x.batches || []).filter((b) => !(x.online || []).includes(b)) : []) })) }));
    return { ...v1, test: { ...v1.test, papers } };
  } catch { return null; }
})();
const was = (k, d) => (saved && saved[k] !== undefined ? saved[k] : d);

const pl = (n, w) => `${n.toLocaleString('en-IN')} ${w}${n === 1 ? '' : /(ch|sh|s|x)$/.test(w) ? 'es' : 's'}`;
const mins = (t) => { const [h, m] = String(t || '0:0').split(':').map(Number); return h * 60 + m; };
const hhmm = (m) => `${String(Math.floor(Math.min(m, 1439) / 60)).padStart(2, '0')}:${String(Math.min(m, 1439) % 60).padStart(2, '0')}`;
// A paper's shifts. Two shifts: the same students and the same seats, an attendance sheet for each shift.
const shiftsOf = (p) => (p.shifts ? p.shifts : p.two ? [{ label: 'Shift 1', ...p.s1 }, { label: 'Shift 2', ...p.s2 }] : [{ label: '', ...p.s1 }]);
// Online time of a paper: online students may sit at a different time from offline students (default: same as Shift 1)
const onlineOf = (p) => (p.mode === 'Both' && p.online && p.online.start ? p.online : p.s1 || shiftsOf(p)[0]);
const windowOf = (p) => {
  const sh = shiftsOf(p), on = onlineOf(p);
  return { start: hhmm(Math.min(...sh.map((x) => mins(x.start)), mins(on.start))), end: hhmm(Math.max(...sh.map((x) => mins(x.end)), mins(on.end))) };
};
// Two seatings at exactly the same time (same shifts) may share a room (each uses the other's empty seats). Seatings at
// different times less than 30 minutes apart may not: the room must be empty for the next paper, so it is closed.
const shiftKey = (list) => list.map((x) => `${x.start}-${x.end}`).sort().join(',');
const clash = (x, y) => mins(x.start) < mins(y.end) + GAP && mins(y.start) < mins(x.end) + GAP;
const overlaps = (a, b) => a.id === b.id || shiftsOf(a).some((x) => shiftsOf(b).some((y) => clash(x, y)));
const range = (s) => `${fmtTime(s.start)}${s.end ? ` to ${fmtTime(s.end)}` : ''}`;
const shiftText = (p) => shiftsOf(p).map((s) => (s.label ? `${s.label} ${range(s)}` : range(s))).join(' · ');
const paperTime = (p) => (p.mode === 'Both' ? `Offline ${shiftText(p)} · Online ${range(onlineOf(p))}` : shiftText(p));
const shiftOk = (s) => s.start && s.end && mins(s.end) > mins(s.start);

const Ico = {
  lab: <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><rect x="3" y="4" width="18" height="12" rx="2" /><path d="M8 20h8M12 16v4" /></svg>,
  room: <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M4 20V9l8-5 8 5v11" /><path d="M9 20v-6h6v6" /></svg>,
  upload: <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M12 16V4M7 9l5-5 5 5M4 20h16" /></svg>,
  down: <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M12 4v12M7 11l5 5 5-5M4 20h16" /></svg>,
  bin: <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M3 6h18M8 6V4h8v2M6 6l1 14h10l1-14" /></svg>,
  plus: <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.4" strokeLinecap="round" aria-hidden="true"><path d="M12 5v14M5 12h14" /></svg>,
  spark: <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="m12 3 1.9 5.8L20 10l-4.9 3.6L16.5 20 12 16.5 7.5 20l1.4-6.4L4 10l6.1-1.2z" /></svg>,
  file: <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z" /><path d="M14 3v6h6M8 13h8M8 17h5" /></svg>,
};

// Blank Excel templates, made in the browser
const TEMPLATES = {
  admission: { file: 'Admission_list_template.xlsx', sheets: [['Admission list', ['Roll_Number', 'Student_Name', 'Gender', 'Course', 'Batch', 'Medium', 'Status', 'Father_Name', 'Contact_Number', 'DOB']]] },
  rooms: { file: 'Room_list_template.xlsx', sheets: [['Room_Capacity', ['Building', 'Room No.', 'Seating Capacity', 'Note']], ['LAB_Capacity', ['Building', 'Lab', 'Capacity', 'Total systems']]] },
  rolls: { file: 'Roll_number_list_template.xlsx', sheets: [['Students', ['Roll_Number']]] },
};
async function downloadTemplate(kind) {
  const ExcelJS = await loadExcel();
  const wb = new ExcelJS.Workbook();
  for (const [name, heads] of TEMPLATES[kind].sheets) {
    const ws = wb.addWorksheet(name);
    ws.columns = heads.map((h) => ({ header: h, key: h, width: Math.max(14, h.length + 4) }));
    ws.getRow(1).font = { bold: true };
  }
  saveBlob(new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), TEMPLATES[kind].file);
}
function saveBlob(blob, name) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = name; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

// In-app confirm dialog: askConfirm(text, okLabel, danger) resolves true or false
let confirmHost = null;
const askConfirm = (text, ok = 'Continue', danger = false) => new Promise((res) => (confirmHost ? confirmHost({ text, ok, danger, res }) : res(window.confirm(text))));
function ConfirmHost() {
  const [q, setQ] = useState(null);
  const okRef = useRef(null);
  useEffect(() => { confirmHost = setQ; return () => { confirmHost = null; }; }, []);
  useEffect(() => { if (q && okRef.current) okRef.current.focus(); }, [q]);
  if (!q) return null;
  const done = (v) => { q.res(v); setQ(null); };
  return (
    <div className="modal-bg" onClick={() => done(false)} onKeyDown={(e) => { if (e.key === 'Escape') done(false); }}>
      <div className="modal" role="alertdialog" aria-modal="true" aria-labelledby="modal-t" onClick={(e) => e.stopPropagation()}>
        <p id="modal-t">{q.text}</p>
        <div className="modal-act">
          <button className="btn secondary" onClick={() => done(false)}>Cancel</button>
          <button ref={okRef} className={`btn primary ${q.danger ? 'danger' : ''}`} onClick={() => done(true)}>{q.ok}</button>
        </div>
      </div>
    </div>
  );
}

// Mode of a batch in a test (from its papers), and of a group of batches: Online, Offline or Both
const batchModeOf = (p, b) => { const m = new Set((p.slots || []).filter((s) => s.batches.includes(b)).map((s) => (s.mode === 'Both' ? ((s.off || []).includes(b) ? 'Offline' : 'Online') : s.mode || 'Both'))); return m.size === 1 ? [...m][0] : 'Both'; };
const groupMode = (p, g) => { const m = new Set(g.batches.map((b) => batchModeOf(p, b))); return m.size === 1 ? [...m][0] : 'Both'; };
const TILE_IC = { students: '⇪', test: '☑', special: '★', systems: '⇄', mode: '⇄', labs: '▣', rooms: '▦', smd: '#', result: '✓' };
const STEPS = [
  { id: 'students', label: 'Admission list' },
  { id: 'test', label: 'Test & papers' },
  { id: 'special', label: 'Monitoring & due fee' },
  { id: 'systems', label: 'Online / Offline' },
  { id: 'mode', label: 'Online / Offline' },
  { id: 'labs', label: 'Online seating' },
  { id: 'rooms', label: 'Offline seating' },
  { id: 'smd', label: 'Paper codes for SMD sheet' },
  { id: 'result', label: 'Seating' },
];

export default function App() {
  const [step, setStep] = useState(() => was('step', 'students'));
  // SMD sheet: paper codes and the batches in each, asked on step 7 (Paper codes) before the seating opens
  const [smdCodes, setSmdCodes] = useState(() => was('smdCodes', []));
  // the seating rules and kept rooms are asked fresh for each test, but a refresh keeps the ones of the test in progress
  const [settings, setSettings] = useState(() => ({ ...loadSettings(), ...was('rules', {}) }));
  const [adm, setAdm] = useState(null);
  const [busy, setBusy] = useState('');
  const [error, setError] = useState('');
  const [notice, setNotice] = useState('');
  const [test, setTest] = useState(() => was('test', null) || initialTest());
  const [cur, setCur] = useState(() => was('cur', ''));
  const [studentMode, setStudentMode] = useState(() => was('studentMode', {}));
  const [lists, setLists] = useState(() => was('lists', { Monitoring: [], 'Due fee': [] }));
  const [seed, setSeed] = useState(() => was('seed', Math.floor(Math.random() * 1e9)));
  const [mdtReport, setMdtReport] = useState(null); // multi-day test: splits, labs above working systems, totals
  const [results, setResults] = useState(null); // [{ paper (one time slot), index, result, batches, students, overlapsWith }]
  const [view, setView] = useState(() => was('view', 0));
  const [sumOpen, setSumOpen] = useState(false);
  // Capacity changed on step 1 for rooms and labs kept for monitoring / due fee students (this session only)
  const [pinCap, setPinCap] = useState(() => was('pinCap', {}));
  const remake = useRef(!!(saved && saved.made));
  const madeKey = useRef('');
  const trialCache = useRef(new Map());
  const [showErr, setShowErr] = useState(false);
  const reachAt = useRef(0);
  const lastAt = useRef(0);
  const dirRef = useRef('fwd');
  useMotion();

  useEffect(() => {
    try { localStorage.setItem(STORE, JSON.stringify(settings)); } catch { /* ignore */ }
  }, [settings]);
  const inputsKey = JSON.stringify([adm ? adm.savedAt || adm.fileName : '', settings, lists, pinCap, studentMode, test.date, test.kind, test.mdt,
    test.papers.map(({ done, ...p }) => p)]);
  useEffect(() => {
    if (remake.current) return; // wait until the saved seating is made again
    try { localStorage.setItem(PROGRESS, JSON.stringify({ step, smdCodes, test, cur, studentMode, lists, seed, view, pinCap, made: !!results, rules: { seatOrder: settings.seatOrder, seatOrder2: settings.seatOrder2, apart: settings.apart, pins: settings.pins, girlsLate: settings.girlsLate } })); } catch { /* ignore */ }
  }, [step, smdCodes, test, cur, studentMode, lists, seed, view, pinCap, results, settings]);
  useEffect(() => {
    window.scrollTo(0, 0); setSumOpen(false);
    // phones: keep the current step visible in the step bar
    const on = document.querySelector('.tiles .tile.on');
    if (on && on.parentElement) on.parentElement.scrollLeft = on.offsetLeft - 16;
  }, [step]);

  const batches = useMemo(() => {
    if (!adm) return [];
    const m = {};
    for (const s of adm.students) {
      m[s.Batch] ||= { batch: s.Batch, course: s.Course, count: 0, girls: 0 };
      m[s.Batch].count++;
      if (isGirl(s)) m[s.Batch].girls++;
    }
    return Object.values(m).sort((a, b) => naturalCompare(a.batch, b.batch));
  }, [adm]);
  const batchMap = useMemo(() => Object.fromEntries(batches.map((b) => [b.batch, b])), [batches]);
  const studentsByBatch = useMemo(() => {
    const m = {};
    for (const s of adm?.students || []) (m[s.Batch] ||= []).push(s);
    for (const k of Object.keys(m)) m[k].sort((a, b) => naturalCompare(String(a.Roll_Number), String(b.Roll_Number)));
    return m;
  }, [adm]);
  // Students of one batch at one time slot: all of them, or the part given by s.parts[batch] = [from, to) (RPT splits a
  // batch across times when a time has fewer lab seats than students)
  // s.rolls[batch]: the exact students after the RPT girls rule moved some of them (wins over s.parts)
  const stuOf = (s, b) => { const all = studentsByBatch[b] || [], pt = s.parts && s.parts[b]; if (s.rolls && s.rolls[b]) { const set = new Set(s.rolls[b]); return all.filter((x) => set.has(x.Roll_Number)); } return pt ? all.slice(pt[0], pt[1]) : all; };
  const courses = useMemo(() => [...new Set(batches.map((b) => b.course).filter((c) => String(c || '').trim()))].sort(naturalCompare), [batches]);
  // No Course column (or all empty): skip the course question, every batch sits under 'Other' and setup starts with phases
  const noCourse = batches.length > 0 && courses.length === 0;
  // Phase = batch code without its trailing digits (the pasted phase list was removed from step 1)
  const phases = useMemo(() => groupPhases(batches, []), [batches]);

  const papers = test.papers;
  const curP = papers.find((p) => p.id === cur) || null;
  // Any change to a paper means its seating must be prepared again
  const setPaper = (id, patch) => setTest((t) => ({ ...t, papers: t.papers.map((p) => (p.id === id ? { ...p, ...patch, done: false } : p)) }));
  const setSlot = (p, sid, patch) => setPaper(p.id, { slots: p.slots.map((s) => (sid === '*' || s.id === sid || (Array.isArray(sid) && sid.includes(s.id)) ? { ...s, ...patch } : s)) });

  // Phase owner (a phase is in one paper only) and batch owner (a batch is in one time slot only)
  const ownerOf = {}, slotOf = {};
  for (const p of papers) for (const s of p.slots) {
    for (const k of s.phases) ownerOf[k] ||= s.id;
    for (const b of s.batches) slotOf[b] ||= { paper: p.id, slot: s.id };
  }
  const phaseBatches = (s) => phases.filter((g) => s.phases.includes(g.key)).flatMap((g) => g.batches);
  const modeIn = (p, s, b) => (s.mode === 'Online' ? 'Online' : s.mode === 'Offline' ? 'Offline' : (s.off || []).includes(b) ? 'Offline' : 'Online');
  const labsOn = settings.labs.filter((l) => l.enabled && Number(l.capacity) > 0);
  const roomsOn = settings.rooms.filter((r) => r.enabled && Number(r.capacity) > 0);
  // Capacity changed for one test only: p.cap (classrooms) and p.labCap (labs) map a room key to its seats for that test.
  // base keeps the original capacity, shown in the Excel file. Other tests always start from the original room list.
  const withCap = (list, m) => (m ? list.map((r) => (m[roomKey(r)] != null ? { ...r, base: Number(r.capacity), capacity: Math.max(0, Number(m[roomKey(r)]) || 0) } : r)) : list);
  const labsOf = (p) => withCap(labsOn, { ...pinCap, ...((p && p.labCap) || {}) });
  // Lab seats for ONE time only (operator, 17 Dec 2026): RPT keeps them on the test (p.rpt.capAt[time index]), PRT on
  // the paper's time (s.labCap). They win over the seats changed for all times (p.labCap).
  const timeIdx = (s) => { const m = /-t(\d+)$/.exec(String((s && s.id) || '')); return m ? Number(m[1]) : null; };
  const timeCapOf = (p, s) => { if (!p || !s) return {}; if (p.rpt && (test.kind || 'PRT') === 'RPT') { const k = timeIdx(s); return k == null ? {} : ((p.rpt.capAt || {})[k] || {}); } return s.labCap || {}; };
  const labsAt = (p, s) => withCap(labsOn, { ...pinCap, ...((p && p.labCap) || {}), ...timeCapOf(p, s) });
  const seatsAtOf = (p) => ((p.rpt && p.rpt.times) || []).map((_, k) => sumSeats(general(withCap(labsOn, { ...pinCap, ...(p.labCap || {}), ...((p.rpt.capAt || {})[k] || {}) }), k)));
  const roomsOf = (p) => withCap(roomsOn, { ...pinCap, ...((p && p.cap) || {}) });
  // Until the operator picks labs and buildings for a time slot, every lab and every building in use counts for the estimate
  // Rooms and labs kept for monitoring or due fee students are always part of the seating (and of every seat count),
  // even when their building is not ticked, so the counts match what the seating really uses.
  const pinKeys = new Set(['Monitoring', 'Due fee'].filter((f) => lists[f].length).flatMap((f) => settings.pins[f] || []));
  // Rooms and labs kept for monitoring / due fee students are theirs only: no other student sits there at that time.
  // So they never count as seats for the others, and students who have a kept seat of their kind (lab for online,
  // classroom for offline) are not counted against the other seats either.
  const labKeySet = new Set(settings.labs.map(roomKey));
  const keptKind = (f, online) => (lists[f] || []).length > 0 && (settings.pins[f] || []).some((k) => labKeySet.has(k) === online);
  // RPT (operator, 18 Dec 2026): settings.monTime = the one time all monitoring students write. Their kept rooms and labs
  // are theirs at that time only; at the other times everyone may sit there.
  const monT = () => { const t = (test.kind || 'PRT') === 'RPT' ? settings.monTime : null; const n = Math.max(0, ...papers.map((p) => ((p.rpt && p.rpt.times) || []).length)); return t != null && t < n ? t : null; };
  const pinKeysNoMon = new Set(['Due fee'].filter((f) => lists[f].length).flatMap((f) => settings.pins[f] || []));
  const pinKeysAt = (k) => (monT() == null || k == null || k === monT() ? pinKeys : pinKeysNoMon);
  const general = (list, k = null) => { const pk = pinKeysAt(k); return list.filter((r) => !pk.has(roomKey(r))); };
  // Labs and buildings picked for the test's special batches always belong to its seats
  // Special batch groups (p.special): each group = some of the marked special batches + the labs / buildings picked for them.
  // A group whose batches all sit offline uses its labs as offline seats; otherwise its labs are online seats.
  // PRT: special batches and their labs / buildings belong to one paper (s.spec = marked batches, s.special = groups), so a
  // second paper starts with none and the operator picks its own. RPT: they belong to the whole test (p.top, p.special).
  const isRpt = (test.kind || 'PRT') === 'RPT';
  const rptTimes = isRpt ? ((papers.find((p) => p.rpt && p.rpt.times) || {}).rpt || { times: [] }).times : [];
  const specOf = (p, s) => (isRpt ? p : s ? { top: (s.spec || []).filter((b) => s.batches.includes(b)), special: s.special || [] } : null);
  const modeSrc = (p, s) => (isRpt || !s ? p : { slots: [s] });
  const specGroups = (p, s) => { const o = specOf(p, s); return o && (o.top || []).length && !(o.topSep && o.topSep.on) ? (o.special || []).map((g) => ({ ...g, only: g.share === false, batches: g.batches.filter((b) => o.top.includes(b)) })).filter((g) => g.batches.length) : []; };
  const topLabsOf = (p, s) => specGroups(p, s).filter((g) => groupMode(modeSrc(p, s), g) !== 'Offline').flatMap((g) => g.labs || []);
  const topOffLabsOf = (p, s) => specGroups(p, s).filter((g) => groupMode(modeSrc(p, s), g) === 'Offline').flatMap((g) => g.labs || []);
  const topBldsOf = (p, s) => specGroups(p, s).filter((g) => groupMode(modeSrc(p, s), g) !== 'Online').flatMap((g) => g.blds || []);
  // Special labs / buildings of the papers that sit together with paper s (one card on the Online / Offline seating steps)
  const groupTop = (p, s, fn) => [...new Set(p.slots.filter((x) => (planOf(s).ids || [s.id]).includes(x.id)).flatMap((x) => fn(p, x)))];
  // RPT special batches seated separately: their labs and the rooms of their buildings are blocked for every other student
  // at their time (at other times those labs and rooms are free for everyone)
  // Only labs / buildings kept for one special batch ("only this batch") are blocked; shared ones give their empty seats away
  const blockedOf = (p, s) => {
    const rows = s.rows ? s.rows.filter((x) => !x.share) : [{ labs: s.labs || [], blds: s.buildings || [] }];
    const bl = rows.flatMap((x) => x.blds || []);
    return new Set([...rows.flatMap((x) => x.labs || []), ...roomsOf(p).filter((r) => bl.includes(r.building)).map(roomKey)]);
  };
  // special batches' labs and buildings: at their own time, the shared ones give their empty seats; at another time less
  // than 30 minutes away all of them are closed
  const allOf = (p, t) => new Set([...(t.labs || []), ...roomsOf(p).filter((r) => (t.buildings || []).includes(r.building)).map(roomKey)]);
  const blockedAt = (p, list) => { const out = new Set(); for (const t of p.slots.filter((x) => x.top)) if (list.some((s) => slotsClash(s, t))) { const same = list.every((s) => shiftKey(shiftsOfSlot(s)) === shiftKey(shiftsOfSlot(t))); for (const k of same ? blockedOf(p, t) : allOf(p, t)) out.add(k); } return out.size ? out : null; };
  // A time that overlaps the special batches' own seating never counts (or uses) their blocked labs and rooms
  const blockedFor = (s, p) => (p && !s.top ? blockedAt(p, [s]) : null);
  const notBlocked = (s, p, list) => { const b = blockedFor(s, p); return b ? list.filter((r) => !b.has(roomKey(r))) : list; };
  const slotLabs = (s, p) => notBlocked(s, p, s.labs ? labsAt(p, s).filter((l) => s.labs.includes(roomKey(l)) || pinKeysAt(timeIdx(s)).has(roomKey(l)) || topLabsOf(p, s).includes(roomKey(l))) : labsAt(p, s));
  // Labs used for offline students (Offline seating step): never a lab the same test uses for online students
  const slotOffLabs = (s, p) => { const on = new Set(slotLabs(s, p).map(roomKey)); const offTop = new Set(topOffLabsOf(p, s)); return labsAt(p, s).filter((l) => ((s.labs && (s.offLabs || []).includes(roomKey(l))) || offTop.has(roomKey(l))) && !on.has(roomKey(l))); };
  const slotBuildings = (s) => s.buildings || settings.buildingsOn;
  const slotRooms = (s, p) => notBlocked(s, p, roomsOf(p)).filter((r) => (slotBuildings(s).includes(r.building) && !s.roomsOff.includes(roomKey(r))) || pinKeysAt(timeIdx(s)).has(roomKey(r)) || topBldsOf(p, s).includes(r.building));
  const sumSeats = (list) => list.reduce((a, r) => a + Number(r.capacity || 0), 0);
  const countSlot = (p, s) => {
    const c = { online: 0, offline: 0 };
    for (const b of s.batches) for (const st of stuOf(s, b)) {
      const on = ((s.mode === 'Both' && studentMode[st.Roll_Number]) || modeIn(p, s, b)) === 'Online';
      if (flags[st.Roll_Number] && keptKind(flags[st.Roll_Number], on)) continue;
      c[on ? 'online' : 'offline']++;
    }
    return c;
  };
  const sumSlot = (p, s) => seatSummary({ ...countSlot(p, s), labSeats: sumSeats(general(slotLabs(s, p), timeIdx(s))), roomSeats: sumSeats(general(slotRooms(s, p), timeIdx(s))) + sumSeats(general(slotOffLabs(s, p), timeIdx(s))) });
  const addUp = (list) => list.reduce((a, x) => { for (const k of Object.keys(x)) a[k] = (a[k] || 0) + x[k]; return a; }, {});
  // PRT: every special batch needs its labs or buildings and the "other batches" answer
  const prtSpecMiss = (p) => (isRpt ? [] : p.slots.flatMap((s) => (s.spec || []).filter((b) => s.batches.includes(b)).filter((b) => {
    const g = (s.special || []).find((x) => x.batches.includes(b)), m = batchModeOf({ slots: [s] }, b);
    return !g || g.share == null || !((m === 'Offline' ? [] : g.labs || []).length + (m === 'Online' ? [] : g.blds || []).length);
  })));
  const paperOk = (p) => !!(p.courses.length && p.slots.length && p.slots.every((s) => slotOk(s) && s.mode && s.phases.length && s.batches.length));
  // ---- Multi-day online test (third type, 12 Dec 2026): dates, papers, batches, special batches, working systems
  const isMdt = test.kind === 'MDT';
  // like RPT: course and phases; a start date and a number of days (operator, 12 Dec 2026)
  const mdt = { ...MDT_NEW, ...(test.mdt || {}) };
  const mdtDates = mdt.start ? Array.from({ length: Math.max(1, Number(mdt.days) || 1) }, (_, k) => addDays(mdt.start, k)) : [];
  mdt.batches = phases.filter((g) => (mdt.phases || []).includes(g.key)).flatMap((g) => g.batches.map((b) => b.batch));
  const setMdt = (patch) => setTest((t) => { const m = { ...MDT_NEW, ...(t.mdt || {}), ...patch }; return { ...t, mdt: m, date: m.start || '' }; });
  const mdtStudents = isMdt ? mdt.batches.flatMap((b) => studentsByBatch[b] || []) : [];
  const mdtOk = isMdt && mdtDates.length > 0 && mdtStudents.length > 0;
  // where they sit, like RPT (operator, 12 Dec 2026): online = the labs ticked, offline = the rooms of the buildings
  // ticked, both = labs first and the rest offline; each place at its capacity (lab seats can change for this test)
  const mdtBlds = mdt.blds || settings.buildingOrder.filter((b) => roomsOn.some((r) => r.building === b));
  const mdtPlaces = !isMdt || !mdt.mode ? [] : [
    ...(mdt.mode !== 'Offline' ? labsOn.filter((l) => !(mdt.labsOff || []).includes(roomKey(l))).map((l) => ({ ...l, base: Number(l.capacity), capacity: (mdt.cap || {})[roomKey(l)] ?? Number(l.capacity), mode: 'Online' })) : []),
    ...(mdt.mode !== 'Online' ? settings.buildingOrder.filter((b) => mdtBlds.includes(b)).flatMap((b) => roomsOn.filter((r) => r.building === b)).map((r) => ({ ...r, mode: 'Offline' })) : []),
  ];
  const mdtReady = mdtOk && mdtPlaces.length > 0;
  const setupReady = (p) => (isMdt ? mdtOk : (test.kind || 'PRT') === 'RPT' ? !!(p.courses.length && p.rpt && p.rpt.phases.length) : !!(p.courses.length && p.slots.length && p.slots.every((s) => slotOk(s) && s.phases.length && s.batches.length)));

  // Special students: Monitoring and Due fee from the lists on step 1, Special batch from the Top ticks
  const flags = useMemo(() => {
    const f = {};
    // A student on both lists is seated once, with the due fee students
    for (const r of lists.Monitoring) f[r] = 'Monitoring';
    for (const r of lists['Due fee']) f[r] = 'Due fee';
    return f;
  }, [lists]);
  // Special batch students of one test (top ticks belong to the test and are never saved); monitoring and due fee win
  const flagsOf = (p, used = []) => { const f = {}; for (const b of (isRpt ? (p && p.top) || [] : used.flatMap((s) => specOf(p, s).top))) for (const x of studentsByBatch[b] || []) f[x.Roll_Number] = 'Special batch'; return { ...f, ...flags }; };
  const appearingRolls = isMdt ? new Set(mdtStudents.map((x) => x.Roll_Number)) : new Set(papers.flatMap((p) => p.slots.flatMap((s) => s.batches.flatMap((b) => stuOf(s, b).map((x) => x.Roll_Number)))));
  const appearing = appearingRolls.size;
  const flagCount = (f) => [...appearingRolls].filter((r) => flags[r] === f).length;
  // Step 1: rooms (offline) and labs (online) that can be kept for monitoring / due fee students, with step-1 capacity
  const pinRooms = withCap(roomsOn, pinCap), pinLabs = withCap(labsOn, pinCap);
  const pinSeatOf = new Map([...pinRooms, ...pinLabs].map((r) => [roomKey(r), Number(r.capacity) || 0]));
  const admRolls = useMemo(() => new Set((adm?.students || []).map((x) => String(x.Roll_Number))), [adm]);
  // Students of a list found in the admission list (a student on both lists is seated with the due fee students only)
  // (operator, 12 Dec 2026): count only the students of the batches picked for the test, so the rooms kept match them
  const testRolls = new Set([...appearingRolls].map(String));
  const listNeed = (f) => { const due = new Set(lists['Due fee'].map(String)); const inTest = testRolls.size ? testRolls : admRolls; return lists[f].filter((r) => inTest.has(String(r)) && (f === 'Due fee' || !due.has(String(r)))).length; };
  const keptSeats = (f) => (settings.pins[f] || []).reduce((a, k) => a + (pinSeatOf.get(k) || 0), 0);
  const special = ['Monitoring', 'Due fee'].map((f) => ({ flag: f, n: flagCount(f), need: listNeed(f), seats: keptSeats(f), kept: keptSeats(f) > 0 })).filter((x) => x.n || x.need);
  const setPinCapOf = (k, v) => setPinCap((m) => { const x = { ...m }; const base = [...roomsOn, ...labsOn].find((r) => roomKey(r) === k); if (base && Number(v) === Number(base.capacity)) delete x[k]; else x[k] = Math.max(0, Number(v) || 0); return x; });
  // What stops Continue on step 1: seating rules not answered
  const step1Errors = [
    ...(!settings.seatOrder ? ['Seating rules: choose the seat order.'] : !settings.seatOrder2 ? ['Seating rules: choose the second seat rule (or No second rule).'] : []),
    ...(settings.girlsLate?.on == null ? ['Seating rules: answer the RPT girls rule (Yes or No).'] : []),
    ...(settings.apart == null ? ['Seating rules: answer “keep brothers and sisters apart” (Yes or No).'] : []),
  ];
  // What stops Continue on the monitoring / due fee step: students of the test without enough kept seats
  const specialErrors = isMdt ? [] : [
    ...['Monitoring', 'Due fee'].flatMap((f) => {
      const need = lists[f].length ? listNeed(f) : 0, seats = keptSeats(f);
      if (!need) return [];
      if (!seats) return [`${f} students: no room or lab picked for ${pl(need, 'student')}.`];
      return seats < need ? [`${f} students: ${pl(need, 'student')} but only ${pl(seats, 'seat')} picked. Pick ${need - seats} more seats (another room or lab, or a higher capacity).`] : [];
    }),
  ];
  // One unit per test: all its papers are seated together, in one seating, on the same labs and rooms.
  // Tests are grouped by time: tests that overlap share the labs and rooms.
  const allSlots = papers.flatMap((p, i) => timeGroupsOf(p).map((used, gi, all) => {
    const w = { start: hhmm(Math.min(...used.map((x) => mins(x.start)))), end: hhmm(Math.max(...used.map((x) => mins(x.two ? x.s2.end : x.end)))) };
    const shifts = used.flatMap(shiftsOfSlot);
    const labs = new Map(), rooms = new Map();
    for (const x of used) { for (const l of general(slotLabs(x, p))) labs.set(roomKey(l), l); for (const r of general(slotRooms(x, p))) rooms.set(roomKey(r), r); for (const l of general(slotOffLabs(x, p))) rooms.set(roomKey(l), l); }
    // PRT special batch kept "only" in its labs: the seats it leaves empty there are seats nobody else gets, so the
    // labs count only the seats it fills (the offline count then matches the seating)
    if (!isRpt) for (const x of used) for (const g of specGroups(p, x)) {
      if (!g.only) continue;
      let left = g.batches.reduce((a, b) => a + (studentsByBatch[b] || []).filter((st) => !flags[st.Roll_Number] && modeIn(p, x, b) === 'Online').length, 0);
      for (const k of g.labs || []) { const l = labs.get(k); if (!l) continue; const use = Math.min(Number(l.capacity) || 0, left); left -= use; labs.set(k, { ...l, capacity: use }); }
    }
    return {
      p, s: used[0], used, w, shifts, name: `${(p.name || '').trim() || `Test ${i + 1}`}${all.length > 1 ? ` · ${used.map((x) => slotName(p, x)).join(' + ')}` : ''}`,
      c: addUp(used.map((x) => countSlot(p, x)).concat([{ online: 0, offline: 0 }])),
      labs: [...labs.values()], rooms: [...rooms.values()],
      labsSet: used.some((x) => x.labs && x.labs.length), roomsSet: used.some((x) => x.buildings && x.buildings.length),
    };
  })).sort((a, b) => mins(a.w.start) - mins(b.w.start));
  // Seat plan in seating order (time order): a test that overlaps an earlier test sees the lab and classroom seats the
  // earlier one fills. Papers of the same test never block each other's seats (they are seated together).
  // plan[slotId] (the same for every paper of a test) = { taken: { labs, rooms }, labs, rooms, offNeed, c, roomList }
  const plan = {};
  // Same order as the real seating (run): special batch seatings first, then by start time, so a special batch
  // keeps its labs even when another seating starts at the same time
  const isTop = (x) => (x.used.some((s) => s.top) ? 1 : 0);
  const seatOrder = [...allSlots].sort((a, b) => isTop(b) - isTop(a) || mins(a.w.start) - mins(b.w.start));
  for (const x of seatOrder) {
    const taken = { labs: {}, rooms: {} };
    for (const y of seatOrder) {
      if (y === x) break;
      if (!x.shifts.some((a) => y.shifts.some((b) => clash(a, b)))) continue;
      const same = shiftKey(x.shifts) === shiftKey(y.shifts);
      for (const kind of ['labs', 'rooms']) for (const r of plan[y.s.id][kind]) {
        if (!r.filled) continue;
        const k = roomKey(r), o = taken[kind][k];
        taken[kind][k] = { filled: same ? (o?.filled || 0) + r.filled : Math.max(o?.filled || 0, Number(r.capacity) + r.filled), by: [...new Set([...(o?.by || []), y.name])] };
      }
    }
    const freeOf = (list, kind) => list.map((r) => ({ ...r, capacity: Math.max(0, Number(r.capacity) - (taken[kind][roomKey(r)]?.filled || 0)) }));
    const c = x.c;
    const lab = x.labsSet ? fillPreview(c.online, freeOf(x.labs, 'labs'), settings.buildingOrder) : { rooms: [], left: Math.max(0, c.online - sumSeats(x.labs)) };
    const offNeed = c.offline + lab.left;
    const room = x.roomsSet ? fillPreview(offNeed, freeOf(x.rooms, 'rooms'), settings.buildingOrder) : { rooms: [] };
    const one = { taken, labs: lab.rooms, rooms: room.rooms, offNeed, c, roomList: x.rooms, first: x.s.id, ids: x.used.map((y) => y.id), title: `${x.used.map((y) => `${slotName(x.p, y)} (${slotLabel(y)})`).join(' + ')} · ${pl(x.used.reduce((a, y) => a + y.batches.length, 0), 'batch')}` };
    for (const y of x.used) plan[y.id] = one;
  }
  // Summary rows: one per seating (each RPT time, each special batch seating, each PRT test time), never merged, with the
  // seats free for it after the seatings that sit at the same time (special batches' kept or shared seats included)
  const sumRows = allSlots.map((x) => {
    const one = plan[x.s.id];
    const freeOf = (list, kind) => list.reduce((a, r) => a + Math.max(0, Number(r.capacity) - ((one.taken[kind][roomKey(r)] || {}).filled || 0)), 0);
    let labSeats = freeOf(x.labs, 'labs');
    const roomSeats = freeOf(x.rooms, 'rooms');
    // RPT time: the same lab seats the test card shows (all labs less the seats the special batches use at that time)
    const tk = isRpt && x.p.rpt && !x.used.some((s) => s.top) ? Number(String(x.s.id).split('-t').pop()) : NaN;
    if (!Number.isNaN(tk)) { const sep = topSepOf(x.p, x.p.rpt, phases, general(labsOf(x.p))); labSeats = (seatsAtOf(x.p)[tk] ?? sumSeats(general(labsOf(x.p)))) - ((sep && sep.reserve[tk]) || 0); }
    const top = x.used.find((s) => s.top);
    return { ...seatSummary({ ...x.c, labSeats: Math.max(0, labSeats), roomSeats }), start: x.w.start, end: x.w.end, two: x.used.some((s) => s.two), sh: [...new Map(x.shifts.map((a) => [`${a.start}-${a.end}`, a])).values()].sort((a, b) => mins(a.start) - mins(b.start)),
      label: `${papers.length > 1 ? `${(x.p.name || '').trim() || `Test ${papers.indexOf(x.p) + 1}`} · ` : ''}${top ? `★ Special: ${top.batches.join(', ')}` : x.used.map((s) => slotName(x.p, s)).join(' + ')}`, top: !!top,
      labsPicked: x.labsSet, roomsPicked: x.roomsSet, rpt: isRpt };
  });
  const planOf = (s) => plan[s.id] || { taken: { labs: {}, rooms: {} }, labs: [], rooms: [], offNeed: 0, c: { online: 0, offline: 0 }, roomList: [] };
  // Capacity changes are kept on the test (p.cap for classrooms, p.labCap for labs), never in the room list, so the next
  // test starts from the original capacity. A room set back to its original capacity is dropped from the map.
  const setCaps = (pid, field, list, fn) => setTest((t) => ({ ...t, papers: t.papers.map((p) => {
    if (p.id !== pid) return p;
    const m = { ...(p[field] || {}) };
    fn(m, (r) => (m[roomKey(r)] != null ? Number(m[roomKey(r)]) : Number(r.capacity)));
    for (const r of list) if (m[roomKey(r)] != null && Number(m[roomKey(r)]) === Number(r.capacity)) delete m[roomKey(r)];
    return { ...p, [field]: m, done: false };
  }) }));
  // Percent: +10 means 10% more than the original capacity (-10 means 10% less). Seats: added to what each room has now,
  // in every room given (the rooms in use in that building).
  const pctOf = (r, v) => Math.max(0, Math.round((Number(r.capacity) * (100 + v)) / 100));
  const adjustCap = (p, b, how, v, keys) => {
    const list = roomsOn.filter((r) => r.building === b);
    const use = keys ? list.filter((r) => keys.includes(roomKey(r))) : list;
    setCaps(p.id, 'cap', roomsOn, (m, cur) => {
      if (how === 'reset') { for (const r of list) delete m[roomKey(r)]; return; }
      // Seats: the same number added to every room in use (like the percent, which changes every room)
      use.forEach((r) => { m[roomKey(r)] = how === 'pct' ? pctOf(r, v) : Math.max(0, cur(r) + Math.trunc(v)); });
    });
  };
  const setRoomCap = (p, k, v) => setCaps(p.id, 'cap', roomsOn, (m) => { m[k] = Math.max(0, Number(v) || 0); });
  // Lab seats for one test: every lab by a percentage or by a number of seats per lab, or one lab by hand
  // keys: only these labs (the operator picks one or more labs); no keys = every lab
  const adjustLabs = (p, how, v, keys = null) => setCaps(p.id, 'labCap', labsOn, (m, cur) => {
    const use = keys ? labsOn.filter((l) => keys.includes(roomKey(l))) : labsOn;
    if (how === 'reset') { for (const l of use) delete m[roomKey(l)]; return; }
    for (const l of use) m[roomKey(l)] = how === 'pct' ? pctOf(l, v) : Math.max(0, cur(l) + Math.trunc(v));
  });
  const setLabCap = (p, k, v) => setCaps(p.id, 'labCap', labsOn, (m) => { m[k] = Math.max(0, Number(v) || 0); });
  // all times together: the test's lab seats, and the one-time changes of those labs are dropped
  const clearTimeCaps = (p, keys) => setTest((t) => ({ ...t, papers: t.papers.map((x) => {
    if (x.id !== p.id) return x;
    const drop = (m) => Object.fromEntries(Object.entries(m || {}).filter(([k]) => keys && !keys.includes(k)));
    return { ...x, rpt: x.rpt ? { ...x.rpt, capAt: Object.fromEntries(Object.entries(x.rpt.capAt || {}).map(([i, m]) => [i, drop(m)])) } : x.rpt, slots: x.slots.map((s) => (s.labCap ? { ...s, labCap: drop(s.labCap) } : s)) };
  }) }));
  const adjustAllLabs = (p, how, v, keys = null) => { adjustLabs(p, how, v, keys); clearTimeCaps(p, keys || labsOn.map(roomKey)); };
  const setAllLabCap = (p, k, v) => { setLabCap(p, k, v); clearTimeCaps(p, [k]); };
  // one time only: % of the normal seats, or seats added to what the lab has at that time; same as all times = dropped
  const saveTimeCap = (p, s, m) => {
    const k = timeIdx(s);
    if (p.rpt && (test.kind || 'PRT') === 'RPT' && k != null) setTest((t) => ({ ...t, papers: t.papers.map((x) => (x.id !== p.id ? x : { ...x, done: false, rpt: { ...x.rpt, capAt: { ...(x.rpt.capAt || {}), [k]: m } } })) }));
    else setSlot(p, s.id, { labCap: m });
  };
  const adjustTimeLabs = (p, s, how, v, keys = null) => {
    const all = labsOf(p), m = { ...timeCapOf(p, s) };
    for (const l of keys ? all.filter((x) => keys.includes(roomKey(x))) : all) {
      const k = roomKey(l);
      if (how === 'reset') delete m[k];
      else m[k] = how === 'pct' ? pctOf({ capacity: l.base ?? l.capacity }, v) : Math.max(0, (m[k] ?? Number(l.capacity)) + Math.trunc(v));
    }
    for (const l of all) if (m[roomKey(l)] != null && Number(m[roomKey(l)]) === Number(l.capacity)) delete m[roomKey(l)];
    saveTimeCap(p, s, m);
  };
  // Students asked for one RPT time: when they need more seats than the labs have at that time, every lab gets the same
  // number of extra seats at that time only (r.capAt[time]); fewer students puts that time back to the normal seats.
  const raiseTime = (pid, k, need) => setTest((t) => ({ ...t, papers: t.papers.map((x) => {
    if (x.id !== pid || !x.rpt) return x;
    const labs = general(labsOf(x)).filter((l) => Number(l.capacity) > 0);
    const base = labs.reduce((a, l) => a + Number(l.capacity), 0), extra = Math.max(0, Math.round(need) - base);
    const m = {};
    if (extra > 0 && labs.length) { const per = Math.floor(extra / labs.length), rem = extra % labs.length; labs.forEach((l, i) => { m[roomKey(l)] = Number(l.capacity) + per + (i < rem ? 1 : 0); }); }
    return { ...x, done: false, rpt: { ...x.rpt, capAt: { ...(x.rpt.capAt || {}), [k]: m } } };
  }) }));
  const setTimeLabCap = (p, s, k, v) => { const m = { ...timeCapOf(p, s), [k]: Math.max(0, Number(v) || 0) }; const l = labsOf(p).find((x) => roomKey(x) === k); if (l && Number(l.capacity) === m[k]) delete m[k]; saveTimeCap(p, s, m); };
  const labSeats = sumSeats(labsOn);
  // seats the test's students can use: rooms and labs kept for monitoring / due fee students are left out
  const labSeatsOf = (p) => sumSeats(general(labsOf(p)));

  // ---------- handlers
  async function onAdmission(file) {
    if (!file) return;
    setError(''); setNotice(''); setBusy('Reading admission list…');
    try {
      const ExcelJS = await loadExcel();
      const buf = await file.arrayBuffer();
      const r = splitShared(await readAdmissions(ExcelJS, buf.slice(0)));
      if (!r.students.length) throw new Error(`no Active students found${r.sheet ? ` on sheet “${r.sheet}”` : ''}${r.inactive ? ` (${r.inactive} rows are not marked Active in the Status column)` : ''}. Check that the Status column says Active, or use the Template link for the expected layout`);
      const savedAt = Date.now();
      setAdm({ ...r, fileName: file.name, buf, savedAt });
      fileSave('admission', { name: file.name, buf, savedAt });
      setResults(null);
      setStudentMode({});
    } catch (e) { setError(`Could not read “${file.name}”: ${e.message}`); }
    setBusy('');
  }
  async function removeAdmission() {
    if (!(await askConfirm('Remove the admission list from this page? Your rooms and settings stay.', 'Remove', true))) return;
    setAdm(null); setStudentMode({}); setResults(null); setNotice(''); setCur(''); setStep('students');
    fileSave('admission', null);
  }
  // The admission list stays in this browser until it is replaced or removed (like the Counselling Planner)
  useEffect(() => {
    let off = false;
    fileLoad('admission').then(async (f) => {
      if (!f) remake.current = false;
      if (!f || off) return;
      try {
        const ExcelJS = await loadExcel();
        const r = splitShared(await readAdmissions(ExcelJS, f.buf.slice(0)));
        if (!off && r.students.length) setAdm((a) => a || { ...r, fileName: f.name, buf: f.buf, savedAt: f.savedAt });
      } catch { /* the saved file can no longer be read: ask for it again */ }
    });
    return () => { off = true; };
  }, []);
  // Download what is in use now: the admission list file as uploaded, and the room and lab list as an Excel file
  // in the template layout (upload it again after changes)
  const downloadAdmission = () => adm && adm.buf && saveBlob(new Blob([adm.buf], { type: XLSX }), adm.fileName || 'Admission_list.xlsx');
  async function downloadRoomList() {
    const ExcelJS = await loadExcel();
    const wb = new ExcelJS.Workbook();
    const sheet = (name, heads, rows) => {
      const ws = wb.addWorksheet(name);
      ws.columns = heads.map((h) => ({ header: h, key: h, width: Math.max(14, h.length + 4) }));
      ws.getRow(1).font = { bold: true };
      rows.forEach((r) => ws.addRow(r));
    };
    const floor = settings.rooms.some((r) => r.floor);
    sheet('Room_Capacity', ['Building', 'Room No.', 'Seating Capacity', 'Note', ...(floor ? ['Floor'] : [])],
      settings.rooms.map((r) => [r.building, r.room, Number(r.capacity), r.enabled === false && !/^self/i.test(r.note || '') ? 'Self' : r.note || '', ...(floor ? [r.floor || ''] : [])]));
    sheet('LAB_Capacity', ['Building', 'Lab', 'Capacity', 'Total systems'],
      settings.labs.map((l) => [l.building, l.room, Number(l.capacity), (String(l.note || '').match(/\d+/) || [''])[0]]));
    saveBlob(new Blob([await wb.xlsx.writeBuffer()], { type: XLSX }), (settings.roomFile || 'Room_and_lab_list.xlsx').replace(/\.xlsx$/i, '') + '.xlsx');
  }
  async function onRoomFile(file) {
    if (!file) return;
    setError(''); setBusy('Reading room list…');
    try {
      const ExcelJS = await loadExcel();
      const { rooms, labs } = await readRooms(ExcelJS, await file.arrayBuffer());
      setSettings((s) => {
        const newLabs = labs.length ? labs.map((l) => ({ ...l, girls: s.labs.find((x) => roomKey(x) === roomKey(l))?.girls ?? true })) : s.labs;
        const order = allBuildingsOf(rooms, newLabs, s.buildingOrder);
        return { ...s, rooms, labs: newLabs, roomFile: file.name, buildingOrder: order, buildingsOn: [...new Set([...s.buildingsOn, ...order.filter((b) => !s.buildingOrder.includes(b))])] };
      });
      setNotice(`Room list loaded: ${pl(rooms.length, 'room')}${labs.length ? `, ${pl(labs.length, 'lab')}` : ''}.`);
    } catch (e) { setError(`Could not read the room list: ${e.message}`); }
    setBusy('');
  }
  async function onRollFile(flag, file) {
    if (!file) return;
    setError(''); setBusy(`Reading the ${flag.toLowerCase()} list…`);
    try {
      const ExcelJS = await loadExcel();
      const rolls = await readRollList(ExcelJS, await file.arrayBuffer());
      setLists((l) => ({ ...l, [flag]: rolls }));
      setNotice(`${flag} list: ${pl(rolls.length, 'roll number')} loaded.`);
    } catch (e) { setError(`Could not read the ${flag.toLowerCase()} list: ${e.message}`); }
    setBusy('');
  }

  // "Pick for me" (Online and Offline seating steps): labs and buildings are picked in fill order, just enough seats for
  // every online and offline student of the papers that sit together, after seats used by an overlapping test. The
  // operator can change the picks by hand afterwards.
  function autoPick(p, used, blocked = null, chosen = null, eff = null) {
    const c = addUp(used.map((s) => countSlot(p, s)).concat([{ online: 0, offline: 0 }]));
    const taken = { labs: {}, rooms: {} };
    for (const s of used) for (const kind of ['labs', 'rooms']) for (const [k, v] of Object.entries(planOf(s).taken[kind])) taken[kind][k] = Math.max(taken[kind][k] || 0, v.filled);
    const free = (r, kind) => Math.max(0, Number(r.capacity) - (taken[kind][roomKey(r)] || 0));
    const pinKeys = pinKeysAt(used.length ? timeIdx(used[0]) : null);
    const rank = (b) => { const i = settings.buildingOrder.indexOf(b); return i < 0 ? 1e9 : i; };
    // Rooms and labs kept for monitoring or due fee students are used anyway: count them first
    const labs = [];
    const labsOnP = labsOf(p), roomsOnP = roomsOf(p);
    let labSeats = 0;
    // labs already chosen (special batches' own labs): only those seats count, the rest of the students go offline
    if (chosen) labSeats = eff != null ? eff : labsOnP.filter((l) => chosen.includes(roomKey(l))).reduce((a, l) => a + free(l, 'labs'), 0);
    for (const l of chosen ? [] : labsOnP.map((r, i) => ({ r, i })).sort((a, b) => rank(a.r.building) - rank(b.r.building) || a.i - b.i).map((x) => x.r)) {
      if (labSeats >= c.online) break;
      if (free(l, 'labs') > 0 && !pinKeys.has(roomKey(l)) && !(blocked && blocked.has(roomKey(l)))) { labs.push(roomKey(l)); labSeats += free(l, 'labs'); }
    }
    const offNeed = c.offline + Math.max(0, c.online - labSeats);
    const buildings = [];
    let roomSeats = 0;
    for (const b of settings.buildingOrder.filter((x) => settings.buildingsOn.includes(x))) {
      if (roomSeats >= offNeed) break;
      const seats = roomsOnP.filter((r) => r.building === b && !pinKeys.has(roomKey(r)) && !(blocked && blocked.has(roomKey(r)))).reduce((a, r) => a + free(r, 'rooms'), 0);
      if (seats > 0) { buildings.push(b); roomSeats += seats; }
    }
    return { labs, buildings };
  }
  // Pick for me (operator, 17 Dec 2026): labs and buildings are picked only when the operator asks ("Pick for me" on the
  // Online or Offline seating step); then they change the picks by hand. what: 'labs' or 'buildings'.
  function pickAll(p, what) {
    const g0 = p.slots;
    const keep = Object.fromEntries(g0.map((s) => [s.id, s]));
    const tmp = { ...p, slots: g0.map((s) => (s.top ? s : what === 'labs' ? { ...s, labs: null } : { ...s, buildings: null })) };
    const patch = pickPatch(tmp);
    setPaper(p.id, { slots: p.slots.map((s) => (s.top || !patch[s.id] ? s : { ...keep[s.id], [what]: patch[s.id][what] || [] })), pick: { ...(p.pick || {}), [what]: 'auto' } });
  }
  function selfPick(p, what) {
    setPaper(p.id, { slots: p.slots.map((s) => (s.top ? s : { ...s, [what]: [] })), pick: { ...(p.pick || {}), [what]: 'self' } });
  }
  // Fill the empty lab seats of time k with students picked at random from time k + 1 (RPT; girls only where girls may sit)
  const rptCtx = { rule: settings.girlsLate || { on: null, after: '17:30' }, studentsOf: (b) => (studentsByBatch[b] || []).map((x) => ({ roll: x.Roll_Number, girl: isGirl(x) })) };
  function rptRegen(p, nr) {
    const arr = seatsAtOf({ ...p, rpt: nr }), all = labSeatsOf(p);
    const ns = rptSlots({ ...p, rpt: nr }, nr, phases, arr.some((x) => x !== all) ? arr : all, labsOf(p), rptCtx);
    const old = Object.fromEntries(p.slots.map((x) => [x.id, x]));
    return ns.map((x) => (old[x.id] && !x.top ? { ...x, labs: old[x.id].labs, buildings: old[x.id].buildings, offLabs: old[x.id].offLabs || [], roomsOff: old[x.id].roomsOff || [] } : x));
  }
  function fillFromNext(p, s, n) {
    const k = timeIdx(s);
    if (k == null || n <= 0) return;
    // count on the plan as it is now (seats changed since the step opened are already filled by the plan itself)
    const fresh = rptRegen(p, p.rpt), fp = { ...p, slots: fresh };
    const at = fresh.find((x) => x.id === `${p.id}-t${k}`), nx = fresh.find((x) => x.id === `${p.id}-t${k + 1}`);
    if (!at || !nx) return;
    const sel = new Set(at.labs || []);
    const seats = sumSeats(labsAt(p, at).filter((l) => sel.has(roomKey(l))));
    n = Math.min(n, Math.max(0, seats - countSlot(fp, at).online));
    if (!n) { setPaper(p.id, { slots: fresh }); return; }
    p = fp;
    const late = lateTimes(p.rpt, rptCtx.rule);
    const pool = nx.batches.flatMap((b) => stuOf(nx, b)).filter((x) => !(late.has(k) && isGirl(x))).map((x) => x.Roll_Number);
    for (let i = pool.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [pool[i], pool[j]] = [pool[j], pool[i]]; }
    const nr = { ...p.rpt, moves: [...(p.rpt.moves || []), { to: k, rolls: pool.slice(0, n) }] };
    setPaper(p.id, { rpt: nr, slots: rptRegen(p, nr) });
  }
  function undoFill(p, s) {
    const k = timeIdx(s);
    const nr = { ...p.rpt, moves: (p.rpt.moves || []).filter((m) => m.to !== k) };
    setPaper(p.id, { rpt: nr, slots: rptRegen(p, nr) });
  }
  function startPaper(p) {
    const rpt = (test.kind || 'PRT') === 'RPT';
    // nothing is picked here any more: the Online seating step asks "Pick for me" or "I'll pick" (special batches keep theirs)
    const fresh = p.slots.map((s) => (s.top ? s : { ...s, labs: [], buildings: [], ...(rpt ? { offLabs: [], roomsOff: [] } : {}) }));
    const np = { ...p, done: true, pick: {}, slots: fresh };
    setCur(p.id);
    setTest((t) => ({ ...t, papers: t.papers.map((x) => (x.id === p.id ? np : x)) }));
    setStep('labs'); // every step in order: Online seating, Offline seating, paper codes, seating
  }
  function pickPatch(p) {
    const patch = {};
    const rpt = (test.kind || 'PRT') === 'RPT';
    // Times with nothing picked get labs / buildings in fill order; picks already made stay. Special batches seated
    // separately keep the labs and buildings the operator picked for them.
    const topS = p.slots.find((s) => s.top);
    for (const g of timeGroupsOf(p)) {
      const own = rpt && !g.some((s) => s.top);
      const labs = [...new Set(g.flatMap((s) => s.labs || []))], buildings = [...new Set(g.flatMap((s) => s.buildings || []))];
      const online = g.reduce((a, s) => a + countSlot(p, s).online, 0);
      const blocked = own && topS ? blockedAt(p, g) : null;
      // special batches: a lab kept "only" for one batch takes no one else, so its seats count only up to that batch
      const rowsT = g.filter((s) => s.top && s.rows).flatMap((s) => s.rows);
      // seats the special batches really get in their labs: batch by batch (a lab two batches share is counted once),
      // then their overflow into the empty seats of shared labs; the rest need classrooms
      let eff = null;
      if (rowsT.length) {
        const left = Object.fromEntries(labsOf(p).map((l) => [roomKey(l), Number(l.capacity) || 0]));
        let over = 0; eff = 0;
        for (const x of rowsT) {
          let need = x.count;
          for (const k of x.labs) { const u = Math.min(left[k] || 0, need); left[k] = (left[k] || 0) - u; need -= u; eff += u; }
          if (!x.share) for (const k of x.labs) left[k] = 0;
          over += need;
        }
        const spare = [...new Set(rowsT.filter((x) => x.share).flatMap((x) => x.labs))].reduce((a, k) => a + Math.max(0, left[k] || 0), 0);
        eff += Math.min(over, spare);
      }
      const pick = (online && !labs.length) || !buildings.length ? autoPick(p, g, blocked, labs.length ? labs : null, eff) : null;
      const sel = { labs: online && !labs.length ? pick.labs : labs, buildings: buildings.length ? buildings : pick.buildings };
      for (const s of g) patch[s.id] = sel;
    }
    return patch;
  }

  // One seating per test: the students of all its papers are seated together (mixed by the shuffle rules), in one
  // allocation, then shown and exported as an Online seating (labs) and an Offline seating (classrooms).
  // A test that overlaps an earlier test (or starts within GAP minutes of it) uses the seats that test left free.
  const shiftsOfTest = (p, slots) => slots.flatMap((s) => {
    const n = slotName(p, s);
    return s.two ? [{ label: `${n} shift 1`, paper: n, start: s.start, end: s.end }, { label: `${n} shift 2`, paper: n, start: s.s2.start, end: s.s2.end }] : [{ label: n, paper: n, start: s.start, end: s.end }];
  });
  // Students and seating rules for one test (the papers in `used` sit together). Labs used for offline students join the
  // classrooms; labs and buildings picked for special batches are kept for them (seated there first).
  function unitInput(p, used, taken, seedN, cbOf = {}) {
    const batchMode = {}, pairs = [];
    for (const s of used) for (const b of s.batches) {
      if (!batchMap[b]) continue;
      pairs.push([s, b]); batchMode[b] = modeIn(p, s, b);
    }
    const shiftLabel = (x) => fmtTime(x.start); // sheets show the start time only (9:00 AM, not 9:00 AM to 12:00 PM)
    const tag = (s) => (x) => ({ ...x, Paper: slotName(p, s), _shifts: (s.two ? [s, s.s2] : [s]).map(shiftLabel) });
    let st = pairs.flatMap(([s, b]) => stuOf(s, b).map(tag(s)));
    // monitoring students all write at the time picked for them (RPT, settings.monTime), whatever their batch's time
    const mt = p.rpt ? monT() : null;
    if (mt != null) {
      const isMon = (x) => flags[x.Roll_Number] === 'Monitoring';
      st = st.filter((x) => !isMon(x) || pairs.some(([s, b]) => (s.top || timeIdx(s) === mt) && x.Batch === b && stuOf(s, b).some((y) => y.Roll_Number === x.Roll_Number)));
      const at = used.find((s) => timeIdx(s) === mt);
      if (at) {
        const have = new Set(st.map((x) => x.Roll_Number));
        const add = p.slots.filter((s) => !s.top && timeIdx(s) !== mt).flatMap((s) => s.batches.flatMap((b) => stuOf(s, b))).filter((x) => isMon(x) && !have.has(x.Roll_Number));
        st = st.concat(add.map(tag(at)));
        for (const x of add) if (batchMap[x.Batch] && !(x.Batch in batchMode)) batchMode[x.Batch] = modeIn(p, at, x.Batch);
      }
    }
    const labKeys = new Set(used.flatMap((s) => slotLabs(s, p).map(roomKey)));
    const roomKeys = new Set(used.flatMap((s) => slotRooms(s, p).map(roomKey)));
    const offKeys = new Set(used.flatMap((s) => slotOffLabs(s, p).map(roomKey)));
    const studentModeAll = used.some((s) => s.mode === 'Both') ? studentMode : {};
    const pins = Object.fromEntries(Object.entries(settings.pins || {}).filter(([f]) => f !== 'Special batch' && f !== 'Top batch' && (!(f in lists) || lists[f].length)
      && !(f === 'Monitoring' && mt != null && !used.some((s) => timeIdx(s) === mt))));
    // each special batch group sits first in its own labs and buildings (monitoring and due fee students keep their rooms)
    const topRows = used.filter((s) => s.top && s.rows).flatMap((s) => s.rows.map((x) => ({ batches: [x.batch], labs: x.labs, blds: x.blds, only: !x.share })));
    const groupPins = (topRows.length ? topRows : isRpt ? specGroups(p) : used.flatMap((s) => specGroups(p, s))).map((g, gi) => ({ name: `Special group ${gi + 1}`, keys: [...(g.labs || []), ...settings.rooms.filter((r) => (g.blds || []).includes(r.building)).map(roomKey)],
      rolls: g.batches.flatMap((b) => (studentsByBatch[b] || []).map((x) => x.Roll_Number)).filter((r) => !flags[r]), only: !!g.only }));
    const tcap = {}; // seats changed for one time: a seating over several times takes the lowest
    for (const s of used) for (const [k, v] of Object.entries(timeCapOf(p, s))) tcap[k] = tcap[k] == null ? Number(v) : Math.min(tcap[k], Number(v));
    const cfg = {
      rooms: [...withCap(settings.rooms, { ...pinCap, ...(p.cap || {}) }).map((r) => ({ ...r, enabled: !!r.enabled && roomKeys.has(roomKey(r)) })),
        ...withCap(settings.labs, { ...pinCap, ...(p.labCap || {}), ...tcap }).filter((l) => offKeys.has(roomKey(l))).map((l) => ({ ...l, enabled: !!l.enabled }))],
      labs: withCap(settings.labs, { ...pinCap, ...(p.labCap || {}), ...tcap }).map((l) => ({ ...l, enabled: !!l.enabled && labKeys.has(roomKey(l)) && !offKeys.has(roomKey(l)) })),
      buildingOrder: settings.buildingOrder, girlsOk: settings.girlsOk, pinShare: settings.pinShare || {},
      batchMode, studentMode: studentModeAll, flags: flagsOf(p, used), pins, groupPins, cbOf,
      seatOrder: settings.seatOrder || 'mixed', seatOrder2: settings.seatOrder2 || '', apart: !!settings.apart, seed: seedN, taken,
    };
    return [st, cfg];
  }
  // Girls on the Online and Offline seating steps: a trial seating of the current choice, counted per room and lab
  // The trial seating is a full seating of the paper: kept per set of choices, so a click that changes nothing (opening
  // a list, scrolling, a second render) never seats everyone again
  function girlsOf(p, s) {
    const ck = `${inputsKey}|${seed}|${p.id}|${s.id}`;
    if (trialCache.current.has(ck)) return trialCache.current.get(ck);
    if (trialCache.current.size > 30) trialCache.current.clear();
    const out = girlsOfNow(p, s);
    trialCache.current.set(ck, out);
    return out;
  }
  function girlsOfNow(p, s) {
    const g = timeGroupsOf(p).find((gr) => gr.some((x) => x.id === s.id));
    if (!g || !g.some((x) => x.batches.length)) return null;
    const taken = {};
    const t = planOf(s).taken;
    for (const kind of ['labs', 'rooms']) for (const [k, v] of Object.entries(t[kind])) taken[k] = Math.max(taken[k] || 0, v.filled);
    const r = allocate(...unitInput(p, g.map((x) => ({ ...x, labs: x.labs || [], buildings: x.buildings || [] })), taken, seed));
    const inRoom = {}, filled = {};
    for (const room of r.usedRooms) { inRoom[room.kind + roomKey(room)] = room.occupants.filter(isGirl).length; filled[room.kind + roomKey(room)] = room.used; }
    const count = (m) => r.assigned.filter((x) => isGirl(x) && (x.Mode === 'Online') === (m === 'Online')).length;
    return { online: count('Online'), offline: count('Offline'), left: r.unseated.filter(isGirl).length, inRoom, filled };
  }
  // Multi-day online test: one seating over every date (rules in lib/multiday.js); one result per date
  const mdtCfg = () => ({ dates: mdtDates, papers: mdt.papers, labs: mdtPlaces, girlsOk: settings.girlsOk, systems: {}, noOverflow: true, special: mdt.special.filter((b) => mdt.batches.includes(b)), specialDate: mdt.specialDate, seatOrder: settings.seatOrder, seatOrder2: settings.seatOrder2, flags });
  // the plan for all days, shown on the Working systems step (like the RPT times list)
  const mdtPreview = useMemo(() => (isMdt && step === 'systems' && mdtReady ? allocateMdt(mdtStudents, mdtCfg()) : null), // eslint-disable-line react-hooks/exhaustive-deps
    [isMdt, step, mdtReady, JSON.stringify(test.mdt), studentsByBatch, settings, flags]);
  function runMdt(to = 'smd') {
    if (!mdtOk) { setResults(null); setStep('test'); return; }
    if (!mdtReady) { setResults(null); setStep('systems'); return; } // setup not finished (or saved by the earlier version)
    const res = allocateMdt(mdtStudents, mdtCfg());
    const out = mdtDates.map((d, i) => {
      const assigned = res.assigned.filter((x) => x.Date === d), unseated = i === 0 ? res.unseated : [];
      const usedRooms = mdtPlaces.filter((l) => assigned.some((x) => x['Room No.'] === l.room && x.Building === l.building)).map((l) => ({ ...l, kind: l.mode, used: assigned.filter((x) => x['Room No.'] === l.room && x.Building === l.building).length }));
      return { paper: { id: `mdt-${d}`, name: fmtDateDMY(d) }, kind: 'Online', index: i, mdt: { date: d }, result: { assigned, unseated, usedRooms, warnings: [] },
        batches: [...new Set(assigned.concat(unseated).map((x) => x.Batch))].map((b) => batchMap[b]).filter(Boolean) };
    }).filter((x) => x.result.assigned.length || x.result.unseated.length);
    madeKey.current = inputsKey;
    setMdtReport(res.report); setResults(out); setView(0); setStep(to);
  }
  function run(newSeed, list, to = 'smd') {
    if (test.kind === 'MDT') { runMdt(to); return; }
    const cbOf = {};
    const units = list.filter((p) => p.done && p.slots.some((s) => s.batches.length))
      .flatMap((p) => timeGroupsOf(p).map((used, gi, all) => ({ p, used, top: used.some((s) => s.top), blocked: used.some((s) => s.top) ? blockedOf(p, used[0]) : null, unit: { id: `${p.id}-${gi}`, name: `${(p.name || '').trim() || `Test ${list.indexOf(p) + 1}`}${all.length > 1 ? ` · ${used.map((s) => slotName(p, s)).join(' + ')}` : ''}`, mode: '', two: false, shifts: shiftsOfTest(p, used) } })))
      .sort((a, b) => b.top - a.top || mins(windowOf(a.unit).start) - mins(windowOf(b.unit).start));
    const done = [], out = [];
    units.forEach(({ p, used, unit, blocked }, i) => {
      const taken = {};
      const over = done.filter((d) => overlaps(d.unit, unit));
      // labs and rooms kept for special batches are closed to everyone else at that time, even the seats they leave empty
      for (const d of over) for (const k of d.blocked || []) taken[k] = 1e6;
      for (const d of over) {
        const same = shiftKey(d.unit.shifts) === shiftKey(unit.shifts);
        for (const room of d.result.usedRooms) {
          const k = roomKey(room);
          // same time: only the free seats; a different time less than 30 minutes away: the whole room is closed
          taken[k] = same ? Math.max(taken[k] || 0, room.taken + room.used) : 1e6;
        }
      }
      const result = allocate(...unitInput(p, used, taken, newSeed + i, cbOf));
      done.push({ unit, result, index: i, blocked });
      const overNames = over.map((d) => d.unit.name);
      for (const kind of ['Online', 'Offline']) {
        const part = {
          ...result,
          assigned: result.assigned.filter((x) => (x.Mode === 'Online') === (kind === 'Online')),
          unseated: result.unseated.filter((x) => (x.Mode === 'Online') === (kind === 'Online')),
          usedRooms: result.usedRooms.filter((r) => r.kind === kind),
          warnings: kind === 'Online' ? result.warnings : [],
        };
        if (!part.assigned.length && !part.unseated.length) continue;
        out.push({ paper: { ...unit, id: `${unit.id}-${kind}`, name: `${unit.name} · ${kind} seating` }, kind, index: out.length, result: part, batches: [...new Set(part.assigned.concat(part.unseated).map((x) => x.Batch))].map((b) => batchMap[b]).filter(Boolean), students: part.assigned.length + part.unseated.length, overlapsWith: overNames });
      }
    });
    madeKey.current = inputsKey;
    setResults(out); setSeed(newSeed); setView(0); setStep(to);
  }
  function prepare() {
    const list = test.papers.map((p) => (p.id === cur ? { ...p, done: true } : p));
    setTest((t) => ({ ...t, papers: list }));
    run(seed, list);
  }

  const metaFor = (x) => {
    if (x.mdt) return { paper: x.paper.name, title: dayTitle(), dateISO: x.mdt.date, shifts: [], slots: [], modeLabel: 'Online Test',
      batchesLabel: [...new Set(x.batches.map((b) => b.batch.slice(0, 2)))].sort().join(', ') };
    const cs = [...new Set(x.batches.map((b) => b.course))];
    const n = { online: x.result.assigned.filter((s) => s.Mode === 'Online').length, offline: x.result.assigned.filter((s) => s.Mode !== 'Online').length };
    const head = test.title || `${cs.filter((c) => c && c !== 'Other').join(' & ') || 'Test'} Seating Arrangement`;
    const sh = shiftsOf(x.paper);
    return {
      paper: x.paper.name,
      title: `${head} - ${x.paper.name}`,
      dateISO: test.date,
      shifts: sh.map((s) => s.start),
      slots: sh,
      batchesLabel: [...new Set(x.batches.map((b) => b.batch.slice(0, 2)))].sort().join(', '),
      modeLabel: n.online && n.offline ? 'Online+Offline Test' : n.online ? 'Online Test' : 'Offline Test',
    };
  };

  const dayTitle = () => test.title || `${[...new Set((results || []).flatMap((x) => x.batches.map((b) => b.course)))].filter((c) => c && c !== 'Other').join(' & ') || 'Test'} Seating Arrangement`;
  // Seatings with the paper codes the operator gave: the SMD sheet columns, the Paper code column and the "Batch:" line
  // of the sheet and the notice board (batches without a code go under "No paper code")
  function codedItems() {
    const codeOf = {};
    for (const c of smdCodes) if (c.name.trim()) for (const b of c.batches) codeOf[b] = c.name.trim();
    const coded = Object.keys(codeOf).length > 0;
    const withCode = (r) => (coded ? { ...r, assigned: r.assigned.map((st) => ({ ...st, CB: codeOf[st.Batch] || 'No paper code' })) } : r);
    const codesIn = (r) => [...new Set(smdCodes.filter((c) => c.name.trim() && c.batches.some((b) => r.assigned.some((st) => st.Batch === b))).map((c) => c.name.trim()))];
    const metaWith = (x) => { const m = metaFor(x); const cs = coded ? codesIn(x.result) : []; return cs.length ? { ...m, batchesLabel: cs.join(', ') } : m; };
    return (results || []).filter((x) => x.batches.length).map((x) => ({ result: withCode(x.result), meta: metaWith(x) }));
  }
  // One Excel file for every paper of the day
  async function download() {
    setBusy('Building the Excel file…');
    try {
      const ExcelJS = await loadExcel();
      if (isMdt) {
        const items = codedItems();
        const codes = [...new Set(items.flatMap((x) => x.result.assigned.map((st) => st.CB)).filter(Boolean))];
        const wb = buildWorkbookMdt(ExcelJS, { rows: items.flatMap((x) => x.result.assigned), unseated: items.flatMap((x) => x.result.unseated), report: mdtReport, dates: mdtDates, papers: mdt.papers, title: dayTitle(), labs: mdtPlaces,
          batchesLabel: codes.length ? codes.join(', ') : [...new Set(mdt.batches.map((b) => b.slice(0, 2)))].join(', ') });
        saveBlob(new Blob([await wb.xlsx.writeBuffer()], { type: XLSX }), `${dayTitle().replace(/[^\w]+/g, '_')}_${fmtDateDMY(mdtDates[0])}_to_${fmtDateDMY(mdtDates[mdtDates.length - 1])}.xlsx`);
        setBusy(''); return;
      }
      const wb = buildWorkbookAll(ExcelJS, codedItems(), { dateISO: test.date, dayTitle: dayTitle() });
      saveBlob(new Blob([await wb.xlsx.writeBuffer()], { type: XLSX }), `${dayTitle().replace(/[^\w]+/g, '_')}_${fmtDateDMY(test.date)}.xlsx`);
    } catch (e) { setError(`Could not build the file: ${e.message}`); }
    setBusy('');
  }
  // Notice board PDF in the layout of the "Seating Arrangement" sheet: two PDFs only, without the due fee students
  // (monitoring students included) and with them (operator, 11 Dec 2026)
  const boardData = results && step === 'result' ? noticeData(codedItems()) : [];
  // Multi-day attendance PDF: per date, Paper 1 then Paper 2, each time on its own pages (same seats)
  function mdtAttendanceItems() {
    const startOf = Object.fromEntries(MDT_SLOTS.map((x) => [x.label, x.start]));
    const rows = codedItems().flatMap((x) => x.result.assigned);
    const items = [];
    for (const d of mdtDates) for (const key of ['Paper_1_Time', 'Paper_2_Time']) {
      const day = rows.filter((x) => x._date === d && x[key]);
      for (const t of [...new Set(day.map((x) => x[key]))].sort((a, b) => startOf[a].localeCompare(startOf[b]))) {
        const at = day.filter((x) => x[key] === t);
        items.push({ result: { assigned: at, usedRooms: mdtPlaces.filter((l) => at.some((x) => x['Room No.'] === l.room && x.Building === l.building)).map((l) => ({ building: l.building, room: l.room })) },
          meta: { dateISO: d, slots: [{ start: startOf[t] }] } });
      }
    }
    return items;
  }
  // what: 'board' (without due fee), 'boardDue' (with due fee), 'attendance' or 'smd': one PDF each
  async function downloadBoard(what) {
    setBusy('Building the PDF…');
    try {
      const { jsPDF } = await import('jspdf');
      const autoTable = (await import('jspdf-autotable')).default;
      const day = { dateISO: test.date, dayTitle: dayTitle(), dateText: isMdt ? `Dates:- ${mdtDates.map(fmtDateDMY).join(', ')}` : '' };
      const blob = what === 'attendance' ? attendancePdf(jsPDF, autoTable, isMdt ? mdtAttendanceItems() : codedItems(), day)
        : what === 'smd' ? smdPdf(jsPDF, autoTable, codedItems(), day)
        : what === 'feedback' ? feedbackPdf(jsPDF, autoTable, codedItems(), day)
          : noticePdf(jsPDF, autoTable, boardData, { ...day, keep: what === 'boardDue' ? () => true : (st) => st.Flag !== 'Due fee' });
      const name = { board: 'Notice_board_without_due_fee', boardDue: 'Notice_board_with_due_fee', attendance: 'Attendance', smd: 'SMD', feedback: 'Feedback_sheet' }[what];
      if (!blob) setError('No students for this PDF.');
      else saveBlob(blob, `${name}_${fmtDateDMY(test.date)}.pdf`);
    } catch (e) { setError(`Could not build the notice board: ${e.message}`); }
    setBusy('');
  }

  useEffect(() => {
    if (noCourse && test.papers.some((p) => !p.courses.length)) setTest((t) => ({ ...t, papers: t.papers.map((p) => (p.courses.length ? p : { ...p, courses: ['Other'] })) }));
  }, [noCourse, test.papers]);
  const setupOk = !!adm && !!test.date && !!curP && paperOk(curP);
  // Step 6: every batch in the seating needs a named paper code before the seating opens
  const smdBatches = results ? [...new Set(results.flatMap((x) => x.result.assigned.concat(x.result.unseated).map((st) => st.Batch)))].sort(naturalCompare) : [];
  const smdOwned = new Set(smdCodes.filter((c) => c.name.trim()).flatMap((c) => c.batches));
  const smdMissing = smdBatches.filter((b) => !smdOwned.has(b));
  const smdNoName = smdCodes.some((c) => c.batches.length && !c.name.trim());
  const canOpen = (id) => (id === 'students' ? true : step1Errors.length ? false : id === 'test' ? !!adm : id === 'special' ? !!adm && !!test.date && papers.some(setupReady) : specialErrors.length ? false : id === 'systems' ? mdtOk : id === 'mode' ? !!adm && !!test.date && papers.some(setupReady) : id === 'smd' ? !!results : id === 'result' ? !!results && !smdMissing.length && !smdNoName : setupOk);
  const doneMark = (id) => (id === 'students' ? !!adm : id === 'test' ? !!test.date && papers.some(setupReady) : id === 'special' ? (lists.Monitoring.length + lists['Due fee'].length > 0 && !specialErrors.length) : id === 'mode' ? papers.some((p) => p.done) : false);
  // what each step's scene shows: the real split and how full the chosen labs and rooms are
  // (worked out only on the step that shows it)
  const sceneTotals = step !== 'mode' ? { online: 0, offline: 0 } : papers.flatMap((p) => p.slots.map((s) => countSlot(p, s))).reduce((a, c) => ({ online: a.online + c.online, offline: a.offline + c.offline }), { online: 0, offline: 0 });
  const firstSlot = papers[0] && papers[0].slots[0];
  const labScene = (() => { if (!curP || step !== 'labs') return { n: 0, fill: 0 }; const set = new Set(curP.slots.flatMap((x) => x.labs || [])); const seats = sumSeats(labsOf(curP).filter((l) => set.has(roomKey(l)))); const need = curP.slots.reduce((a, x) => a + countSlot(curP, x).online, 0); return { n: set.size, fill: seats ? need / seats : 0 }; })();
  const roomScene = (() => { if (!curP || step !== 'rooms') return { n: 0, fill: 0 }; const set = new Set(curP.slots.flatMap((x) => x.buildings || [])); const seats = sumSeats(roomsOf(curP).filter((r) => set.has(r.building))); const need = curP.slots.reduce((a, x) => a + (x.batches.length ? planOf(x).offNeed : 0), 0) / Math.max(1, timeGroupsOf(curP).length); return { n: set.size, fill: seats ? need / seats : 0 }; })();
  const labsNeeded = curP ? curP.slots.some((s) => countSlot(curP, s).online > 0) : false;
  const offlineNeeded = curP ? curP.slots.some((s) => s.batches.length && planOf(s).offNeed > 0) : false;

  // A seating belongs to the choices it was made from: any later change on an earlier step (admission list, rules,
  // lists, test, papers, online / offline, labs, rooms) clears it, so Paper codes and Seating lock until it is made again
  useEffect(() => {
    if (results && madeKey.current && madeKey.current !== inputsKey) { madeKey.current = ''; setResults(null); }
  }, [inputsKey]); // eslint-disable-line react-hooks/exhaustive-deps
  // after a refresh: once the admission list is back, make the seating again (same shuffle) and stay on the same step
  useEffect(() => {
    if (!remake.current || !adm) return;
    remake.current = false;
    const v = view;
    try { run(seed, test.papers, step === 'result' ? 'result' : step); setView(v); } catch { setStep('test'); }
  }, [adm]); // eslint-disable-line react-hooks/exhaustive-deps
  const shown = STEPS.filter((s) => (isMdt ? !['mode', 'labs', 'rooms'].includes(s.id) : s.id !== 'systems'));
  const at = Math.max(0, shown.findIndex((s) => s.id === step));
  // the summary panel shows only once there is something to sum up (phases and batches picked)
  const showSide = !!adm && !isMdt && step !== 'students' && step !== 'result' && step !== 'smd' && (sumRows.length > 0 || appearing > 0);
  // slide direction changes only when the step changes, so a click after Back does not play the animation again
  if (at !== lastAt.current) { dirRef.current = at < lastAt.current ? 'back' : 'fwd'; lastAt.current = at; }
  const dir = dirRef.current;
  // no jumping ahead (operator, 17 Dec 2026): the step list opens only steps already reached; Continue goes one by one
  if (at > reachAt.current) reachAt.current = at;
  const reached = (id) => shown.findIndex((x) => x.id === id) <= reachAt.current;
  return (
    <div className="app mts">
        <aside className="mside" aria-label="Steps">
          <div className="mlogo"><img src="/brand/matrix-logo-white.png" alt="Matrix Academy" /></div>
          <div className="mctx"><b>Test Seating</b></div>
          <nav className="mmenu">
            <div className="mgrp">Create seating plan</div>
            {shown.map((s, i) => {
              const done = doneMark(s.id) && step !== s.id;
              return (
                <button key={s.id} type="button" disabled={!canOpen(s.id) || !reached(s.id)} aria-current={step === s.id ? 'step' : undefined}
                  className={`mi ${step === s.id ? 'on' : ''} ${done ? 'done' : ''}`} onClick={() => setStep(s.id)}>
                  <i>{done ? '✓' : i + 1}</i><span>{s.label}</span>
                </button>
              );
            })}
          </nav>
        </aside>
      <div className="mbody">
        <div className="mhead">
          {/* one line: where the operator is and which test (the step lists show the step names) */}
          <h1 className="mtitle">Step {at + 1} of {shown.length} · {test.date ? fmtDateDMY(test.date) : 'No date yet'}{test.title ? ` · ${test.title}` : ''}</h1>
          <div className="card tilecard">
            <nav className="tiles" aria-label="Steps">
              {shown.map((s, i) => {
                const done = doneMark(s.id) && step !== s.id;
                return (
                  <button key={s.id} type="button" disabled={!canOpen(s.id) || !reached(s.id)} aria-current={step === s.id ? 'step' : undefined}
                    className={`tile ${step === s.id ? 'on' : ''} ${done ? 'done' : ''}`} onClick={() => setStep(s.id)}>
                    {done && <span className="ck">✓</span>}<span className="ti">{TILE_IC[s.id]}</span>{i + 1}. {s.label}
                  </button>
                );
              })}
            </nav>
          </div>
        </div>
      <div className={`shell ${showSide ? 'with-side' : ''}`}>
      <main className={`main dir-${dir}`}>
        {error && <div className="alert bad" role="alert"><span>{error}</span><button className="link" onClick={() => setError('')}>Dismiss</button></div>}
        {notice && !error && <div className="alert info"><span>{notice}</span><button className="link" onClick={() => setNotice('')}>OK</button></div>}
        {busy && <div className="busy" role="status"><span className="spin" aria-hidden="true" />{busy}</div>}

        {step === 'students' && (
          <section>
            <Scene kind="sheet" loaded={!!adm} />
            <FileCard title="Admission list" hint="Columns: Roll_Number, Student_Name, Gender, Course, Batch, Medium, Status"
              loaded={adm && (() => {
                const extra = [adm.inactive ? `${adm.inactive} inactive left out` : '', adm.duplicates ? `${adm.duplicates} duplicate rolls skipped` : '', adm.savedAt ? `kept in this browser since ${new Date(adm.savedAt).toLocaleDateString('en-IN', { day: 'numeric', month: 'short' })}` : ''].filter(Boolean);
                return <><b>{adm.fileName}</b><span>{pl(adm.students.length, 'active student')} · {pl(batches.length, 'batch')}</span>{extra.length > 0 && <span className="muted small fc-extra">{extra.join(' · ')}</span>}</>;
              })()}
              onFile={onAdmission} onRemove={removeAdmission} template={() => downloadTemplate('admission')} download={adm && adm.buf ? downloadAdmission : null} big />
            {adm && adm.shared && adm.shared.length > 0 && <div className="alert info"><span>Kept apart by course (same batch code in two courses): {adm.shared.slice(0, 8).join(', ')}{adm.shared.length > 8 ? ', …' : ''}.</span></div>}
            {adm && !adm.students.some((x) => String(x.Gender || '').trim()) && <div className="alert warn"><span>No Gender values in the admission list: add a Gender column (M / F) so “Girls allowed” rules work.</span></div>}
            <BuildingSettings settings={settings} setSettings={setSettings}
              facts={`${settings.roomFile || 'Built-in list'} · ${pl(settings.rooms.length, 'room')} · ${pl(settings.labs.length, 'lab')} · ${labSeats} lab seats`}>
              <FileCard title="Room and lab list" hint="Sheets Room_Capacity and LAB_Capacity · saved in this browser, upload again only when rooms change"
                loaded={<><b>{settings.roomFile || 'Built-in list'}</b><span>{pl(settings.rooms.length, 'room')} · {pl(settings.labs.length, 'lab')} · {labSeats} lab seats</span></>}
                onFile={onRoomFile} template={() => downloadTemplate('rooms')} download={downloadRoomList} />
            </BuildingSettings>
            <div className="card rules-card">
              <b className="q-l">Seating rules</b>
              <SeatRules settings={settings} setSettings={setSettings} students={adm?.students || []} />
            </div>
            {showErr && step1Errors.length > 0 && (
              <div className="alert bad" role="alert"><span><b>Seating cannot start yet:</b>{step1Errors.map((e) => <Fragment key={e}><br />· {e}</Fragment>)}</span></div>
            )}
            {adm && <Nav next={() => {
              if (step1Errors.length) { setShowErr(true); setTimeout(() => { const el = document.querySelector('.main .alert.bad'); if (el) el.scrollIntoView({ behavior: 'smooth', block: 'center' }); }, 30); return; }
              setShowErr(false); reachAt.current = 0; setTest(initialTest()); setResults(null); setCur(''); setSmdCodes([]); setStep('test');
            }} />}
          </section>
        )}

        {step === 'special' && (
          <section>
            <p className="small muted step-lead">{isMdt ? 'Paste or upload roll numbers. In a multi-day test they sit with their batch.' : 'Paste or upload roll numbers, then pick their rooms or labs.'}</p>
              {['Monitoring', 'Due fee'].map((f) => (
                <div className="card special" key={f}>
                  <div className="special-head"><b>{f} students</b>{lists[f].length > 0 && adm ? <span className="small">{listNeed(f)} in this test{listNeed(f) !== lists[f].length ? <span className="muted"> ({pl(lists[f].length, 'roll number')} pasted)</span> : null}</span> : null}</div>
                  {f === 'Due fee' && (() => { const dueSet = new Set(lists['Due fee']); const both = lists.Monitoring.filter((r) => dueSet.has(r)).length; return both ? <p className="small warnt">{pl(both, 'student')} on both lists: seated with the due fee students only.</p> : null; })()}
                  <div className="special-list">
                    <RollBox rolls={lists[f]} onChange={(rolls) => setLists((l) => ({ ...l, [f]: rolls }))} label={`${f} roll numbers`} />
                    <RollUpload onFile={(file) => onRollFile(f, file)} />
                  </div>
                  {f === 'Monitoring' && isRpt && lists[f].length > 0 && rptTimes.length > 1 && (
                    <div className="q">
                      <b className="q-l">At which time do they write?</b>
                      <div className="seg sm" role="group" aria-label="Time of the monitoring students">
                        <button className={settings.monTime == null ? 'on' : ''} onClick={() => setSettings((x) => ({ ...x, monTime: null }))}>With their batch</button>
                        {rptTimes.map((t, k) => <button key={k} className={settings.monTime === k ? 'on' : ''} onClick={() => setSettings((x) => ({ ...x, monTime: k }))}>Time {k + 1} · {fmtTime(t.start)}</button>)}
                      </div>
                      <p className="muted small">{settings.monTime == null ? 'Each monitoring student writes at their batch\'s time.' : `All monitoring students write at Time ${settings.monTime + 1}. Their rooms below are kept for them at that time only.`}</p>
                    </div>
                  )}
                  {!isMdt && lists[f].length > 0 && <PinPicker rooms={pinRooms} labs={pinLabs} order={settings.buildingOrder} value={settings.pins[f] || []} other={lists[f === 'Monitoring' ? 'Due fee' : 'Monitoring'].length ? settings.pins[f === 'Monitoring' ? 'Due fee' : 'Monitoring'] || [] : []}
                    otherLabel={f === 'Monitoring' ? 'due fee' : 'monitoring'} need={listNeed(f)} setCap={setPinCapOf}
                    onChange={(keys) => setSettings((x) => ({ ...x, pins: { ...x.pins, [f]: keys } }))} label={f} />}
                  {!isMdt && lists[f].length > 0 && (settings.pins[f] || []).length > 0 && (
                    <div className="q">
                      <b className="q-l">Other students in these rooms?</b>
                      <div className="seg sm" role="group" aria-label={`Other students in the ${f.toLowerCase()} rooms`}>
                        <button className={!(settings.pinShare || {})[f] ? 'on' : ''} onClick={() => setSettings((x) => ({ ...x, pinShare: { ...(x.pinShare || {}), [f]: false } }))}>Only {f.toLowerCase()} students</button>
                        <button className={(settings.pinShare || {})[f] ? 'on' : ''} onClick={() => setSettings((x) => ({ ...x, pinShare: { ...(x.pinShare || {}), [f]: true } }))}>Share empty seats</button>
                      </div>
                      <p className="muted small">{(settings.pinShare || {})[f] ? `${f} students sit first; other students of the test fill the seats left.` : `Nobody else sits in these rooms, even if seats are left.`}</p>
                    </div>
                  )}
                </div>
              ))}
            {showErr && specialErrors.length > 0 && (
              <div className="alert bad" role="alert"><span><b>Cannot continue yet:</b>{specialErrors.map((e) => <Fragment key={e}><br />· {e}</Fragment>)}</span></div>
            )}
            <Nav back={() => setStep('test')} next={() => {
              if (specialErrors.length) { setShowErr(true); setTimeout(() => { const el = document.querySelector('.main .alert.bad'); if (el) el.scrollIntoView({ behavior: 'smooth', block: 'center' }); }, 30); return; }
              setShowErr(false); setStep(isMdt ? 'systems' : 'mode');
            }} />
          </section>
        )}

        {(step === 'test' || step === 'mode') && (
          <PaperStep key={step} part={step === 'mode' ? 'mode' : 'setup'} scene={step === 'mode' ? <Scene kind="split" online={sceneTotals.online} offline={sceneTotals.offline} /> : <Scene kind="calendar" date={test.date} time={firstSlot && firstSlot.start} />} setupReady={setupReady} goMode={() => { // operator, 18 Dec 2026: the monitoring and due fee lists are asked fresh for every test
              setLists({ Monitoring: [], 'Due fee': [] });
              // operator, 18 Dec 2026: seats start at the normal numbers for every test (no raised or lowered seats carried over)
              setPinCap({}); setTest((t) => ({ ...t, papers: t.papers.map((p) => ({ ...p, cap: {}, labCap: {}, ...(p.rpt ? { rpt: { ...p.rpt, capAt: {}, counts: {} } } : {}) })) }));
              setSettings((x) => ({ ...x, pins: { ...x.pins, Monitoring: [], 'Due fee': [] }, pinShare: {}, monTime: null })); setStep('special'); }} goTest={() => setStep('test')} test={test} setTest={setTest} setPaper={setPaper} setSlot={setSlot} courses={courses} phases={phases} ownerOf={ownerOf} slotOf={slotOf}
            phaseBatches={phaseBatches} studentsByBatch={studentsByBatch} studentMode={studentMode} setStudentMode={setStudentMode}
            sumSlot={sumSlot} paperOk={paperOk} specMissOf={prtSpecMiss} start={startPaper} back={() => setStep(step === 'mode' ? 'special' : 'students')} labSeatsOf={labSeatsOf} labsOf={(p) => general(labsOf(p))} adjustLabs={adjustAllLabs} setLabCap={setAllLabCap} seatsAtOf={seatsAtOf} labsAtK={(p, k) => general(labsAt(p, { id: `${p.id}-t${k}` }))} adjustTime={(p, k, how, v, keys) => adjustTimeLabs(p, { id: `${p.id}-t${k}` }, how, v, keys)} setTimeCap={(p, k, key, v) => setTimeLabCap(p, { id: `${p.id}-t${k}` }, key, v)} raiseTime={(p, k, need) => raiseTime(p.id, k, need)}
            blds={settings.buildingOrder.filter((b) => roomsOn.some((r) => r.building === b))} girlsRule={settings.girlsLate || { on: null, after: '17:30' }} noCourse={noCourse} roomsOf={(p) => general(roomsOf(p))}
            mdtSetup={isMdt ? <MdtSetup mdt={mdt} setMdt={setMdt} batches={batches} courses={courses} phases={phases} noCourse={noCourse} /> : null} />
        )}

        {step === 'labs' && curP && (
          <LabStep scene={<Scene kind="labs" n={labScene.n} fill={labScene.fill} />} p={curP} needed={labsNeeded} labsOn={general(labsOf(curP))} labsAt={(s) => general(labsAt(curP, s), timeIdx(s))} adjustLabs={(how, v, keys) => adjustAllLabs(curP, how, v, keys)} setLabCap={(k, v) => setAllLabCap(curP, k, v)} adjustTime={(s, how, v, keys) => adjustTimeLabs(curP, s, how, v, keys)} fill={isRpt ? { next: (s) => { const k = timeIdx(s); const nx = curP.slots.find((x) => x.id === `${curP.id}-t${k + 1}`); return nx ? { name: nx.name, n: countSlot(curP, nx).online } : null; }, moved: (s) => (curP.rpt.moves || []).filter((m) => m.to === timeIdx(s)).reduce((a, m) => a + m.rolls.length, 0), go: (s, n) => fillFromNext(curP, s, n), undo: (s) => undoFill(curP, s) } : null} setTimeCap={(s, k, v) => setTimeLabCap(curP, s, k, v)} order={settings.buildingOrder} setSlot={setSlot} planOf={planOf} girlsOf={(s) => girlsOf(curP, s)} topLabs={(s) => groupTop(curP, s, topLabsOf)}
            back={() => setStep('mode')} next={() => setStep('rooms')} label="Continue"
            pickBar={<PickBar mode={(curP.pick || {}).labs} what="labs" none={!labsNeeded} auto={() => pickAll(curP, 'labs')} self={() => selfPick(curP, 'labs')} />} />
        )}

        {step === 'rooms' && curP && (
          <RoomStep scene={<Scene kind="rooms" n={roomScene.n} fill={roomScene.fill} />} p={curP} needed={offlineNeeded} settings={settings} setSlot={setSlot} planOf={planOf}
            roomsOn={general(roomsOf(curP))} labsOn={general(labsOf(curP))} adjustLabs={(how, v, keys) => adjustAllLabs(curP, how, v, keys)} setLabCap={(k, v) => setAllLabCap(curP, k, v)} girlsOf={(s) => girlsOf(curP, s)} topBlds={(s) => groupTop(curP, s, topBldsOf)} adjustCap={(...a) => adjustCap(curP, ...a)} setRoomCap={(...a) => setRoomCap(curP, ...a)}
            back={() => setStep('labs')} next={prepare} label="Prepare seating"
            pickBar={<PickBar mode={(curP.pick || {}).buildings} what="buildings" none={!offlineNeeded} auto={() => pickAll(curP, 'buildings')} self={() => selfPick(curP, 'buildings')} />} />
        )}

        {step === 'systems' && isMdt && (
          <MdtSystems mdt={mdt} setMdt={setMdt} dates={mdtDates} labs={labsOn} rooms={roomsOn} blds={mdtBlds} order={settings.buildingOrder} places={mdtPlaces} girlsOk={settings.girlsOk} students={mdtStudents} plan={mdtPreview}
            back={() => setStep('special')} next={() => runMdt('smd')} ready={mdtReady} />
        )}

        {step === 'smd' && results && (
          <section>
            <SmdCodes batches={smdBatches} codes={smdCodes} setCodes={setSmdCodes} />
            {smdMissing.length > 0 && <p className="small bad">{pl(smdMissing.length, 'batch')} still without a paper code: {smdMissing.slice(0, 12).join(', ')}{smdMissing.length > 12 ? ', …' : ''}.</p>}
            {smdNoName && <p className="small bad">Give every paper code a name.</p>}
            <Nav back={() => setStep(isMdt ? 'systems' : 'rooms')} next={() => setStep('result')} nextOk={!smdMissing.length && !smdNoName} nextLabel="Continue to seating" />
          </section>
        )}
        {step === 'result' && results && isMdt && (
          <MdtResult results={results} report={mdtReport} dates={mdtDates} papers={mdt.papers} download={download} downloadBoard={downloadBoard}
            hasDue={results.some((x) => x.result.assigned.some((st) => st.Flag === 'Due fee'))} back={() => setStep('smd')} />
        )}
        {step === 'result' && results && !isMdt && (
          <ResultStep results={results} order={settings.buildingOrder} dateISO={test.date}
            reshuffle={async () => { if (await askConfirm('Reshuffle every seat? The current seating is replaced.', 'Reshuffle')) run(Math.floor(Math.random() * 1e9), test.papers, 'result'); }}
            download={download} downloadBoard={downloadBoard} boardData={boardData} back={() => setStep('smd')} goRooms={() => setStep('rooms')} />
        )}
        {step === 'result' && results && !isMdt && papers.some((p) => !p.done) && (
          <div className="alert info"><span>{papers.map((p, i) => (p.done ? '' : `Test ${i + 1}`)).filter(Boolean).join(', ')}: seating not made yet.</span><button className="btn sm" onClick={() => setStep('test')}>Set up next paper</button></div>
        )}
      </main>
      {showSide && (
        <aside className={`side ${sumOpen ? 'open' : ''}`} aria-label="Summary">
          <button type="button" className="side-toggle" aria-expanded={sumOpen} onClick={() => setSumOpen(!sumOpen)}>
            <b>Summary</b><span>{Number(appearing).toLocaleString('en-IN')} appearing</span><i aria-hidden="true">{sumOpen ? '▾' : '▴'}</i>
          </button>
          <div className="side-body">
            <SummaryBar adm={adm} papers={papers} appearing={appearing} groups={sumRows} special={special} kind={test.kind || 'PRT'}
              rules={`${SEAT_ORDERS[settings.seatOrder] || 'Seat order not chosen'}${settings.seatOrder2 && settings.seatOrder2 !== 'none' ? `, then ${(SEAT_ORDERS[settings.seatOrder2] || '').toLowerCase()}` : ''} · girls rule ${settings.girlsLate?.on ? `from ${fmtTime(settings.girlsLate.after || '17:30')}` : 'off'} · brothers and sisters apart: ${settings.apart ? 'yes' : 'no'}`}
              results={step === 'result' ? results : null} goRules={() => setStep('students')} goSpecial={() => setStep('special')} hideTimes={step === 'labs' || step === 'rooms'} />
          </div>
        </aside>
      )}
      </div>
      </div>
      <ConfirmHost />
    </div>
  );
}

// Summary on the right: only what the operator needs to decide. Before seating: how many students sit, and for each
// time whether the labs and classrooms are enough; monitoring / due fee seats; the seating rules. After seating: the
// outcome in one line, then online / offline / without a seat, and each seating file.
function SummaryBar({ adm, papers, appearing, groups, special, results, kind, rules, goRules, goSpecial }) {
  const n = (v) => Number(v || 0).toLocaleString('en-IN');
  const Bar = ({ label, need, have, note, shortText }) => {
    const pct = have ? Math.min(100, Math.round((need / have) * 100)) : need ? 100 : 0;
    const short = Math.max(0, need - have);
    return (
      <div className={`sbar ${short ? 'bad' : ''}`}>
        <div className="sbar-t"><span>{label}</span><b>{n(need)} <em>/ {n(have)} seats</em></b></div>
        <div className="sbar-b"><i style={{ width: `${pct}%` }} /></div>
        <span className="sbar-s">{short ? shortText(short) : `${n(have - need)} seats free`}{note ? ` · ${note}` : ''}</span>
      </div>
    );
  };
  const sp = special.length > 0 && (
    <div className="sgrp">
      <h4>Monitoring and due fee</h4>
      <p className="small muted">From the batches picked for this test: {special.map((x) => `${n(x.need)} ${x.flag === 'Due fee' ? 'due fee' : 'monitoring'}`).join(', ')}. Keep only that many seats.</p>
      {special.map((x) => (
        <div key={x.flag} className={`sline ${x.seats >= x.need && x.seats ? 'good' : x.need ? 'bad' : ''}`}>
          <span>{x.flag}</span><b>{n(x.need)} students · {n(x.seats)} seats kept</b>
          {x.need > 0 && (!x.seats || x.seats < x.need) && goSpecial && <button className="link small" onClick={goSpecial}>Pick their rooms</button>}
        </div>
      ))}
    </div>
  );
  if (results) {
    const all = results.flatMap((x) => x.result.assigned);
    const on = all.filter((s) => s.Mode === 'Online').length;
    const moved = results.reduce((a, x) => a + (x.result.movedOffline || 0), 0);
    const notSeated = results.reduce((a, x) => a + x.result.unseated.length, 0);
    return (
      <div className="sum2" role="status">
        <div className={`shero ${notSeated ? 'bad' : 'good'}`}>
          <span>{notSeated ? 'Seating made, with gaps' : 'Seating ready'}</span>
          <b>{notSeated ? `${n(notSeated)} without a seat` : `All ${n(all.length)} seated`}</b>
          <small>{notSeated ? 'See the Not_Seated sheet, add rooms or labs and prepare again' : `${pl(results.length, 'seating file')}`}</small>
        </div>
        <div className="sgrp">
          <div className="sline"><span>Online · labs</span><b><Num v={on} /></b></div>
          <div className="sline"><span>Offline · classrooms</span><b><Num v={all.length - on} /></b></div>
          {moved > 0 && <div className="sline warn"><span>Moved offline (labs full)</span><b>{n(moved)}</b></div>}
        </div>
        <div className="sgrp">
          <h4>Seating files</h4>
          {results.map((x) => (
            <div key={x.paper.id} className={`sline ${x.result.unseated.length ? 'bad' : ''}`}>
              <span>{x.paper.name}</span><b>{n(x.result.assigned.length)}{x.result.unseated.length ? ` · ${n(x.result.unseated.length)} left` : ''}</b>
            </div>
          ))}
        </div>
      </div>
    );
  }
  const shortAll = groups.reduce((a, g) => a + g.offlineShort, 0);
  return (
    <div className="sum2" role="status">
      <div className={`shero ${groups.length && shortAll ? 'bad' : groups.length ? 'good' : ''}`}>
        <span>Students in this {kind || 'test'}</span>
        <b><Num v={appearing} /></b>
        <small>of {n(adm.students.length)} active · {pl(papers.reduce((a, p) => a + p.slots.filter((s) => s.batches.length).length, 0), kind === 'RPT' ? 'time' : 'paper')}</small>
      </div>
      <div className="sgrp">
        <h4>Seats at each time</h4>
        {!groups.length && <p className="muted small">Pick phases and batches to see the seats.</p>}
        {groups.map((g, i) => (
          <div className={`stime ${g.top ? 'top' : ''}`} key={`${g.label}-${g.start}-${i}`}>
            <div className="stime-h"><b>{g.sh && g.sh.length > 1 ? g.sh.map((a) => `${fmtTime(a.start)}–${fmtTime(a.end)}`).join(' and ') : `${fmtTime(g.start)}–${fmtTime(g.end)}`}</b><span className="stime-n">{g.label}</span><span className={`pill ${g.offlineShort ? 'bad' : g.onlineShort ? 'warn' : 'good'}`}>{g.offlineShort ? 'Short' : g.onlineShort ? 'Labs full' : 'OK'}</span></div>
            {g.online > 0 && <Bar label="Online · labs" need={g.online} have={g.onlineSeats} note={g.labsPicked ? '' : 'labs not picked yet'} shortText={(s) => `${n(s)} more than the labs: they sit offline`} />}
            {g.offline > 0 && <Bar label="Offline · rooms" need={g.offline} have={g.offlineSeats} note={g.roomsPicked ? '' : g.rpt ? 'rooms picked at seating' : 'all buildings, not picked yet'} shortText={(s) => `${n(s)} without a seat`} />}
          </div>
        ))}
      </div>
      {sp}
      <div className="sgrp">
        <h4>Seating rules</h4>
        <p className="small">{rules}</p>
      </div>
    </div>
  );
}


function FileCard({ title, hint, loaded, onFile, onRemove, template, download, big }) {
  const [over, setOver] = useState(false);
  const inp = useRef(null);
  return (
    <div className={`filecard ${big ? 'big' : ''} ${over ? 'over' : ''} ${loaded ? 'loaded' : ''}`}
      onDragOver={(e) => { e.preventDefault(); setOver(true); }} onDragLeave={() => setOver(false)}
      onDrop={(e) => { e.preventDefault(); setOver(false); onFile(e.dataTransfer.files[0]); }}>
      <span className="fc-ic">{Ico.file}</span>
      <div className="fc-body">
        <b className="fc-title">{title}</b>
        {loaded ? <div className="fc-stat">{loaded}</div> : <span className="muted">.xlsx</span>}
      </div>
      <div className="fc-act">
        <button type="button" className={`btn ${loaded ? 'ghost' : 'primary'}`} onClick={() => inp.current.click()}>{Ico.upload}{loaded ? 'Replace' : 'Upload'}</button>
        <input ref={inp} hidden type="file" accept=".xlsx" onChange={(e) => { onFile(e.target.files[0]); e.target.value = ''; }} />
        {/* nothing loaded: Upload and Template; loaded: Replace, the rest folded under More */}
        {!loaded ? (template ? <button type="button" className="tpl" onClick={template}>{Ico.down}Template</button> : null) : (download || template || onRemove) ? (
          <details className="fc-more">
            <summary className="tpl">More ▾</summary>
            <div className="fc-more-list" onClick={(e) => { const d = e.currentTarget.closest('details'); if (d && e.target.closest('button')) d.open = false; }}>
              {download ? <button type="button" onClick={download} title={`Download the ${title.toLowerCase()} in use now`}>{Ico.down}Download</button> : null}
              {template ? <button type="button" onClick={template}>{Ico.down}Template</button> : null}
              {onRemove ? <button type="button" className="danger" onClick={onRemove}>{Ico.bin}Remove</button> : null}
            </div>
          </details>
        ) : null}
      </div>
    </div>
  );
}

// "Pick for me" or "I'll pick" (operator, 17 Dec 2026): nothing is picked until the operator chooses; after "Pick for me"
// the picks can still be changed by hand
function PickBar({ mode, what, none, auto, self }) {
  if (none) return null;
  return (
    <div className="card slotcard pickbar">
      <b>How to pick the {what}?</b>
      <div className="seg" role="group" aria-label={`Pick the ${what}`}>
        <button className={mode === 'auto' ? 'on' : ''} onClick={auto}>Pick for me</button>
        <button className={mode === 'self' ? 'on' : ''} onClick={self}>I'll pick</button>
      </div>
      <p className="muted small">{mode === 'auto' ? 'Picked for you. Change any pick below.' : mode === 'self' ? `Tick the ${what} for each time below.` : 'Pick for me, or tick them yourself.'}</p>
    </div>
  );
}

function Nav({ back, next, nextOk = true, nextLabel = 'Continue', hint, children }) {
  return (
    <div className="nav">
      {back && <button className="btn ghost" onClick={back}>Back</button>}
      <span className="nav-hint muted">{hint}</span>
      {children}
      {next && <button className="btn primary" disabled={!nextOk} onClick={next}>{nextLabel}</button>}
    </div>
  );
}

// Folded rows (papers, tests, special batches): an answered row can fold to one summary line. Nothing folds on its own
// while it is being edited: rows not answered on mount (or not answered at any time since) stay open until the
// operator presses Done. A row that is not fully answered is never folded. Screen state only, never saved.
function useFolds(ids, completeOf) {
  const [open, setOpen] = useState(() => ids.filter((id) => !completeOf(id)));
  const inc = ids.filter((id) => !completeOf(id));
  useEffect(() => {
    if (inc.some((id) => !open.includes(id))) setOpen((o) => [...new Set([...o, ...inc])]);
  }, [inc.join('|')]); // eslint-disable-line react-hooks/exhaustive-deps
  return {
    folded: (id) => completeOf(id) && !open.includes(id),
    // solo: open this one and fold the other answered ones
    open: (id, solo = false) => setOpen((o) => (solo ? [id, ...o.filter((x) => x !== id && !completeOf(x))] : [...new Set([...o, id])])),
    close: (id) => setOpen((o) => o.filter((x) => x !== id)),
  };
}

function PaperStep({ mdtSetup = null, scene = null, part = 'setup', setupReady, goMode, goTest, test, setTest, setPaper, setSlot, courses, phases, ownerOf, slotOf, phaseBatches, studentsByBatch, studentMode, setStudentMode, sumSlot, paperOk, specMissOf = () => [], start, back, labSeatsOf, labsOf, adjustLabs, setLabCap, seatsAtOf = () => [], labsAtK = (p) => labsOf(p), adjustTime = null, setTimeCap = null, raiseTime = null, blds, girlsRule, noCourse, roomsOf }) {
  const topOf = (p) => new Set(p.top || []);
  const setTopOf = (p) => (fn) => setPaper(p.id, { top: [...fn(new Set(p.top || []))] });
  // PRT with more than one test: answered tests fold to one line (Edit opens one, Done folds it)
  const testFold = useFolds(test.papers.map((p) => p.id), (id) => { const p = test.papers.find((x) => x.id === id); return !!p && setupReady(p); });
  const addPaper = () => { const np = newPaper(); setTest({ ...test, papers: [...test.papers, np] }); testFold.open(np.id, true); };
  const kind = test.kind || 'PRT';
  // a saved sheet title stays in view (opened once, on arrival; the operator may close it)
  const [titleOpen] = useState(() => !!(test.title || '').trim());
  const setKind = async (k) => {
    if (k === kind) return;
    if (test.papers.some((p) => p.courses.length) && !(await askConfirm('Switch the test type? The tests set up below are cleared.', 'Switch', true))) return;
    setTest((t) => ({ ...t, kind: k, papers: [newPaper()], date: k === 'MDT' ? '' : t.date, mdt: k === 'MDT' ? { ...MDT_NEW } : undefined }));
  };
  // one test on the Online / Offline step: its Continue sits in the bottom bar (the card gives the reason when it cannot)
  const single = part === 'mode' && test.papers.length === 1 && setupReady(test.papers[0]);
  const cardOf = (p, i) => (kind === 'RPT' ? (
    <RptCard key={p.id} part={part} p={p} i={i} n={test.papers.length} setPaper={setPaper} remove={() => removePaper(p.id)} courses={courses} phases={phases} sumSlot={sumSlot} ok={paperOk(p) && !specMissOf(p).length} start={() => start(p)} back={single ? back : null} top={topOf(p)} setTop={setTopOf(p)} blds={blds} noCourse={noCourse} rooms={roomsOf(p)} nOf={(b) => (studentsByBatch[b] || []).length}
      labSeats={labSeatsOf(p)} seatsAt={seatsAtOf(p)} labsAtK={(k) => labsAtK(p, k)} raiseTime={raiseTime && ((k, need) => raiseTime(p, k, need))} adjustTime={adjustTime && ((k, how, v, keys) => adjustTime(p, k, how, v, keys))} setTimeCap={setTimeCap && ((k, key, v) => setTimeCap(p, k, key, v))} labsOn={labsOf(p)} adjustLabs={(how, v, keys) => adjustLabs(p, how, v, keys)} setLabCap={(k, v) => setLabCap(p, k, v)}
      swapCtx={{ rule: girlsRule, studentsOf: (b) => (studentsByBatch[b] || []).map((x) => ({ roll: x.Roll_Number, girl: isGirl(x) })) }} />
  ) : (
    <PaperCard key={p.id} part={part} p={p} i={i} n={test.papers.length} setPaper={setPaper} setSlot={setSlot} remove={() => removePaper(p.id)}
      courses={courses} phases={phases} ownerOf={ownerOf} slotOf={slotOf} phaseBatches={phaseBatches}
      studentsByBatch={studentsByBatch} studentMode={studentMode} setStudentMode={setStudentMode}
      top={topOf(p)} setTop={setTopOf(p)} sumSlot={sumSlot} ok={paperOk(p) && !specMissOf(p).length} specMiss={specMissOf(p)} start={() => start(p)} back={single ? back : null} labs={labsOf(p)} blds={blds} noCourse={noCourse} rooms={roomsOf(p)} nOf={(b) => (studentsByBatch[b] || []).length}
      fold={part === 'setup' && test.papers.length > 1 ? { folded: testFold.folded(p.id), edit: () => testFold.open(p.id, true), done: () => testFold.close(p.id) } : null} />
  ));
  if (part === 'mode') {
    const ready = test.papers.map((p, i) => [p, i]).filter(([p]) => setupReady(p));
    const notYet = test.papers.map((p, i) => [p, i]).filter(([p]) => !setupReady(p));
    return (
      <section>
        {scene}
        <div className="papers">{ready.map(([p, i]) => cardOf(p, i))}</div>
        {notYet.length > 0 && <div className="alert info"><span>{notYet.map(([p, i]) => `Test ${i + 1}`).join(', ')} {notYet.length > 1 ? 'are' : 'is'} not set up yet.</span><button className="btn sm" onClick={goTest}>Finish on Test & papers</button></div>}
        {!single && <Nav back={back} />}
      </section>
    );
  }
  const removePaper = (id) => setTest({ ...test, papers: test.papers.filter((p) => p.id !== id) });
  return (
    <section>
      {scene}
      {/* the type first: it decides which dates are asked */}
      <div className="typebar">
        <b>Test type</b>
        <div className="seg" role="group" aria-label="Test type">
          <button className={kind === 'PRT' ? 'on' : ''} aria-pressed={kind === 'PRT'} onClick={() => setKind('PRT')}>PRT</button>
          <button className={kind === 'RPT' ? 'on' : ''} aria-pressed={kind === 'RPT'} onClick={() => setKind('RPT')}>RPT</button>
          <button className={kind === 'MDT' ? 'on' : ''} aria-pressed={kind === 'MDT'} onClick={() => setKind('MDT')}>Multi-day</button>
        </div>
        <span className="muted small">{kind === 'RPT' ? 'Batches spread over time slots automatically.' : kind === 'MDT' ? 'Online over 3–4 days.' : 'Set up each paper.'}</span>
      </div>
      <div className="card form">
        {kind === 'MDT' && <>
          <label className="field"><span>Start date</span>
            <input type="date" value={(test.mdt || {}).start || ''} onChange={(e) => setTest({ ...test, date: e.target.value, mdt: { ...(test.mdt || {}), start: e.target.value } })} />
          </label>
          <label className="field mdt-days"><span>Number of days</span>
            <input type="number" min="1" max="10" value={(test.mdt || {}).days ?? 3} onChange={(e) => setTest({ ...test, mdt: { ...(test.mdt || {}), days: Math.min(10, Math.max(1, Number(e.target.value) || 1)) } })} />
          </label>
        </>}
        {kind !== 'MDT' && <label className="field">
          <span>Test date</span>
          <input type="date" value={test.date} onChange={(e) => setTest({ ...test, date: e.target.value })} autoFocus={!!test.kind} />
        </label>}
        <details className="moreopts" open={titleOpen}>
          <summary className="small">More options</summary>
          <label className="field grow">
            <span>Sheet title <em className="muted">(optional)</em></span>
            <input type="text" placeholder="e.g. Momentum PRT Seating Arrangement" value={test.title} onChange={(e) => setTest({ ...test, title: e.target.value })} />
          </label>
        </details>
      </div>
      {kind === 'MDT' && mdtSetup}
      {kind === 'MDT' && <Nav back={back} next={goMode} nextOk={test.papers.some(setupReady)} hint={test.papers.some(setupReady) ? '' : 'Pick the start date and the phases'} />}
      {kind !== 'MDT' && test.date && (
        <>
          <div className="papers">{test.papers.map(cardOf)}</div>
          <button type="button" className="addslot" onClick={addPaper}>{Ico.plus}Add another test (other courses)</button>
        </>
      )}
      {kind !== 'MDT' && <Nav back={back} next={goMode} nextOk={!!test.date && test.papers.some(setupReady)}
        hint={!test.date ? 'Pick the test date first' : test.papers.some(setupReady) ? '' : kind === 'RPT' ? 'Pick a course and its phases' : 'Each paper needs a time, phases and batches'} />}
    </section>
  );
}

function TimeRow({ label, value, onChange, onRemove }) {
  const bad = !shiftOk(value);
  const set = (key, v) => {
    const o = { start: value.start, end: value.end };
    if (key === 'start') { const len = o.end && o.start ? mins(o.end) - mins(o.start) : 180; o.start = v; o.end = v ? hhmm(mins(v) + (len > 0 ? len : 180)) : o.end; } else o.end = v;
    onChange(o);
  };
  return (
    <div className={`slot ${bad ? 'bad' : ''}`}>
      <b className="shift-l">{label}</b>
      <label className="field"><span>Starts</span><input type="time" value={value.start} onChange={(e) => set('start', e.target.value)} /></label>
      <label className="field"><span>Ends</span><input type="time" value={value.end} onChange={(e) => set('end', e.target.value)} /></label>
      <span className="slot-time muted">{bad ? 'Set the end time' : `${range(value)} · ${Math.round((mins(value.end) - mins(value.start)) / 6) / 10} h`}</span>
      {onRemove && <button type="button" className="iconbtn danger" onClick={onRemove} aria-label={`Remove ${label}`} title="Remove this time">{Ico.bin}</button>}
    </div>
  );
}

// Big coloured seat summary of one paper
function SeatBoard({ s, mode }) {
  const n = (v) => Number(v || 0).toLocaleString('en-IN');
  return (
    <div className="seatboard">
      {mode !== 'Offline' && (
        <div className={`sb ${s.onlineShort ? 'warn' : 'good'}`}>
          <span>Online (computer labs)</span>
          <b>{n(s.online)} students</b>
          <small>{n(s.onlineSeats)} lab seats · {s.onlineShort ? `${n(s.onlineShort)} more than the labs: they sit offline` : `${n(s.onlineLeft)} empty online seats`}</small>
        </div>
      )}
      {(mode !== 'Online' || s.overflow > 0) && (
        <div className={`sb ${s.offlineShort ? 'bad' : 'good'}`}>
          <span>Offline (classrooms)</span>
          <b>{n(s.offline)} students</b>
          <small>{n(s.offlineSeats)} classroom seats · {s.offlineShort ? `${n(s.offlineShort)} without a seat` : `${n(s.offlineLeft)} empty offline seats`}{s.overflow ? ` · includes ${n(s.overflow)} from online` : ''}</small>
        </div>
      )}
    </div>
  );
}

const toggleIn = (list, x) => (list.includes(x) ? list.filter((y) => y !== x) : [...list, x]);
// Keep only the batches that belong to the given phases
const keepBatches = (s, phases, keys) => {
  const keep = new Set(phases.filter((g) => keys.includes(g.key)).flatMap((g) => g.batches.map((b) => b.batch)));
  return { phases: keys, batches: s.batches.filter((b) => keep.has(b)), online: s.online.filter((b) => keep.has(b)) };
};

// ---------- RPT: one course, its phases, online or offline, then the batches are spread over the time slots automatically
// 1 shift: four times (6-9, 10-1, 2-5, 5:30-8:30). 2 shifts: two times, each sat in two shifts with the same seats.
const rptTimes = (two) => (two
  ? [{ start: '06:00', end: '09:00', s2: { start: '14:00', end: '17:00' } }, { start: '10:00', end: '13:00', s2: { start: '17:30', end: '20:30' } }]
  : [{ start: '06:00', end: '09:00' }, { start: '10:00', end: '13:00' }, { start: '14:00', end: '17:00' }, { start: '17:30', end: '20:30' }]);
const rptDefault = () => ({ phases: [], mode: '', two: false, times: rptTimes(false) });
// Which batches sit at each time: 'labs' (default for online) fills each time up to the lab seats and moves the rest to the
// next time, splitting a batch where needed; 'equal' keeps batches whole with about the same number at each time.
// The operator's own changes (r.pins: batches put at a time, r.outs: batches taken out of a time) always win.
// r.spread (operator, 17 Dec 2026): 'auto' = batches in a random order (r.seed), each time filled up to its lab seats or
// to the number of students asked for it (r.counts[time]); 'pick' = the operator puts each batch at a time (r.pins).
function rptPlan(r, phases, cap, sep = null) {
  let batches = phases.filter((g) => r.phases.includes(g.key)).flatMap((g) => g.batches).filter((b) => !(sep && sep.batches.includes(b.batch)));
  if (r.spread === 'auto' && r.seed) batches = shuffle(batches, makeRng(r.seed));
  const reserve = sep ? sep.reserve : {};
  const counts = r.spread === 'auto' ? r.counts || {} : {};
  const asked = (i) => counts[i] != null && counts[i] !== '';
  const hasCounts = r.times.some((_, i) => asked(i));
  const capOf = (i) => (Array.isArray(cap) ? Number(cap[i] ?? cap[cap.length - 1]) || 0 : cap);
  const capX = hasCounts ? r.times.map((_, i) => (asked(i) ? Number(counts[i]) + (Number(reserve[i]) || 0) : capOf(i))) : cap;
  const fill = r.spread === 'pick' ? 'none' : hasCounts ? 'labs' : r.mode === 'Offline' ? 'equal' : 'labs';
  return rptFill({ batches, n: r.times.length, cap: capX, fill, noGirlsAt: -1, pins: r.pins || {}, outs: r.outs || {}, reserve });
}
const shiftsOfTime = (r, t) => [{ start: t.start, end: t.end }, ...(r.two && t.s2 ? [t.s2] : [])];
// Special batches seated separately (p.topSep, asked at the top of the RPT card): each special batch is asked on its own
// (p.topSep.rows[batch]: mode, shifts, time, labs or buildings, and whether other batches may use the seats it leaves
// empty). Batches with the same mode and time sit in one seating, each in its own labs and buildings first.
// A lab or building kept "only for this batch" is blocked for everyone else at every test time it overlaps; one shared
// with other batches gives its empty seats to them. null until every special batch has every answer.
const topRowMissing = (t) => {
  const miss = [];
  if (!t || !t.mode) miss.push('online or offline');
  if (!t || !t.start || !t.end || mins(t.end) <= mins(t.start)) miss.push('time');
  else if (t.two && !(t.s2 && t.s2.start && t.s2.end && mins(t.s2.end) > mins(t.s2.start) && mins(t.s2.start) >= mins(t.end))) miss.push('shift 2 time');
  if (t && t.mode && t.mode !== 'Offline' && !(t.labs || []).length) miss.push('labs');
  if (t && t.mode && t.mode !== 'Online' && t.mode === 'Offline' && !(t.blds || []).length) miss.push('buildings');
  if (t && t.share == null) miss.push('others in these labs or not');
  return miss;
};
const rowShifts = (t) => [{ start: t.start, end: t.end }, ...(t.two && t.s2 ? [t.s2] : [])];
function topSepOf(p, r, phases, labsOn = []) {
  const T = p.topSep;
  if (!T || !T.on) return null;
  const info = Object.fromEntries(phases.filter((g) => r.phases.includes(g.key)).flatMap((g) => g.batches).map((b) => [b.batch, b]));
  const list = (p.top || []).filter((b) => info[b]);
  if (!list.length) return null;
  // one time and shifts for all special batches; mode, labs / buildings and sharing per batch
  const rows = list.map((b) => ({ batch: b, ...((T.rows || {})[b] || {}), two: !!T.two, start: T.start, end: T.end, s2: T.s2 }));
  if (rows.some((t) => topRowMissing(t).length)) return null;
  const capOf = (k) => Number((labsOn.find((l) => roomKey(l) === k) || {}).capacity || 0);
  const groups = new Map();
  for (const t of rows) {
    const key = [t.mode, t.start, t.end, t.two ? `${t.s2.start}-${t.s2.end}` : ''].join('|');
    if (!groups.has(key)) groups.set(key, { mode: t.mode, two: !!t.two, start: t.start, end: t.end, s2: t.two ? t.s2 : null, rows: [] });
    groups.get(key).rows.push({ batch: t.batch, labs: t.mode === 'Offline' ? [] : t.labs || [], blds: t.mode === 'Online' ? [] : t.blds || [], share: !!t.share, count: info[t.batch].count });
  }
  const slots = [...groups.values()].map((g) => ({
    ...g, batches: g.rows.map((x) => x.batch), labs: [...new Set(g.rows.flatMap((x) => x.labs))], blds: [...new Set(g.rows.flatMap((x) => x.blds))],
    over: r.times.map((x, i) => (shiftsOfTime(r, x).some((a) => rowShifts(g).some((b) => clash(a, b))) ? i : -1)).filter((i) => i >= 0),
  }));
  // Lab seats the other students cannot count on at each test time: every seat of a lab kept only for a special batch,
  // and the seats a special batch fills in a lab it shares
  const reserve = {};
  // = all seats of labs kept only for them, or the lab seats the special batches fill (in shared labs, and the online
  // students who do not fit their own labs and sit in the other labs), whichever is more
  r.times.forEach((_, k) => {
    let v = 0;
    for (const s of slots.filter((x) => x.over.includes(k))) {
      const excl = [...new Set(s.rows.filter((x) => !x.share).flatMap((x) => x.labs))].reduce((a, l) => a + capOf(l), 0);
      const fill = s.rows.reduce((a, x) => a + (x.labs.length ? (s.mode === 'Both' ? Math.min(x.count, x.labs.reduce((b, l) => b + capOf(l), 0)) : x.count) : 0), 0);
      const all = [...new Set(s.labs)].reduce((a, l) => a + capOf(l), 0);
      v += shiftKey(shiftsOfTime(r, r.times[k])) === shiftKey(rowShifts(s)) ? Math.max(excl, fill) : all;
    }
    if (v) reserve[k] = v;
  });
  return { slots, batches: rows.map((t) => t.batch), reserve, count: rows.reduce((a, t) => a + info[t.batch].count, 0) };
}
// Girls rule (page 1, Seating rules): a time is late when any of its shifts starts at or after the cut-off
const lateTimes = (r, rule) => new Set(rule && rule.on === true ? r.times.map((t, i) => (shiftsOfTime(r, t).some((x) => mins(x.start) >= mins(rule.after || '17:30')) ? i : -1)).filter((i) => i >= 0) : []);
function rptSlots(p, r, phases, cap, labsOn = [], ctx = null) {
  const sep = topSepOf(p, r, phases, labsOn);
  const { lists } = rptPlan(r, phases, cap, sep);
  const late = ctx ? lateTimes(r, ctx.rule) : new Set();
  const sw = late.size && late.size < r.times.length ? girlSwap({ lists, late, studentsOf: ctx.studentsOf, donor: r.donor || '' }) : null;
  const moved = sw && sw.girls > 0;
  if (moved) lists.forEach((L, i) => { L.batches = Object.keys(sw.at[i]).filter((b) => sw.at[i][b].length); L.rolls = Object.fromEntries(L.batches.map((b) => [b, sw.at[i][b].map((s) => s.roll)])); L.parts = {}; });
  // empty seats filled from the next time (operator, 17 Dec 2026): r.moves = [{ to, rolls }]: these students move from
  // time to + 1 to time to. A roll no longer at time to + 1 (plan changed) is skipped.
  if (ctx && (r.moves || []).length) {
    const rollsOf = (L, b) => (L.rolls && L.rolls[b] ? L.rolls[b] : (() => { const all = ctx.studentsOf(b).map((x) => x.roll), pt = L.parts && L.parts[b]; return pt ? all.slice(pt[0], pt[1]) : all; })());
    lists.forEach((L) => { if (L) { L.rolls = Object.fromEntries(L.batches.map((b) => [b, rollsOf(L, b)])); L.parts = {}; } });
    for (const mv of r.moves) {
      const A = lists[mv.to], B = lists[mv.to + 1];
      if (!A || !B) continue;
      const want = new Set(mv.rolls);
      for (const b of Object.keys(B.rolls)) {
        const go = B.rolls[b].filter((x) => want.has(x));
        if (!go.length) continue;
        B.rolls[b] = B.rolls[b].filter((x) => !want.has(x));
        A.rolls[b] = [...(A.rolls[b] || []), ...go];
      }
    }
    lists.forEach((L) => { if (L) L.batches = Object.keys(L.rolls).filter((b) => L.rolls[b].length); });
  }
  return r.times.map((t, i) => {
    const L = lists[i];
    if (!L || !L.batches.length) return null;
    const id = `${p.id}-t${i}`, old = p.slots.find((x) => x.id === id) || {};
    return { ...newSlot(t.start, t.end), ...old, labs: null, buildings: null, offLabs: [], roomsOff: [], id, name: `Time ${i + 1}`, mode: r.mode, phases: r.phases, start: t.start, end: t.end, two: !!r.two,
      s2: r.two ? (t.s2 || { start: hhmm(mins(t.end) + 120), end: hhmm(mins(t.end) + 120 + mins(t.end) - mins(t.start)) }) : (old.s2 || newSlot(t.start, t.end).s2),
      batches: L.batches, parts: L.parts, rolls: L.rolls || null, online: r.mode === 'Both' ? L.batches : [],
      swap: sw && late.has(i) ? { girls: sw.girls, left: sw.left, girlBatches: sw.girlBatches, donors: sw.donors, cand: sw.cand } : null };
  }).filter(Boolean).concat(sep ? sep.slots.map((t) => ({ ...newSlot(t.start, t.end), id: `${p.id}-top-${t.batches[0]}`, top: true, name: `Special ${t.batches.join(', ')}`, mode: t.mode, phases: r.phases,
    start: t.start, end: t.end, two: t.two, s2: t.s2 || newSlot(t.start, t.end).s2, batches: t.batches, parts: {}, rows: t.rows,
    online: t.mode === 'Both' ? t.batches : [], labs: t.labs, buildings: t.blds, offLabs: [], roomsOff: [] })) : []);
}
// pins and outs are kept by time number: removing time k drops its entry and moves the later ones up
const dropTime = (m, k) => Object.fromEntries(Object.entries(m || {}).filter(([i]) => Number(i) !== k).map(([i, v]) => [Number(i) > k ? Number(i) - 1 : Number(i), v]));

function RptCard({ part = 'setup', p, i, n, setPaper, remove, courses, phases, sumSlot, ok, start, back = null, top, setTop, labSeats: seatsAll, seatsAt = [], labsAtK = () => labsOn, adjustTime = null, setTimeCap = null, raiseTime = null, labsOn, adjustLabs, setLabCap, blds, swapCtx = null, noCourse, rooms = [], nOf = () => 0 }) {
  // lab seats of each time (one time can be changed on its own); one number when every time has the same seats
  const labSeats = seatsAt.length && seatsAt.some((x) => x !== seatsAll) ? seatsAt : seatsAll;
  const seatsK = (k) => (Array.isArray(labSeats) ? Number(labSeats[k] ?? seatsAll) : labSeats);
  const r = p.rpt || rptDefault();
  const apply = (patch, extra = {}) => { const nr = { ...r, ...patch }; const np = { ...p, ...extra, rpt: nr }; setPaper(p.id, { ...extra, rpt: nr, slots: rptSlots(np, nr, phases, labSeats, labsOn, swapCtx) }); };
  // Lab seats changed (or a new admission list): spread the batches again
  useEffect(() => {
    if (!r.phases.length || !r.mode) return;
    // the labs, buildings and rooms picked on steps 5 and 6 stay (as in rptRegen): coming Back here changes nothing
    const old = Object.fromEntries(p.slots.map((x) => [x.id, x]));
    const ns = rptSlots(p, r, phases, labSeats, labsOn, swapCtx).map((x) => (old[x.id] && !x.top ? { ...x, labs: old[x.id].labs, buildings: old[x.id].buildings, offLabs: old[x.id].offLabs || [], roomsOff: old[x.id].roomsOff || [] } : x));
    if (JSON.stringify(ns) !== JSON.stringify(p.slots)) setPaper(p.id, { slots: ns });
  }, [JSON.stringify(labSeats), phases, JSON.stringify(swapCtx && swapCtx.rule), JSON.stringify(p.top || []), JSON.stringify(p.topSep || null)]); // eslint-disable-line react-hooks/exhaustive-deps
  const mine = phases.filter((g) => p.courses.includes(g.course));
  const toggleCourse = (c) => {
    const cs = toggleIn(p.courses, c);
    const keep = r.phases.filter((k) => cs.includes(k.split('|')[0]));
    const added = cs.includes(c) ? phases.filter((g) => g.course === c).map((g) => g.key) : [];
    apply({ phases: [...keep, ...added] }, { courses: cs });
  };
  const setTime = (k, v) => apply({ times: r.times.map((t, j) => (j === k ? { ...t, ...v } : t)) });
  const addTime = () => {
    const last = r.times[r.times.length - 1];
    const st = hhmm(mins(r.two ? last.s2.end : last.end) + 30), len = mins(last.end) - mins(last.start);
    apply({ times: [...r.times, r.two ? { start: st, end: hhmm(mins(st) + len), s2: { start: hhmm(mins(st) + len + 60), end: hhmm(mins(st) + 2 * len + 60) } } : { start: st, end: hhmm(mins(st) + len) }] });
  };
  const removeTime = (k) => apply({ times: r.times.filter((_, j) => j !== k), pins: dropTime(r.pins, k), outs: dropTime(r.outs, k), capAt: dropTime(r.capAt, k), moves: [] });
  // Take a batch out of a time (it moves on to the next times), or put a whole batch at a time
  const takeOut = (k, b) => {
    const pins = r.pins || {}, outs = r.outs || {};
    if ((pins[k] || []).includes(b)) apply({ pins: { ...pins, [k]: pins[k].filter((x) => x !== b) } });
    else apply({ outs: { ...outs, [k]: [...(outs[k] || []), b] } });
  };
  // put several batches at a time in one go (a whole phase); a batch at another time moves here
  const putMany = (k, bs) => {
    const pins = Object.fromEntries(Object.entries(r.pins || {}).map(([j, v]) => [j, v.filter((x) => !bs.includes(x))]));
    const outs = r.outs || {};
    apply({ pins: { ...pins, [k]: [...(pins[k] || []), ...bs] }, outs: { ...outs, [k]: (outs[k] || []).filter((x) => !bs.includes(x)) } });
  };
  const putAt = (k, b) => {
    const pins = Object.fromEntries(Object.entries(r.pins || {}).map(([j, v]) => [j, v.filter((x) => x !== b)]));
    const outs = r.outs || {};
    apply({ pins: { ...pins, [k]: [...(pins[k] || []), b] }, outs: { ...outs, [k]: (outs[k] || []).filter((x) => x !== b) } });
  };
  const manual = Object.values(r.pins || {}).some((v) => v.length) || Object.values(r.outs || {}).some((v) => v.length);
  const toggleTop = (b) => setTop((t) => { const x = new Set(t); x.has(b) ? x.delete(b) : x.add(b); return x; });
  const info = Object.fromEntries(mine.flatMap((g) => g.batches).map((b) => [b.batch, b]));
  const anyGirls = mine.some((g) => g.batches.some((b) => b.girls > 0));
  const late = lateTimes(r, swapCtx && swapCtx.rule);
  const cutoff = swapCtx && swapCtx.rule ? swapCtx.rule.after || '17:30' : '17:30';
  const byLabs = r.mode !== 'Offline';
  const sep = r.phases.length && r.mode ? topSepOf(p, r, phases, labsOn) : null;
  const plan = r.phases.length && r.mode ? rptPlan(r, phases, labSeats, sep) : { lists: [], left: 0, leftBatches: [] };
  const kept = (k) => (sep && sep.reserve[k]) || 0;
  const sepOn = !!(p.topSep && p.topSep.on);
  const sepReady = !sepOn || !!sep;
  const partN = (s, b) => (s.rolls && s.rolls[b] ? s.rolls[b].length : s.parts && s.parts[b] ? s.parts[b][1] - s.parts[b][0] : info[b]?.count || 0);
  const count = (s) => s.batches.reduce((a, b) => a + partN(s, b), 0);
  const sel = mine.filter((g) => r.phases.includes(g.key));
  // pick mode: where each batch sits now (time index), for the tap buttons
  const placedAt = {};
  if (r.spread === 'pick') Object.entries(r.pins || {}).forEach(([j, bs]) => { if (Number(j) < r.times.length) bs.forEach((b) => { placedAt[b] = Number(j); }); });
  const picker = (k) => <PickBatches groups={sel} placedAt={placedAt} k={k} onAdd={(bs) => putMany(k, bs)} onRemove={(b) => takeOut(k, b)} />;
  return (
    <div className="card paper">
      <div className="paper-top">
        <span className="slot-n">{i + 1}</span>
        <b className="grow">{n > 1 ? `RPT test ${i + 1}` : 'RPT test'}{p.courses.length && !noCourse ? ` · ${p.courses.join(', ')}` : ''}</b>
        {part === 'mode' && back && p.done && <span className="pill good">Seating ready ✓</span>}
        {part === 'mode' ? <span className="muted small">{pl(sel.length, 'phase')}</span> : <button type="button" className="iconbtn danger" disabled={n === 1} onClick={remove} aria-label={`Remove test ${i + 1}`} title="Remove this test">{Ico.bin}</button>}
      </div>
      {part === 'setup' && !noCourse && <div className="q">
        <b className="q-l">Course</b>
        <div className="chips">{courses.map((c) => <button key={c} type="button" className={`chip-btn ${p.courses.includes(c) ? 'on' : ''}`} onClick={() => toggleCourse(c)}>{c}</button>)}</div>
      </div>}
      {part === 'setup' && p.courses.length > 0 && (
        <div className="q">
          <b className="q-l">Phases in this test</b>
          <p className="muted small">{r.phases.length} of {mine.length} phases · <button className="link" onClick={() => apply({ phases: mine.map((g) => g.key) })}>Select all</button> · <button className="link" onClick={() => apply({ phases: [] })}>Clear</button></p>
          <div className="chips">
            {mine.map((g) => (
              <button key={g.key} type="button" className={`chip-btn ${r.phases.includes(g.key) ? 'on' : ''}`} title={g.batches.map((b) => b.batch).join(', ')} onClick={() => apply({ phases: toggleIn(r.phases, g.key) })}>
                {p.courses.length > 1 ? `${g.course} · ` : ''}{g.phase} <small>{g.count}</small>
              </button>
            ))}
          </div>
        </div>
      )}
      {part === 'mode' && r.phases.length > 0 && <TopSep p={p} r={r} setPaper={setPaper} sel={sel} info={info} labs={labsOn} blds={blds} rooms={rooms} sep={sep} cutoff={late.size ? cutoff : ''} />}
      {part === 'mode' && r.phases.length > 0 && (
        <div className="q">
          <b className="q-l">Online or offline?{sepOn ? ' (all other students)' : ''}</b>
          <div className="seg" role="group" aria-label="Online or offline">
            {[['Online', 'Online'], ['Offline', 'Offline'], ['Both', 'Both (labs first, the rest offline)']].map(([m, l]) => (
              <button key={m} className={r.mode === m ? 'on' : ''} onClick={() => apply({ mode: m })}>{l}</button>
            ))}
          </div>
        </div>
      )}
      {part === 'mode' && r.phases.length > 0 && r.mode && (
        <div className="q">
          <b className="q-l">How to put the batches at the times?</b>
          <div className="seg" role="group" aria-label="How to put the batches at the times">
            <button className={r.spread === 'auto' ? 'on' : ''} onClick={() => apply({ spread: 'auto', seed: r.seed || 1 + Math.floor(Math.random() * 1e9), pins: {}, outs: {}, moves: [] })}>At random</button>
            <button className={r.spread === 'pick' ? 'on' : ''} onClick={() => { const had = Object.keys(r.counts || {}).filter((k) => (r.counts || {})[k] != null); apply({ spread: 'pick', counts: {}, pins: {}, outs: {}, moves: [] }); if (raiseTime) had.forEach((k) => raiseTime(Number(k), 0)); }}>I'll pick the time for each batch</button>
          </div>
          <p className="muted small">{r.spread === 'auto' ? <>Batches go to the times in a random order. Type how many students you want at a time, or leave it empty to fill its lab seats. <button className="link" onClick={() => apply({ seed: 1 + Math.floor(Math.random() * 1e9), moves: [] })}>Shuffle again</button></> : r.spread === 'pick' ? 'Add each batch to a time below. Batches not added yet are listed at the end.' : 'Choose one to see the times.'}</p>
        </div>
      )}
      {part === 'mode' && r.phases.length > 0 && r.mode && r.mode !== 'Offline' && (
        <LabSeats labSeats={seatsAll} labsOn={labsOn} adjustLabs={adjustLabs} setLabCap={setLabCap} n={r.times.length} />
      )}
      {part === 'mode' && r.phases.length > 0 && r.mode && r.spread && (
        <div className="q">
          <b className="q-l">Times and shifts</b>
          <div className="seg sm" role="group" aria-label="Shifts">
            <button className={!r.two ? 'on' : ''} onClick={() => apply({ two: false, times: rptTimes(false), pins: {}, outs: {} })}>1 shift (4 times)</button>
            <button className={r.two ? 'on' : ''} onClick={() => apply({ two: true, times: rptTimes(true), pins: {}, outs: {} })}>2 shifts (same seat in both)</button>
          </div>
          {r.spread === 'auto' && r.mode !== 'Offline' && <p className="muted small">Each time is filled up to the lab seats (or the number you type); the rest go to the next time.</p>}
          {late.size > 0 && !anyGirls && <p className="small bad">Girls rule cannot work: no girls marked in the admission list (Gender column).</p>}
          {late.size > 0 && late.size === r.times.length && <p className="small bad">Girls rule: add a time that starts before {fmtTime(cutoff)}.</p>}
          {manual && <p className="small">You moved batches by hand. <button className="link" onClick={() => apply({ pins: {}, outs: {} })}>Undo my changes</button></p>}
          {r.times.map((t, k) => {
            const s = p.slots.find((x) => x.id === `${p.id}-t${k}`);
            const over = byLabs && s ? count(s) + kept(k) - seatsK(k) : 0;
            const here = new Set(s ? s.batches.filter((b) => !(s.parts && s.parts[b])) : []);
            // one seat line per time; the two seat tiles only when seats run short
            const sb = s ? (() => { const x = sumSlot(p, s); return seatSummary({ online: x.online, offline: x.offline - x.overflow, labSeats: seatsK(k) - kept(k), roomSeats: x.offlineSeats }); })() : null;
            const handMade = ((r.pins || {})[k] || []).length > 0 || ((r.outs || {})[k] || []).length > 0;
            const canStar = r.mode !== 'Offline' && !sepOn;
            return (
              <div className="rpt-time" key={k}>
                <TimeRow label={r.two ? `Time ${k + 1} · shift 1` : `Time ${k + 1}`} value={t} onChange={(v) => setTime(k, v)} onRemove={r.times.length > 1 ? () => removeTime(k) : null} />
                {r.two && <TimeRow label="Shift 2" value={t.s2} onChange={(v) => setTime(k, { s2: v })} />}
                {r.spread === 'auto' && (
                  <label className="small countrow">Students at this time{' '}
                    <input className="cap sm" type="number" min="0" placeholder={byLabs ? String(seatsK(k) - kept(k)) : 'any'} value={(r.counts || {})[k] ?? ''} aria-label={`Students at time ${k + 1}`}
                      onChange={(e) => { const v = e.target.value === '' ? null : Math.max(0, Number(e.target.value) || 0); apply({ counts: { ...(r.counts || {}), [k]: v }, moves: [] }); if (byLabs && raiseTime) raiseTime(k, v == null ? 0 : v + kept(k)); }} />
                    {byLabs && (r.counts || {})[k] != null && seatsK(k) !== seatsAll && <span className="muted"> · lab seats raised to {seatsK(k)} for this time</span>}
                  </label>
                )}
                {s ? (
                  <>
                    <p className="rpt-batches"><b>{pl(count(s), 'student')}</b>{byLabs ? ` of ${seatsK(k) - kept(k)} lab seats${seatsK(k) !== seatsAll ? ' (changed for this time)' : ''}${kept(k) ? ` (${kept(k)} blocked for special batches)` : ''}` : ''}{r.mode !== 'Online' ? ` · ${sb.offlineSeats.toLocaleString('en-IN')} classroom seats${r.mode === 'Both' ? ' for the rest' : ''}` : ''}{late.has(k) ? ' · no girls' : s.batches.some((b) => info[b]?.girls > 0) ? ' · has girls' : ''}</p>
                    {s.swap && s.swap.girls > 0 && <GirlsMoved sw={s.swap} cutoff={cutoff} donor={r.donor || ''} pick={(b) => apply({ donor: b })} />}
                    {s.swap && s.swap.left > 0 && <p className="small bad">{pl(s.swap.left, 'girl')} still at this time: add an earlier time or move a batch.</p>}
                    {over > 0 && <p className="small bad">{pl(over, 'student')} more than the lab seats (batches added by hand). Add lab seats, or take a batch out.</p>}
                    {(sb.onlineShort > 0 || sb.offlineShort > 0) && <SeatBoard s={sb} mode={r.mode} />}
                    <details className="fold inner batchfold" open={r.spread === 'pick' || handMade || s.batches.some((b) => top.has(b))}>
                      <summary className="small">Batches at this time ({s.batches.length}) <span className="muted">· {canStar ? 'tap to mark ★ special or take out' : 'take out or add'}</span></summary>
                      <div className="chips">
                        {s.batches.map((b) => {
                          const pt = s.parts && s.parts[b];
                          const label = <>{top.has(b) ? '★ ' : ''}{b}{pt ? ` · ${pt[0] + 1} to ${pt[1]}` : s.rolls && s.rolls[b] && s.rolls[b].length !== info[b]?.count ? ' · part' : ''} <small>{partN(s, b)}</small></>;
                          return (
                            <span key={b} className="chip-pair">
                              {canStar
                                ? <button type="button" className={`chip-btn ${top.has(b) ? 'on' : ''}`} title={top.has(b) ? 'Special batch: lab seats first' : 'Tap to make it a special batch'} onClick={() => toggleTop(b)}>{label}</button>
                                : <span className="chip-btn">{label}</span>}
                              <button type="button" className="chip-x" onClick={() => takeOut(k, b)} aria-label={`Take ${b} out of time ${k + 1}`} title="Take out of this time: its students go to the next time">×</button>
                            </span>
                          );
                        })}
                      </div>
                      {r.spread === 'pick' ? picker(k) : <AddBatch groups={sel} skip={here} onAdd={(b) => putAt(k, b)} label={`Time ${k + 1}`} />}
                    </details>
                    {byLabs && adjustTime && <details className="fold inner"><summary className="small">Change lab seats for time {k + 1} only{seatsK(k) !== seatsAll ? ` · ${seatsK(k)} seats now` : ''}</summary><LabCapTool labs={labsAtK(k)} adjust={(how, v, keys) => adjustTime(k, how, v, keys)} setOne={(key, v) => setTimeCap(k, key, v)} title={null} /></details>}
                  </>
                ) : (
                  <>
                    <p className="muted small">{r.spread === 'pick' ? 'No batches here yet: tap batches below to put them at this time.' : 'No other batches at this time.'}</p>
                    {r.spread === 'pick' ? picker(k) : <AddBatch groups={sel} skip={here} onAdd={(b) => putAt(k, b)} label={`Time ${k + 1}`} />}
                  </>
                )}
                {sep && sep.slots.filter((t) => t.over.includes(k)).map((t) => <p key={t.batches.join()} className="small topnote">★ {t.batches.join(', ')} sit{t.batches.length === 1 ? 's' : ''} at {t.start} to {t.end}{t.two && t.s2 ? ` and ${t.s2.start} to ${t.s2.end}` : ''} in {[...t.labs.map((x) => x.replace('|', ' · ')), ...t.blds].join(', ')}: {shiftKey(shiftsOfTime(r, r.times[k])) !== shiftKey(rowShifts(t)) ? 'closed to this time (less than 30 minutes between the papers)' : t.rows.every((x) => x.share) ? 'their empty seats are used by this time' : t.rows.some((x) => x.share) ? 'partly kept for them' : 'kept for them only, this time uses the other labs and rooms'}.</p>)}
              </div>
            );
          })}
          {plan.left > 0 && (
            <div className="small bad leftover">
              <p>{r.spread === 'pick' ? `${pl(plan.leftBatches.length, 'batch')} not at a time yet (${pl(plan.left, 'student')}): add each to a time above.` : `${pl(plan.left, 'student')} have no time: add a time, lab seats or more students at a time.`}</p>
              <details open={r.spread === 'pick'}><summary>Which batches</summary><p>{plan.leftBatches.map((x) => `${x.batch} (${x.n})`).join(', ')}</p></details>
            </div>
          )}
          <button type="button" className="addslot sm" onClick={addTime}>{Ico.plus}Add another time</button>
        </div>
      )}
      {part === 'mode' && top.size > 0 && !sepOn && <SpecialSeats p={p} setPaper={setPaper} labs={labsOn} blds={blds} rooms={rooms} nOf={nOf} />}
      {part === 'mode' && !back && ok && plan.left === 0 && !sepReady && <p className="small bad">Finish the special batches questions at the top (or answer No) before creating the seating.</p>}
      {part === 'mode' && !back && ok && r.spread && plan.left === 0 && sepReady && (
        <div className="paper-cta">
          {p.done && <span className="pill">Seating ready ✓</span>}
          <button className="btn cta" onClick={start}>{Ico.spark}Continue to Online seating</button>
        </div>
      )}
      {/* one test: Continue in the bottom bar, with the reason when it cannot go on yet */}
      {part === 'mode' && back && <Nav back={back} next={start} nextOk={ok && !!r.spread && plan.left === 0 && sepReady}
        hint={!r.mode ? 'Pick online or offline' : !r.spread ? 'Choose At random or I\'ll pick' : plan.left > 0 ? 'Some students have no time yet' : !sepReady ? 'Finish the special batches questions at the top (or answer No)' : !ok ? 'Check each time: it needs a start and an end' : ''} />}
    </div>
  );
}

// RPT, asked at the top: seat the special batches separately? Yes: pick the special batches, then answer for each batch
// on its own: online or offline, 1 or 2 shifts, its time, its labs (or buildings), and whether other batches may use
// the seats it leaves empty there.
function TopSep({ p, r, setPaper, sel, info, labs, blds, rooms = [], sep, cutoff }) {
  const t = p.topSep || {};
  const rows = t.rows || {};
  const set = (v) => setPaper(p.id, { topSep: { ...t, ...v } });
  const top = (p.top || []).filter((b) => info[b]);
  const setRow = (b, v) => set({ rows: { ...rows, [b]: { ...(rows[b] || {}), ...v } } });
  const togB = (b) => setPaper(p.id, { top: top.includes(b) ? top.filter((x) => x !== b) : [...top, b] });
  const n = top.reduce((a, b) => a + (info[b]?.count || 0), 0);
  // seats used by the batches above at a clashing time: a lab kept only for another batch at another seating is closed
  const capL = Object.fromEntries(labs.map((l) => [roomKey(l), Number(l.capacity) || 0]));
  const capB = Object.fromEntries(blds.map((b) => [b, rooms.filter((x) => x.building === b).reduce((a, x) => a + (Number(x.capacity) || 0), 0)]));
  const sameSeating = (a, b) => a.mode === b.mode && a.start === b.start && a.end === b.end && !!a.two === !!b.two && (!a.two || (a.s2 && b.s2 && a.s2.start === b.s2.start && a.s2.end === b.s2.end));
  const clashes = (a, b) => a.start && b.start && rowShifts(a).some((x) => rowShifts(b).some((y) => clash(x, y)));
  // answered batches fold to one line (Edit / Done); the time typed by hand shows when it is not one of the test times
  const rowDone = (b) => topRowMissing({ ...(rows[b] || {}), two: t.two, start: t.start, end: t.end, s2: t.s2 }).filter((m) => !/time/.test(m)).length === 0;
  const folds = useFolds(top, rowDone);
  const [otherTime, setOtherTime] = useState(false);
  const onChip = r.times.some((tm) => t.start === tm.start && t.end === tm.end);
  return (
    <div className="q topsep">
      <b className="q-l">★ Seat special batches separately?</b>
      <div className="seg sm" role="group" aria-label="Separate seating for special batches">
        <button className={t.on === true ? 'on' : ''} onClick={() => set({ on: true })}>Yes, separate seating</button>
        <button className={t.on !== true ? 'on' : ''} onClick={() => set({ on: false })}>No</button>
      </div>
      {t.on === true && <>
        <b className="q-l">Special batches{top.length ? ` · ${pl(top.length, 'batch')} · ${pl(n, 'student')}` : ''}</b>
        {sel.map((g) => (
          <div className="chips" key={g.key}><span className="small muted">{g.phase}</span>
            {g.batches.map((b) => <button key={b.batch} type="button" className={`chip-btn ${top.includes(b.batch) ? 'on' : ''}`} onClick={() => togB(b.batch)}>{top.includes(b.batch) ? '★ ' : ''}{b.batch} <small>{b.count}</small></button>)}
          </div>
        ))}
        {top.length > 0 && (() => {
          const len = t.start && t.end ? mins(t.end) - mins(t.start) : 180;
          const s2For = (end) => ({ start: hhmm(mins(end) + 60), end: hhmm(mins(end) + 60 + len) });
          const pickTime = (tm) => set({ start: tm.start, end: tm.end, ...(t.two ? { s2: r.two && tm.s2 ? tm.s2 : s2For(tm.end) } : {}) });
          const late = t.start && cutoff && top.some((b) => (info[b]?.girls || 0) > 0) && [t.start, ...(t.two && t.s2 ? [t.s2.start] : [])].some((v) => mins(v) >= mins(cutoff));
          const over = t.start && t.end ? r.times.map((tm, k) => (shiftsOfTime(r, tm).some((a) => rowShifts(t).some((c) => clash(a, c))) ? k : -1)).filter((k) => k >= 0) : [];
          return (
            <div className="topsep-time">
              <div className="inline-q"><span className="small muted">Shifts</span>
                <div className="seg sm" role="group" aria-label="Special batches shifts">
                  <button className={!t.two ? 'on' : ''} onClick={() => set({ two: false })}>1 shift</button>
                  <button className={t.two ? 'on' : ''} onClick={() => set({ two: true, s2: t.s2 || (t.end ? s2For(t.end) : null) })}>2 shifts (same seat)</button>
                </div>
              </div>
              <div className="inline-q"><span className="small muted">Time for all special batches</span>
                <div className="chips">{r.times.map((tm, k) => <button key={k} type="button" className={`chip-btn sm ${t.start === tm.start && t.end === tm.end ? 'on' : ''}`} onClick={() => pickTime(tm)}>Time {k + 1} · {tm.start}–{tm.end}</button>)}
                  {!(otherTime || t.two || (t.start && !onChip)) && <button type="button" className="link small" onClick={() => setOtherTime(true)}>Other time</button>}</div>
              </div>
              {(otherTime || t.two || (t.start && !onChip)) && <>
                <TimeRow label={t.two ? 'Shift 1' : 'Time'} value={{ start: t.start || '', end: t.end || '' }} onChange={(v) => set(v)} />
                {t.two && <TimeRow label="Shift 2" value={t.s2 || { start: '', end: '' }} onChange={(v) => set({ s2: { ...(t.s2 || {}), ...v } })} />}
              </>}
              {late && <p className="small bad">A special batch has girls and this time starts at or after {fmtTime(cutoff)} (girls rule). Pick an earlier time.</p>}
              {over.length > 0 && <p className="small muted">Overlaps {over.map((k) => `Time ${k + 1}`).join(' and ')}: labs kept "only for" a batch are closed to the other batches then.</p>}
            </div>
          );
        })()}
        {top.length > 0 && <span className="small muted">Where each special batch sits</span>}
        {top.map((b, i) => {
          const x = { ...(rows[b] || {}), two: t.two, start: t.start, end: t.end, s2: t.s2 };
          const cnt = info[b]?.count || 0;
          const prev = i > 0 ? rows[top[i - 1]] : null;
          // free seats left by the batches above that sit at a clashing time
          const freeL = { ...capL }, freeB = { ...capB }, closed = new Set();
          top.slice(0, i).forEach((ob) => {
            const o = { ...(rows[ob] || {}), two: t.two, start: t.start, end: t.end, s2: t.s2 };
            if (!o.mode || !clashes(o, x)) return;
            let need = info[ob]?.count || 0;
            for (const k of o.mode === 'Offline' ? [] : o.labs || []) { const u = Math.min(freeL[k] || 0, need); freeL[k] -= u; need -= u; if (o.share === false) closed.add(k); }
            for (const k of o.mode === 'Online' ? [] : o.blds || []) { const u = Math.min(freeB[k] || 0, need); freeB[k] -= u; need -= u; if (o.share === false) closed.add(`B:${k}`); }
          });
          const xl = x.labs || [], xb = x.blds || [];
          const seats = xl.reduce((a, k) => a + Math.max(0, freeL[k] || 0), 0) + (x.mode === 'Online' ? 0 : xb.reduce((a, k) => a + Math.max(0, freeB[k] || 0), 0));
          const miss = topRowMissing(x).filter((m) => !/time/.test(m));
          const chip = (k, label, on, free, cap, field) => {
            const shut = !on && (closed.has(field === 'labs' ? k : `B:${k}`) || free <= 0);
            return <button key={k} type="button" disabled={shut} title={shut ? 'Kept for another special batch at this time, or full' : ''} className={`chip-btn ${on ? 'on' : ''}`}
              onClick={() => { const l = x[field] || []; setRow(b, { [field]: l.includes(k) ? l.filter((y) => y !== k) : [...l, k] }); }}>{label} <small>{free < cap ? `${Math.max(0, free)} of ${cap} free` : `${cap} seats`}</small></button>;
          };
          if (folds.folded(b)) return <SpecFolded key={b} b={b} mode={x.mode} where={[...(x.mode === 'Offline' ? [] : xl.map((k) => k.replace('|', ' · '))), ...(x.mode === 'Online' ? [] : xb)]} share={x.share} seats={seats} cnt={cnt} edit={() => folds.open(b)} />;
          return (
            <div className="spec-group" key={b}>
              <div className="spec-head"><b>★ {b}</b><span className="muted small">{pl(cnt, 'student')}{info[b]?.girls ? ` · ${info[b].girls} girls` : ''}</span><span className="grow" />
                {!miss.length && <button type="button" className="link small" onClick={() => folds.close(b)}>Done</button>}
                <div className="seg sm" role="group" aria-label={`${b} online or offline`}>
                  {[['Online', 'Online'], ['Offline', 'Offline'], ['Both', 'Both']].map(([m, l]) => <button key={m} className={x.mode === m ? 'on' : ''} onClick={() => setRow(b, { mode: m })}>{l}</button>)}
                </div>
                {prev && prev.mode && !x.mode && <button type="button" className="link small" onClick={() => setRow(b, { mode: prev.mode, share: prev.share })}>Same as {top[i - 1]}</button>}
              </div>
              {x.mode && <>
                <span className="small muted">{x.mode === 'Offline' ? 'Buildings' : x.mode === 'Both' ? 'Labs, then buildings for the rest' : 'Labs'} where {b} sits</span>
                {x.mode !== 'Offline' && <div className="chips"><span className="small muted">Labs</span>{labs.map((l) => { const k = roomKey(l); return chip(k, `${l.building} · ${l.room}`, xl.includes(k), freeL[k], capL[k], 'labs'); })}</div>}
                {x.mode !== 'Online' && <div className="chips"><span className="small muted">Buildings</span>{blds.map((k) => chip(k, k, xb.includes(k), freeB[k], capB[k], 'blds'))}</div>}
                <span className="small muted">Other batches in {xl.length + xb.length > 1 ? 'these labs and rooms' : 'this lab or room'} at that time?</span>
                <div className="seg sm" role="group" aria-label={`Others in the seats of ${b}`}>
                  <button className={x.share === false ? 'on' : ''} onClick={() => setRow(b, { share: false })}>Only this batch</button>
                  <button className={x.share === true ? 'on' : ''} onClick={() => setRow(b, { share: true })}>Share empty seats</button>
                </div>
                {xl.length + xb.length > 0 && <p className={`small ${seats < cnt ? 'bad' : 'good'}`}>{seats} seats picked for {pl(cnt, 'student')}{seats < cnt ? `: ${cnt - seats} more needed${x.mode === 'Online' ? ' (or they sit offline in buildings picked automatically)' : ''}` : ` · ${seats - cnt} empty${x.share ? ' (others can use them)' : ' (kept empty)'}`}.</p>}
              </>}
              {miss.length > 0 && <p className="small bad">Still to answer for {b}: {miss.join(', ')}.</p>}
            </div>
          );
        })}
        {!top.length && <p className="small bad">Pick the special batches.</p>}
        {top.length > 0 && topRowMissing({ mode: 'x', labs: [1], blds: [1], share: 1, two: t.two, start: t.start, end: t.end, s2: t.s2 }).length > 0 && <p className="small bad">Still to answer: the time.</p>}
      </>}
    </div>
  );
}

// Late time (girls rule): which girls moved to the earlier times, and which boys' batch came here in their place.
// The operator can pick the batch whose boys move first.
function GirlsMoved({ sw, cutoff, donor, pick }) {
  return (
    <div className="small girlsmoved">
      <p><b>Girls rule:</b> no girls from {fmtTime(cutoff)}, so {pl(sw.girls, 'girl')} of {sw.girlBatches.join(', ')} moved to earlier times, and boys of {sw.donors.map((d) => `${d.batch} (${d.n})`).join(', then ')} moved here in their place.</p>
      {sw.cand.length > 1 && (
        <label className="field inline"><span>Boys to move here first, from batch</span>
          <select value={donor && sw.cand.some((c) => c.batch === donor) ? donor : ''} onChange={(e) => pick(e.target.value)}>
            <option value="">Automatic ({sw.cand[0].batch})</option>
            {sw.cand.map((c) => <option key={c.batch} value={c.batch}>{c.batch} · {pl(c.boys, 'boy')}</option>)}
          </select>
        </label>
      )}
    </div>
  );
}

// Put a whole batch at one time: pick the phase, then the batch
// "I'll pick" mode: every phase with its batches as buttons. Tap a batch to put it at this time (tap again to take it
// out); a batch at another time shows that time and moves here when tapped; "Add all left" puts the phase's free batches.
function PickBatches({ groups, placedAt, k, onAdd, onRemove }) {
  return (
    <div className="pickbatches">
      {groups.map((g) => {
        const free = g.batches.filter((b) => placedAt[b.batch] == null).map((b) => b.batch);
        return (
          <div className="pb-row" key={g.key}>
            <span className="pb-ph"><b>{g.phase}</b>{free.length > 0 && <button type="button" className="link small" onClick={() => onAdd(free)}>Add all left ({free.length})</button>}</span>
            <div className="chips">
              {g.batches.map((b) => {
                const at = placedAt[b.batch], here = at === k;
                return (
                  <button key={b.batch} type="button" className={`chip-btn sm ${here ? 'on' : at != null ? 'elsewhere' : ''}`} aria-pressed={here}
                    title={here ? 'At this time: tap to take it out' : at != null ? `At Time ${at + 1}: tap to move it here` : 'Tap to put it at this time'}
                    onClick={() => (here ? onRemove(b.batch) : onAdd([b.batch]))}>
                    {b.batch} <small>{b.count}{at != null && !here ? ` · T${at + 1}` : ''}</small>
                  </button>
                );
              })}
            </div>
          </div>
        );
      })}
    </div>
  );
}

function AddBatch({ groups, skip, onAdd, label }) {
  const [g, setG] = useState('');
  const [b, setB] = useState('');
  const cur = groups.find((x) => x.key === g) || groups[0];
  if (!cur) return null;
  const list = cur.batches.filter((x) => !skip.has(x.batch));
  return (
    <div className="addbatch small">
      <span className="muted">Add a batch to {label}:</span>
      <select value={cur.key} onChange={(e) => { setG(e.target.value); setB(''); }} aria-label={`Phase for ${label}`}>{groups.map((x) => <option key={x.key} value={x.key}>{x.phase}</option>)}</select>
      <select value={b} onChange={(e) => setB(e.target.value)} aria-label={`Batch for ${label}`}>
        <option value="">Batch…</option>
        {list.map((x) => <option key={x.batch} value={x.batch}>{x.batch} ({x.count})</option>)}
      </select>
      <button type="button" className="btn ghost sm" disabled={!b} onClick={() => { onAdd(b); setB(''); }}>Add</button>
    </div>
  );
}

// Lab seats for an RPT test: the total at one time, and a way to raise (or lower) them in the labs the operator picks
function LabSeats({ labSeats, labsOn, adjustLabs, setLabCap, n = 1 }) {
  const base = labsOn.reduce((a, l) => a + Number(l.base ?? l.capacity), 0);
  return (
    <div className="q">
      <b className="q-l">Lab seats</b>
      <p className="small"><b>{labSeats} lab seats</b> at one time in {pl(labsOn.length, 'lab')}{labSeats !== base ? ` (normally ${base}; changed for this test only)` : ''}.</p>
      {!labsOn.length && <p className="small bad">No labs in the room list: upload it on step 1.</p>}
      {labsOn.length > 0 && (
        <details className="fold inner">
          <summary className="small">{n > 1 ? `Change lab seats for all ${n} times` : 'Change lab seats'}</summary>
          {n > 1 && <p className="muted small">This replaces the one-time changes of the labs you change.</p>}
          <LabCapTool labs={labsOn} adjust={adjustLabs} setOne={setLabCap} title={null} />
        </details>
      )}
    </div>
  );
}

// Change lab capacity for this test: pick one or more labs, then add a number of seats to each, or a % of its normal seats
// (the same way as for buildings). Each lab can also be typed by hand.
function LabCapTool({ labs, adjust, setOne, title = 'Change lab capacity for this test' }) {
  const [sel, setSel] = useState([]);
  const [pct, setPct] = useState('');
  const [num, setNum] = useState('');
  if (!labs.length) return null;
  const keys = labs.map(roomKey);
  const pick = sel.filter((k) => keys.includes(k));
  const list = labs.filter((l) => pick.includes(roomKey(l)));
  const seats = list.reduce((a, l) => a + Number(l.capacity), 0);
  const base = list.reduce((a, l) => a + Number(l.base ?? l.capacity), 0);
  const tog = (k) => setSel((x) => (x.includes(k) ? x.filter((y) => y !== k) : [...x, k]));
  return (
    <div className="captool multi">
      {title && <b className="small">{title}</b>}
      <div className="chips">
        {labs.map((l) => { const k = roomKey(l), ch = Number(l.base ?? l.capacity) !== Number(l.capacity); return <button key={k} type="button" className={`chip-btn sm ${pick.includes(k) ? 'on' : ''}`} onClick={() => tog(k)}>{l.building} · {l.room} <small>{l.capacity}{ch ? ` (was ${l.base})` : ''}</small></button>; })}
        <button type="button" className="link small" onClick={() => setSel(pick.length === keys.length ? [] : keys)}>{pick.length === keys.length ? 'Clear' : 'Select all'}</button>
      </div>
      {pick.length > 0 ? <span className="muted small">{pl(pick.length, 'lab')} picked: {seats} seats{seats !== base ? ` (normally ${base})` : ''}</span> : <span className="muted small">Pick the labs whose seats change.</span>}
      <div className="row">
        <label className="small">increase by <input className="cap sm" type="number" placeholder="10" value={pct} onChange={(e) => setPct(e.target.value)} aria-label="Percent to add to the normal seats of the picked labs" /> %</label>
        <button className="btn ghost sm" disabled={pct === '' || !pick.length} onClick={() => { adjust('pct', Number(pct), pick); setPct(''); }}>Apply %</button>
        <label className="small">or add <input className="cap sm" type="number" placeholder="5" value={num} onChange={(e) => setNum(e.target.value)} aria-label="Seats to add to every picked lab (minus to remove)" /> seats to each lab</label>
        <button className="btn ghost sm" disabled={num === '' || !pick.length} onClick={() => { adjust('num', Number(num), pick); setNum(''); }}>Add seats</button>
        {pick.length > 0 && seats !== base && <button className="link small" onClick={() => adjust('reset', 0, pick)}>Reset</button>}
      </div>
      <details className="fold inner">
        <summary>Type the seats of one lab <span className="muted">· {pl(labs.length, 'lab')}</span></summary>
        <div className="lab-list">
          {labs.map((l) => (
            <label key={roomKey(l)} className="lab-row on">
              <span className="lab-name">{l.building} · {l.room}</span>
              <input className="cap sm" type="number" min="0" value={l.capacity} onChange={(e) => setOne(roomKey(l), e.target.value)} aria-label={`Seats in ${l.building} ${l.room}`} />
              {Number(l.base ?? l.capacity) !== Number(l.capacity) && <span className="muted small">normally {l.base}</span>}
            </label>
          ))}
        </div>
      </details>
    </div>
  );
}

function PaperCard({ part = 'setup', p, i, n, setPaper, setSlot, remove, courses, phases, ownerOf, slotOf, phaseBatches, studentsByBatch, studentMode, setStudentMode, top, setTop, sumSlot, ok, specMiss = [], start, back = null, fold = null, labs, blds, noCourse, rooms = [], nOf = () => 0 }) {
  // answered papers fold to one line; the paper being edited stays open until Done
  const paperDone = (id) => { const s = p.slots.find((x) => x.id === id); return !!s && !!(slotOk(s) && s.phases.length && s.batches.length); };
  const folds = useFolds(p.slots.map((s) => s.id), paperDone);
  const nStu = (s) => s.batches.reduce((a, b) => a + ((studentsByBatch[b] || []).length), 0);
  const toggleCourse = (c) => {
    const cs = toggleIn(p.courses, c);
    setPaper(p.id, { courses: cs, slots: p.slots.map((s) => ({ ...s, ...keepBatches(s, phases, s.phases.filter((k) => cs.includes(k.split('|')[0]))) })) });
  };
  const addSlot = () => {
    const last = p.slots[p.slots.length - 1];
    const lastEnd = last.two ? last.s2.end : last.end;
    const st = hhmm(mins(lastEnd) + 60);
    const ns = newSlot(st, hhmm(mins(st) + (mins(last.end) - mins(last.start))));
    setPaper(p.id, { slots: [...p.slots, ns] });
    folds.open(ns.id, true);
  };
  const title = `${n > 1 ? `Test ${i + 1}` : 'Test'}${p.courses.length && !noCourse ? ` · ${p.courses.join(', ')}` : ''}`;
  // several tests: an answered test folds to one line
  if (fold && fold.folded) {
    return (
      <div className="card paper paper-folded">
        <div className="paper-top">
          <span className="slot-n">{i + 1}</span>
          <b className="grow">{title} <span className="muted small">· {pl(p.slots.length, 'paper')} · {pl(p.slots.reduce((a, s) => a + nStu(s), 0), 'student')}</span></b>
          <button type="button" className="link small" onClick={fold.edit}>Edit</button>
        </div>
      </div>
    );
  }
  return (
    <div className="card paper">
      <div className="paper-top">
        <span className="slot-n">{i + 1}</span>
        <b className="grow">{title}</b>
        {part === 'mode' && back && p.done && <span className="pill good">Seating ready ✓</span>}
        {fold && p.courses.length > 0 && p.slots.every((s) => paperDone(s.id)) && <button type="button" className="link small" onClick={fold.done}>Done</button>}
        {part === 'mode' ? <span className="muted small">{pl(p.slots.length, 'paper')}</span> : <button type="button" className="iconbtn danger" disabled={n === 1} onClick={remove} aria-label={`Remove test ${i + 1}`} title="Remove this test">{Ico.bin}</button>}
      </div>

      {part === 'mode' && p.slots.map((s, k) => (
        <Fragment key={s.id}>
          <ModeBox p={p} s={s} k={k} setSlot={setSlot} studentsByBatch={studentsByBatch} studentMode={studentMode} setStudentMode={setStudentMode}
            top={new Set(s.spec || [])} setTop={(fn) => setSlot(p, s.id, { spec: [...fn(new Set(s.spec || []))] })} sum={sumSlot(p, s)} />
          {(s.spec || []).some((b) => s.batches.includes(b)) && <SpecialSeats p={p} s={s} name={(s.name || '').trim() || `Paper ${k + 1}`} setPaper={setPaper} setSlot={setSlot} labs={labs} blds={blds} rooms={rooms} nOf={nOf} />}
        </Fragment>
      ))}

      {part === 'setup' && !noCourse && <div className="q">
        <b className="q-l">Courses</b>
        <div className="chips">
          {courses.map((c) => <button key={c} type="button" className={`chip-btn ${p.courses.includes(c) ? 'on' : ''}`} onClick={() => toggleCourse(c)}>{c}</button>)}
        </div>
      </div>}

      {part === 'setup' && p.courses.length > 0 && (
        <div className="q">
          <b className="q-l">Papers</b>
          {p.slots.map((s, k) => (folds.folded(s.id) ? (
            <div className="timebox paperbox paper-sum" key={s.id}>
              <b>{(s.name || '').trim() || `Paper ${k + 1}`}</b>
              <span className="small">{slotLabel(s)} · {pl(s.phases.length, 'phase')} · {pl(s.batches.length, 'batch')} · {pl(nStu(s), 'student')}</span>
              <span className="grow" />
              <button type="button" className="link small" onClick={() => folds.open(s.id, true)}>Edit</button>
            </div>
          ) : (
            <PaperBox key={s.id} p={p} s={s} k={k} setPaper={setPaper} setSlot={setSlot} phases={phases} ownerOf={ownerOf} slotOf={slotOf}
              pb={phaseBatches(s)} studentsByBatch={studentsByBatch} studentMode={studentMode} setStudentMode={setStudentMode}
              top={top} setTop={setTop} sum={sumSlot(p, s)} done={paperDone(s.id) ? () => folds.close(s.id) : null} />
          )))}
          <button type="button" className="addslot sm" onClick={addSlot}>{Ico.plus}Add another paper</button>
        </div>
      )}

      {part === 'mode' && !back && ok && (
        <div className="paper-cta">
          {p.done && <span className="pill">Seating ready ✓</span>}
          <button className="btn cta" onClick={start}>{Ico.spark}Continue to Online seating</button>
        </div>
      )}
      {part === 'mode' && !back && !ok && <p className="small bad paper-cta">{specMiss.length ? `Finish where each special batch sits: ${specMiss.join(', ')}.` : 'Pick online or offline for every paper.'}</p>}
      {/* one test: Continue in the bottom bar, with the reason when it cannot go on yet */}
      {part === 'mode' && back && <Nav back={back} next={start} nextOk={ok} hint={ok ? '' : specMiss.length ? `Finish where each special batch sits: ${specMiss.join(', ')}` : 'Pick online or offline for every paper'} />}
    </div>
  );
}

// Online / Offline step, one paper: Online, Offline or Both; with Both each batch (or single students); Top ticks
function ModeBox({ p, s, k, setSlot, studentsByBatch, studentMode, setStudentMode, top, setTop, sum }) {
  const [open, setOpen] = useState('');
  // the optional special ticks stay folded unless a batch of this paper is already special
  const [specOpen] = useState(() => s.batches.some((b) => top.has(b)));
  const set = (patch) => setSlot(p, s.id, patch);
  const name = (s.name || '').trim() || `Paper ${k + 1}`;
  const toggleTop = (b) => setTop((t) => { const x = new Set(t); x.has(b) ? x.delete(b) : x.add(b); return x; });
  const n = (v) => Number(v || 0).toLocaleString('en-IN');
  const short = sum.onlineShort > 0 || sum.offlineShort > 0 || sum.overflow > 0;
  return (
    <div className="timebox paperbox">
      <div className="mode-h"><b>{name}</b><span className="muted small">{slotLabel(s)} · {pl(s.batches.length, 'batch')}</span></div>
      <div className="seg" role="group" aria-label={`Online or offline for ${name}`}>
        {[['Online', 'Online'], ['Offline', 'Offline'], ['Both', 'Both online and offline']].map(([m, l]) => (
          <button key={m} className={s.mode === m ? 'on' : ''} aria-pressed={s.mode === m} onClick={() => set({ mode: m })}>{l}</button>
        ))}
      </div>
      {/* each batch online or offline: only asked with Both */}
      {s.mode === 'Both' && (
        <div className="batch-grid">
          {s.batches.map((b) => {
            const on = !(s.off || []).includes(b);
            return (
              <div key={b} className="batch on">
                <div className="batch-top"><span className="batch-name">{top.has(b) ? '★ ' : ''}{b}</span><span className="batch-count">{(studentsByBatch[b] || []).length}</span></div>
                <div className="batch-opts">
                  <div className="seg sm" role="group" aria-label={`${b} online or offline`}>{['Online', 'Offline'].map((m) => <button key={m} className={(on ? 'Online' : 'Offline') === m ? 'on' : ''} aria-pressed={(on ? 'Online' : 'Offline') === m} onClick={() => set({ off: m === 'Online' ? (s.off || []).filter((x) => x !== b) : [...new Set([...(s.off || []), b])] })}>{m}</button>)}</div>
                  <button className="link small" onClick={() => setOpen(open === b ? '' : b)}>Students</button>
                </div>
              </div>
            );
          })}
        </div>
      )}
      {open && s.mode === 'Both' && s.batches.includes(open) && (
        <StudentModes batch={open} students={studentsByBatch[open] || []} batchMode={(s.off || []).includes(open) ? 'Offline' : 'Online'}
          studentMode={studentMode} setStudentMode={setStudentMode} close={() => setOpen('')} />
      )}
      {s.mode && s.batches.length > 0 && (short ? <SeatBoard s={sum} mode={s.mode} /> : (
        <p className="small seatline">{[s.mode !== 'Offline' && `${n(sum.online)} online · ${n(sum.onlineSeats)} lab seats`, s.mode !== 'Online' && `${n(sum.offline)} offline · ${n(sum.offlineSeats)} classroom seats`].filter(Boolean).join(' · ')}</p>
      ))}
      <details className="fold inner" open={specOpen}>
        <summary className="small">Special batches (optional){s.batches.some((b) => top.has(b)) ? <span className="muted"> · {s.batches.filter((b) => top.has(b)).length} ticked</span> : null}</summary>
        <p className="muted small">Special batches are seated first, in the labs or buildings you pick for them.</p>
        <div className="chips">{s.batches.map((b) => <button key={b} type="button" className={`chip-btn ${top.has(b) ? 'on' : ''}`} aria-pressed={top.has(b)} onClick={() => toggleTop(b)}>{top.has(b) ? '★ ' : ''}{b} <small>{(studentsByBatch[b] || []).length}</small></button>)}</div>
      </details>
    </div>
  );
}

// One answered special batch, folded to a line: online or offline, where it sits, the sharing answer and the seats
function SpecFolded({ b, mode, where, share, seats, cnt, edit }) {
  return (
    <div className="spec-group spec-folded">
      <b>★ {b}</b>
      <span className="small">{mode === 'Both' ? 'Online + offline' : mode} · {where.join(', ')} · {share ? 'shares empty seats' : 'only this batch'}</span>
      <span className={`small ${seats < cnt ? 'bad' : 'good'}`}>{seats} seats for {pl(cnt, 'student')}</span>
      <span className="grow" />
      <button type="button" className="link small" onClick={edit}>Edit</button>
    </div>
  );
}

// Special batches of a paper (PRT) or of a test that does not seat them separately (RPT), the same way as the RPT
// separate seating: every special batch gets its own row with online or offline, its labs (online) or buildings
// (offline), and whether other batches may use the seats it leaves empty. A batch kept "only" closes its labs and
// buildings to the batches below it. Saved as special = [{ batches: [b], labs, blds, share }].
function SpecialSeats({ p, s = null, name = '', setPaper, setSlot, labs, blds, rooms = [], nOf = () => 0 }) {
  const marked = s ? (s.spec || []).filter((b) => s.batches.includes(b)) : p.top || [];
  const all = (s || p).special || [];
  const rowOf = (b) => all.find((g) => g.batches.includes(b)) || { batches: [b], labs: [], blds: [] };
  const save = (l) => (s ? setSlot(p, s.id, { special: l }) : setPaper(p.id, { special: l }));
  const setRow = (b, v) => save(all.some((g) => g.batches.includes(b)) ? all.map((g) => (g.batches.includes(b) ? { ...g, ...v } : g)) : [...all, { batches: [b], labs: [], blds: [], ...v }]);
  const canMode = !!s && s.mode === 'Both';
  const modeOfB = (b) => (s ? batchModeOf({ slots: [s] }, b) : groupMode(p, { batches: [b] }));
  const setMode = (b, m) => setSlot(p, s.id, { off: m === 'Online' ? (s.off || []).filter((x) => x !== b) : [...new Set([...(s.off || []), b])] });
  const capL = Object.fromEntries(labs.map((l) => [roomKey(l), Number(l.capacity) || 0]));
  const capB = Object.fromEntries(blds.map((b) => [b, rooms.filter((x) => x.building === b).reduce((a, x) => a + (Number(x.capacity) || 0), 0)]));
  // answered batches fold to one line (Edit / Done)
  const rowDone = (b) => { const x = rowOf(b), m = modeOfB(b); return x.share != null && ((m === 'Offline' ? [] : x.labs || []).length + (m === 'Online' ? [] : x.blds || []).length) > 0; };
  const folds = useFolds(marked, rowDone);
  return (
    <div className="q topsep">
      <b className="q-l">★ Where each special batch{name ? ` of ${name}` : ''} sits</b>
      {marked.map((b, i) => {
        const x = rowOf(b), mode = modeOfB(b), cnt = nOf(b);
        // free seats left by the batches above; a batch kept "only" closes its labs and buildings
        const freeL = { ...capL }, freeB = { ...capB }, closed = new Set();
        marked.slice(0, i).forEach((ob) => {
          const o = rowOf(ob), om = modeOfB(ob);
          let need = nOf(ob);
          for (const k of om === 'Offline' ? [] : o.labs || []) { const u = Math.min(Math.max(0, freeL[k] || 0), need); freeL[k] = (freeL[k] || 0) - u; need -= u; if (o.share === false) closed.add(k); }
          for (const k of om === 'Online' ? [] : o.blds || []) { const u = Math.min(Math.max(0, freeB[k] || 0), need); freeB[k] = (freeB[k] || 0) - u; need -= u; if (o.share === false) closed.add(`B:${k}`); }
        });
        const xl = mode === 'Offline' ? [] : x.labs || [], xb = mode === 'Online' ? [] : x.blds || [];
        const seats = xl.reduce((a, k) => a + Math.max(0, freeL[k] || 0), 0) + xb.reduce((a, k) => a + Math.max(0, freeB[k] || 0), 0);
        const chip = (k, label, on, free, cap, field) => {
          const shut = !on && (closed.has(field === 'labs' ? k : `B:${k}`) || free <= 0);
          return <button key={k} type="button" disabled={shut} title={shut ? 'Kept only for a special batch above, or full' : ''} className={`chip-btn ${on ? 'on' : ''}`}
            onClick={() => { const l = x[field] || []; setRow(b, { [field]: l.includes(k) ? l.filter((y) => y !== k) : [...l, k] }); }}>{label} <small>{free < cap ? `${Math.max(0, free)} of ${cap} free` : `${cap} seats`}</small></button>;
        };
        const miss = [...(xl.length + xb.length ? [] : [mode === 'Offline' ? 'buildings' : 'labs']), ...(x.share == null ? ['other batches in its seats'] : [])];
        if (folds.folded(b)) return <SpecFolded key={b} b={b} mode={mode} where={[...xl.map((k) => k.replace('|', ' · ')), ...xb]} share={x.share} seats={seats} cnt={cnt} edit={() => folds.open(b)} />;
        return (
          <div className="spec-group" key={b}>
            <div className="spec-head"><b>★ {b}</b><span className="muted small">{pl(cnt, 'student')}</span><span className="grow" />
              {!miss.length && <button type="button" className="link small" onClick={() => folds.close(b)}>Done</button>}
              {canMode
                ? <div className="seg sm" role="group" aria-label={`${b} online or offline`}>{['Online', 'Offline'].map((m) => <button key={m} className={mode === m ? 'on' : ''} onClick={() => setMode(b, m)}>{m}</button>)}</div>
                : <span className="pill">{mode === 'Both' ? 'Online + offline' : mode}</span>}
            </div>
            <span className="small muted">{mode === 'Offline' ? 'Buildings' : mode === 'Both' ? 'Labs, then buildings for the rest' : 'Labs'} where {b} sits</span>
            {mode !== 'Offline' && labs.length > 0 && <div className="chips"><span className="small muted">Labs</span>{labs.map((l) => { const k = roomKey(l); return chip(k, `${l.building} · ${l.room}`, xl.includes(k), freeL[k], capL[k], 'labs'); })}</div>}
            {mode !== 'Online' && <div className="chips"><span className="small muted">Buildings</span>{blds.map((k) => chip(k, k, xb.includes(k), freeB[k], capB[k], 'blds'))}</div>}
            <span className="small muted">Other batches in {xl.length + xb.length > 1 ? 'these labs and rooms' : 'this lab or room'} at that time?</span>
            <div className="seg sm" role="group" aria-label={`Others in the seats of ${b}`}>
              <button className={x.share === false ? 'on' : ''} onClick={() => setRow(b, { share: false })}>Only this batch</button>
              <button className={x.share === true ? 'on' : ''} onClick={() => setRow(b, { share: true })}>Share empty seats</button>
            </div>
            {xl.length + xb.length > 0 && <p className={`small ${seats < cnt ? 'bad' : 'good'}`}>{seats} seats picked for {pl(cnt, 'student')}{seats < cnt ? `: ${cnt - seats} more needed${mode === 'Online' ? ' (or they sit offline in buildings picked automatically)' : ''}` : ` · ${seats - cnt} empty${x.share ? ' (others can use them)' : x.share === false ? ' (kept empty)' : ''}`}.</p>}
            {miss.length > 0 && <p className="small bad">Still to answer for {b}: {miss.join(', ')}.</p>}
          </div>
        );
      })}
    </div>
  );
}

// One paper: name → shifts and times → online or offline → phases → batches of those phases
function PaperBox({ p, s, k, setPaper, setSlot, phases, ownerOf, slotOf, pb, studentsByBatch, studentMode, setStudentMode, top, setTop, sum, done = null }) {
  const set = (patch) => setSlot(p, s.id, patch);
  const label = `Paper ${k + 1}`;
  const free = pb.filter((b) => !slotOf[b.batch] || slotOf[b.batch].slot === s.id);
  const tickBatch = (b) => {
    const inThis = s.batches.includes(b);
    set({ batches: inThis ? s.batches.filter((x) => x !== b) : [...s.batches, b], online: inThis ? s.online.filter((x) => x !== b) : s.online });
  };
  return (
    <div className="timebox paperbox">
      <div className="timebox-h">
        <label className="field grow"><span>{label} name</span>
          <input type="text" placeholder={`${label} (e.g. PRT-3 Paper ${k + 1})`} value={s.name} onChange={(e) => set({ name: e.target.value })} /></label>
        {done && <button type="button" className="link small" onClick={done}>Done</button>}
        {p.slots.length > 1 && <button type="button" className="iconbtn danger" onClick={() => setPaper(p.id, { slots: p.slots.filter((x) => x.id !== s.id) })} aria-label={`Remove ${label}`} title="Remove this paper">{Ico.bin}</button>}
      </div>

      <div className="q">
        <b className="q-l">Shifts</b>
        <div className="seg sm" role="group" aria-label="Shifts">
          <button className={!s.two ? 'on' : ''} aria-pressed={!s.two} onClick={() => set({ two: false })}>1 shift</button>
          <button className={s.two ? 'on' : ''} aria-pressed={s.two} onClick={() => set({ two: true })}>2 shifts</button>
        </div>
        <div className="times">
          <TimeRow label={s.two ? 'Shift 1' : 'Time'} value={s} onChange={(v) => set(v)} />
          {s.two && <TimeRow label="Shift 2" value={s.s2} onChange={(v) => set({ s2: v })} />}
          {s.two && mins(s.s2.start) < mins(s.end) && <p className="muted small bad">Shift 2 must start after Shift 1 ends.</p>}
        </div>
      </div>

      {(() => {
        // A phase stays open for this paper while some of its batches are not in another paper yet: a phase with 2 of
        // its 3 batches in Paper 1 shows here with the 3rd batch free
        const elsewhere = (b) => slotOf[b.batch] && slotOf[b.batch].slot !== s.id;
        const freeIn = (g) => g.batches.filter((b) => !elsewhere(b));
        const shown = phases.filter((g) => p.courses.includes(g.course));
        return (
          <div className="q">
            <b className="q-l">Phases in {s.name.trim() || label}</b>
            <p className="muted small"><button className="link" onClick={() => set(keepBatches(s, phases, shown.filter((g) => s.phases.includes(g.key) || freeIn(g).length).map((g) => g.key)))}>Select all</button> · <button className="link" onClick={() => set(keepBatches(s, phases, []))}>Clear</button></p>
            <div className="chips">
              {shown.map((g) => {
                const left = freeIn(g), part = left.length < g.batches.length;
                const full = !left.length && !s.phases.includes(g.key);
                return (
                  <button key={g.key} type="button" className={`chip-btn ${s.phases.includes(g.key) ? 'on' : ''}`} disabled={full}
                    title={full ? 'All its batches are in another paper' : part ? `Free here: ${left.map((b) => b.batch).join(', ')}` : g.batches.map((b) => b.batch).join(', ')} onClick={() => set(keepBatches(s, phases, toggleIn(s.phases, g.key)))}>
                    {p.courses.length > 1 ? `${g.course} · ` : ''}{g.phase} <small>{part ? `${left.reduce((a, b) => a + b.count, 0)} of ${g.count}` : g.count}</small>
                  </button>
                );
              })}
            </div>
            
          </div>
        );
      })()}

      {s.phases.length > 0 && (
        <div className="q">
          <b className="q-l">Batches</b>
          <p className="muted small"><button className="link" onClick={() => set({ batches: free.map((b) => b.batch) })}>Tick all</button> · <button className="link" onClick={() => set({ batches: [], online: [] })}>Clear</button></p>
          <div className="batch-grid">
            {pb.map((b) => {
              const where = slotOf[b.batch];
              const here = s.batches.includes(b.batch);
              const elsewhere = where && where.slot !== s.id;
              return (
                <div key={b.batch} className={`batch ${here ? 'on' : ''} ${elsewhere ? 'other' : ''}`}>
                  <label className="batch-top">
                    <input type="checkbox" checked={here} onChange={() => tickBatch(b.batch)} disabled={!!elsewhere} />
                    <span className="batch-name">{b.batch}</span>
                    {elsewhere ? <span className="pill muted-pill">Other paper</span> : <span className="batch-count">{b.count}</span>}
                  </label>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {s.batches.length > 0 && <p className="small paper-count"><b>{pl(s.batches.reduce((a, b) => a + ((studentsByBatch[b] || []).length), 0), 'student')}</b> in {pl(s.batches.length, 'batch')}</p>}
    </div>
  );
}

function StudentModes({ batch, students, batchMode, studentMode, setStudentMode, close }) {
  const [q, setQ] = useState('');
  const list = students.filter((s) => !q || `${s.Roll_Number} ${s.Student_Name}`.toLowerCase().includes(q.toLowerCase()));
  const modeOf = (s) => studentMode[s.Roll_Number] || batchMode;
  const set = (s, m) => setStudentMode((o) => { const n = { ...o }; if (m === batchMode) delete n[s.Roll_Number]; else n[s.Roll_Number] = m; return n; });
  const online = students.filter((s) => modeOf(s) === 'Online').length;
  return (
    <div className="card smodes">
      <div className="smodes-head">
        <b>{batch}: {online} online · {students.length - online} offline</b>
        <input className="search" type="search" placeholder="Find a roll number or name" value={q} onChange={(e) => setQ(e.target.value)} />
        <button className="btn ghost sm" onClick={close}>Done</button>
      </div>
      <div className="smodes-list">
        {list.map((s) => (
          <div key={s.Roll_Number} className={`srow ${modeOf(s) !== batchMode ? 'changed' : ''}`}>
            <span className="srow-roll">{s.Roll_Number}</span>
            <span className="srow-name">{s.Student_Name}</span>
            <span className="muted small">{s.Gender}</span>
            <div className="seg sm">
              {['Offline', 'Online'].map((m) => <button key={m} className={modeOf(s) === m ? 'on' : ''} onClick={() => set(s, m)}>{m}</button>)}
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

// Girls of this test on a step: shown only when some girls have no seat a girl may take
function GirlsLine({ g }) {
  if (!g.left) return null; // nothing to do: every girl has a seat where girls may sit
  return <p className="small bad">♀ {g.left} girls have no allowed seat: tick a building or lab with Girls allowed.</p>;
}

function BigLine({ left, placed, empty, what, more }) {
  const n = (v) => Number(v || 0).toLocaleString('en-IN');
  return left > 0
    ? <div className="bigline bad"><b>{n(left)}</b> {what} students still need a seat. {more}</div>
    : <div className="bigline good">All {n(placed)} {what} students have a seat · <b>{n(empty)}</b> seats empty</div>;
}

// One card for the whole test (all its papers share one seating); a change applies to every paper of the test
function LabStep({ fill = null, pickBar = null, needed = true, scene = null, p, labsOn, labsAt = () => labsOn, adjustTime = null, setTimeCap = null, order, setSlot: setOne, planOf, girlsOf, topLabs: topLabsFor = () => [], adjustLabs, setLabCap, back, next, label }) {
  const setSlot = (pp, sid, patch) => setOne(pp, planOf({ id: sid }).ids || [sid], patch);
  const slots = p.slots.filter((s) => s.batches.length && planOf(s).first === s.id && planOf(s).c.online > 0);
  const groups = {};
  for (const l of labsOn) (groups[l.building] ||= []).push(l);
  const blds = Object.keys(groups).sort((a, b) => order.indexOf(a) - order.indexOf(b));
  // one question at a time: the time cards show once "Pick for me" or "I'll pick" is answered (or labs are already ticked)
  const ready = !needed || !!(p.pick || {}).labs || p.slots.some((s) => !s.top && (s.labs || []).length > 0);
  const changed = (list) => list.some((l) => Number(l.base ?? l.capacity) !== Number(l.capacity));
  return (
    <section>
      {scene}
      {pickBar}
      {!slots.length && <div className="card slotcard"><p className="muted">No students sit online in this test: nothing to pick here. Continue.</p></div>}
      {ready && adjustLabs && slots.length > 1 && (
        <details className="fold inner">
          <summary>Change lab seats for all times{changed(labsOn) ? <span className="muted"> · changed</span> : null}</summary>
          <LabCapTool labs={labsOn} adjust={adjustLabs} setOne={setLabCap} title={null} />
        </details>
      )}
      {ready && slots.map((s) => {
        const lo = labsAt(s);
        const groups = {};
        for (const l of lo) (groups[l.building] ||= []).push(l);
        const need = planOf(s).c.online;
        const mine = p.slots.filter((x) => (planOf(s).ids || []).includes(x.id)).flatMap((x) => x.labs || []);
        const topLabs = topLabsFor(s);
        const sel = new Set([...mine, ...topLabs]);
        const used = planOf(s).taken.labs;
        const free = (l) => Math.max(0, Number(l.capacity) - (used[roomKey(l)]?.filled || 0));
        const chosen = lo.filter((l) => sel.has(roomKey(l))).map((l) => ({ ...l, capacity: free(l) }));
        const prev = fillPreview(need, chosen, order);
        const fillOf = Object.fromEntries(prev.rooms.map((r) => [roomKey(r), r]));
        const empty = prev.rooms.reduce((a, r) => a + r.empty, 0);
        const toggle = (k) => setSlot(p, s.id, { labs: mine.includes(k) ? mine.filter((x) => x !== k) : [...mine, k] });
        const gi = girlsOf(s);
        if (gi) for (const l of chosen) { const k = roomKey(l), n = gi.filled['Online' + k] || 0; fillOf[k] = { filled: n, empty: Math.max(0, Number(l.capacity) - n) }; }
        return (
          <div className="card slotcard" key={s.id}>
            <h2>{planOf(s).title}</h2>
            <BigLine left={prev.left} placed={need} empty={empty} what="online" more="Select more labs, or continue and they sit offline." />
            {gi && <GirlsLine g={gi} kind="online" />}
            {fill && (() => {
              const nx = fill.next(s), mv = fill.moved(s), n = nx ? Math.min(empty, nx.n) : 0;
              if (!n && !mv) return null;
              return (
                <p className="small fillnext">
                  {n > 0 && <><button className="btn ghost sm" onClick={() => fill.go(s, n)} title={`Moves ${pl(n, 'student')} of ${nx.name} into the empty seats here, picked at random (girls only where girls may sit)`}>Fill {n} seats from {nx.name} at random</button> </>}
                  {mv > 0 && <span className="muted">{pl(mv, 'student')} moved here from the next time. <button className="link" onClick={() => fill.undo(s)}>Undo</button></span>}
                </p>
              );
            })()}
            <p className="muted small"><button className="link" onClick={() => setSlot(p, s.id, { labs: labsOn.map(roomKey) })}>Select all labs</button> · <button className="link" onClick={() => setSlot(p, s.id, { labs: [] })}>Clear</button></p>
            {adjustTime && (
              <details className="fold inner">
                <summary className="small">Change lab seats{slots.length > 1 ? ' for this time' : ''}{changed(lo) ? <span className="muted"> · changed</span> : null}</summary>
                <LabCapTool labs={lo} adjust={(how, v, keys) => adjustTime(s, how, v, keys)} setOne={(k, v) => setTimeCap(s, k, v)} title={null} />
              </details>
            )}
            {blds.map((b) => {
              const on = groups[b].filter((l) => sel.has(roomKey(l)));
              const seats = on.reduce((a, l) => a + Number(l.capacity), 0);
              const filled = on.reduce((a, l) => a + (fillOf[roomKey(l)]?.filled || 0), 0);
              return (
                <div className="lab-b" key={b}>
                  <div className="lab-bh"><b>{b}</b><span className="muted small">{on.length ? `${on.length} ticked · ${seats - filled} empty` : `${pl(groups[b].length, 'lab')}`}</span></div>
                  <div className="lab-list">
                    {groups[b].map((l) => {
                      const k = roomKey(l), f = fillOf[k];
                      const tick = sel.has(k);
                      return (
                        <label key={k} className={`lab-row ${tick ? 'on' : ''}`} title={gi && tick ? `${gi.inRoom['Online' + k] || 0} girls` : undefined}>
                          <input type="checkbox" checked={tick} disabled={topLabs.includes(k)} title={topLabs.includes(k) ? 'Kept for special batches (change it on the test)' : ''} onChange={() => toggle(k)} />
                          <span className="lab-name">{l.room}</span>
                          {tick && f ? <span className={`small ${f.empty === 0 ? 'good' : 'muted'}`}>{f.filled}/{f.filled + f.empty} filled</span> : <span className="muted small">{l.capacity} seats</span>}
                          {(l.girls === false || topLabs.includes(k)) && <span className="muted small">{[l.girls === false && 'no girls', topLabs.includes(k) && '★ special batches first'].filter(Boolean).join(' · ')}</span>}
                          {used[k] && <span className="small warnt">{used[k].filled} used by {used[k].by.join(', ')} at this time · {free(l)} free</span>}
                        </label>
                      );
                    })}
                  </div>
                </div>
              );
            })}
          </div>
        );
      })}
      <div className="ctabar">
        <div><b>Labs</b></div>
        <div className="cta-row">
          <button className="btn ghost" onClick={back}>Back</button>
          <button className="btn cta" onClick={next}>{label || 'Continue'}</button>
        </div>
      </div>
    </section>
  );
}

function RoomStep({ pickBar = null, needed = true, scene = null, p, settings, setSlot: setOne, planOf, roomsOn, labsOn = [], girlsOf, topBlds: topBldsFor = () => [], adjustCap, setRoomCap, adjustLabs, setLabCap, back, next, label }) {
  const setSlot = (pp, sid, patch) => setOne(pp, planOf({ id: sid }).ids || [sid], patch);
  const roomsIn = (b) => roomsOn.filter((r) => r.building === b);
  const buildings = settings.buildingOrder.filter((b) => roomsIn(b).length);
  const slots = p.slots.filter((s) => s.batches.length && planOf(s).first === s.id && planOf(s).offNeed > 0);
  // one question at a time: the time cards show once "Pick for me" or "I'll pick" is answered (or something is ticked)
  const ready = !needed || !!(p.pick || {}).buildings || p.slots.some((s) => !s.top && ((s.buildings || []).length > 0 || (s.offLabs || []).length > 0));
  // seats changed for this test (shown on the folded capacity tool, so a hidden change is not missed)
  const capChanged = buildings.some((b) => roomsIn(b).some((r) => r.base != null && Number(r.base) !== Number(r.capacity)));
  return (
    <section>
      {scene}
      {pickBar}
      {!slots.length && <div className="card slotcard"><p className="muted">No students sit offline in this test: nothing to pick here. Prepare the seating.</p></div>}
      {ready && slots.map((s) => {
        const pl0 = planOf(s);
        const need = pl0.offNeed;
        const used = pl0.taken.rooms;
        const usedIn = (r) => used[roomKey(r)]?.filled || 0;
        const free = (r) => Math.max(0, Number(r.capacity) - usedIn(r));
        const rooms = pl0.roomList.map((r) => ({ ...r, capacity: free(r) }));
        const prev = fillPreview(need, rooms, settings.buildingOrder);
        const fillOf = Object.fromEntries(prev.rooms.map((r) => [roomKey(r), r]));
        const empty = prev.rooms.reduce((a, r) => a + r.empty, 0);
        const mineB = p.slots.filter((x) => (planOf(s).ids || []).includes(x.id)).flatMap((x) => x.buildings || []);
        const topBlds = topBldsFor(s);
        const sel = new Set([...mineB, ...topBlds]);
        const order = settings.buildingOrder.filter((b) => sel.has(b));
        const off = new Set(s.roomsOff);
        const toggleB = (b) => setSlot(p, s.id, { buildings: mineB.includes(b) ? mineB.filter((x) => x !== b) : [...mineB, b] });
        const toggleR = (k) => setSlot(p, s.id, { roomsOff: off.has(k) ? s.roomsOff.filter((x) => x !== k) : [...s.roomsOff, k] });
        const group = p.slots.filter((x) => (planOf(s).ids || []).includes(x.id));
        const onlineLabs = new Set(group.flatMap((x) => x.labs || []));
        const offSel = new Set(group.flatMap((x) => x.offLabs || []).filter((k) => !onlineLabs.has(k)));
        const spare = labsOn.filter((l) => !onlineLabs.has(roomKey(l)));
        const toggleL = (k) => setSlot(p, s.id, { offLabs: offSel.has(k) ? [...offSel].filter((x) => x !== k) : [...offSel, k] });
        const gi = girlsOf(s);
        const gIn = (r) => (gi ? gi.inRoom['Offline' + roomKey(r)] || 0 : 0);
        // Filled = the trial seating, so rooms kept for special batches show their students
        if (gi) for (const r of rooms) { const k = roomKey(r), n = gi.filled['Offline' + k] || 0; fillOf[k] = { filled: n, empty: Math.max(0, Number(r.capacity) - n) }; }
        return (
          <div className="card slotcard" key={s.id}>
            <h2>{planOf(s).title}</h2>
            <BigLine left={prev.left} placed={need} empty={empty} what="offline" more="Tick another building, or use a lab for offline students below." />
            {gi && <GirlsLine g={gi} kind="offline" />}
            <div className="bld-chips">
              {buildings.map((b) => {
                const all = roomsIn(b);
                const seats = all.reduce((a, r) => a + Number(r.capacity), 0);
                const others = all.reduce((a, r) => a + usedIn(r), 0);
                const by = [...new Set(all.flatMap((r) => used[roomKey(r)]?.by || []))];
                const mine = sel.has(b) ? all.filter((r) => !off.has(roomKey(r))).reduce((a, r) => a + (fillOf[roomKey(r)]?.filled || 0), 0) : 0;
                const freeB = seats - others - mine;
                const notes = [settings.girlsOk[b] === false && 'Boys only', topBlds.includes(b) && '★ special first', others > 0 && `${others} used by ${by.join(', ')}`].filter(Boolean);
                return (
                  <label key={b} className={`bld-chip ${sel.has(b) ? 'on' : ''}`} title={`${b}: ${seats} seats${others ? ` · ${others} used by ${by.join(', ')}` : ''}${sel.has(b) ? ` · ${mine} filled · ♀ ${all.reduce((a, r) => a + gIn(r), 0)} girls` : ''} · ${settings.girlsOk[b] === false ? 'boys only' : 'girls allowed'}`}>
                    <input type="checkbox" checked={sel.has(b)} disabled={topBlds.includes(b)} onChange={() => toggleB(b)} />
                    <b>{sel.has(b) ? `${order.indexOf(b) + 1}. ` : ''}{b}</b>
                    <span><b className={freeB ? 'good' : 'bad'}>{freeB} free</b></span>
                    {notes.length > 0 && <span className="small girls">{notes.join(' · ')}</span>}
                  </label>
                );
              })}
            </div>
            <details className="fold inner">
              <summary className="small">Change seats for this test{capChanged ? <span className="muted"> · changed</span> : null}</summary>
              <CapacityTool buildings={buildings} roomsIn={roomsIn} inUse={(r) => !off.has(roomKey(r))} adjustCap={adjustCap} />
            </details>
            {spare.length > 0 && (
              <details className="fold inner" open={offSel.size > 0}>
                <summary>Use labs for offline ({offSel.size})</summary>
                <div className="lab-list">
                  {spare.map((l) => {
                    const k = roomKey(l), on = offSel.has(k), f = fillOf[k], u = usedIn(l);
                    return (
                      <label key={k} className={`lab-row ${on ? 'on' : ''}`}>
                        <input type="checkbox" checked={on} onChange={() => toggleL(k)} />
                        <span className="lab-name">{l.building} · {l.room}</span>
                        <span className="muted small">{l.capacity} seats{l.girls === false || settings.girlsOk[l.building] === false ? ' · no girls' : ''}{u ? ` · ${u} used by another test` : ''}</span>
                        {on && f && <span className={`small ${f.empty ? 'muted' : 'good'}`}>{f.filled} filled · {f.empty} empty</span>}
                        {on && gi && <span className="small girls">♀ {gi.inRoom['Offline' + k] || 0} girls</span>}
                      </label>
                    );
                  })}
                </div>
                {adjustLabs && (
                  <details className="fold inner">
                    <summary className="small">Change seats of these labs</summary>
                    <LabCapTool labs={spare} adjust={adjustLabs} setOne={setLabCap} title={null} />
                  </details>
                )}
              </details>
            )}
            {sel.size > 0 && (
              <details className="fold inner">
                <summary>Rooms ({rooms.length} in use)</summary>
                {order.map((b) => (
                  <div key={b} className="room-line">
                    <b>{b}</b>
                    <div className="room-chips">
                      {roomsIn(b).map((r) => {
                        const k = roomKey(r), f = fillOf[k], use = !off.has(k), u = usedIn(r);
                        return (
                          <div key={k} className={`room-chip ${use ? 'on' : ''} ${f && f.filled ? 'filled' : ''} ${u ? 'taken' : ''}`} title={u ? `${u} seats used by ${used[k].by.join(', ')}` : ''}>
                            <label><input type="checkbox" checked={use} onChange={() => toggleR(k)} /> <b>{r.room}</b></label>
                            <input className="cap sm" type="number" min="0" value={r.capacity} onChange={(e) => setRoomCap(k, e.target.value)} aria-label={`Capacity of ${b} ${r.room}`} />
                            <span>{r.base != null && r.base !== Number(r.capacity) ? `normally ${r.base} · ` : ''}{u ? `${u} used · ` : ''}{use && f ? `${f.filled} filled` : ''}{use && gIn(r) ? ` · ♀ ${gIn(r)}` : ''}</span>
                          </div>
                        );
                      })}
                    </div>
                  </div>
                ))}
              </details>
            )}
          </div>
        );
      })}
      <div className="ctabar">
        <div><b>Buildings</b></div>
        <div className="cta-row">
          <button className="btn ghost" onClick={back}>Back</button>
          <button className="btn cta" onClick={next}>{label || 'Continue'}</button>
        </div>
      </div>
    </section>
  );
}

// Building fill order, girls allowed per building, and the room and lab lists (step 1: they belong to every test)
function BuildingSettings({ settings, setSettings, facts = '', children = null }) {
  const editRoom = (kind, i, patch) => setSettings((s) => ({ ...s, [kind]: s[kind].map((r, j) => (j === i ? { ...r, ...patch } : r)) }));
  const move = (i, d) => setSettings((s) => {
    const o = s.buildingOrder.slice(); const j = i + d;
    if (j < 0 || j >= o.length) return s;
    [o[i], o[j]] = [o[j], o[i]]; return { ...s, buildingOrder: o };
  });
  const toggleGirls = (b) => setSettings((s) => ({ ...s, girlsOk: { ...s.girlsOk, [b]: s.girlsOk[b] === false } }));
  return (
    <details className="fold">
      <summary>Rooms and labs <span className="muted">· {facts}</span></summary>
      {children}
      <h2>Building fill order and girls allowed</h2>
      <ol className="order">
        {settings.buildingOrder.map((b, i) => (
          <li key={b}>
            <span className="order-n">{i + 1}</span>
            <span className="order-name">{b}</span>
            <span className="muted small">{settings.rooms.filter((r) => r.building === b && r.enabled !== false).reduce((a, r) => a + Number(r.capacity || 0), 0)} seats</span>
            <label className="far"><input type="checkbox" checked={settings.girlsOk[b] !== false} onChange={() => toggleGirls(b)} /> Girls allowed</label>
            <button className="iconbtn" onClick={() => move(i, -1)} aria-label={`Move ${b} up`} disabled={i === 0}>▲</button>
            <button className="iconbtn" onClick={() => move(i, 1)} aria-label={`Move ${b} down`} disabled={i === settings.buildingOrder.length - 1}>▼</button>
          </li>
        ))}
      </ol>
      <RoomTable title="Classrooms (offline)" kind="rooms" list={settings.rooms} edit={editRoom} use={settings.buildingOrder} />
      <RoomTable title="Computer labs (online)" kind="labs" list={settings.labs} edit={editRoom} use={settings.buildingOrder} labs />
      <button className="btn ghost danger" onClick={async () => { if (await askConfirm('Reset buildings, rooms, capacities, girls settings and groups to the built-in lists?', 'Reset', true)) setSettings(freshSettings()); }}>{Ico.bin}Reset to built-in lists</button>
    </details>
  );
}

// Change the room capacity for this test, for one or several buildings at once: by a percentage of the original
// capacity, or by a number of seats added to every room in use (the same way the percentage changes every room)
function CapacityTool({ buildings, roomsIn, inUse, adjustCap }) {
  const [sel, setSel] = useState([]);
  const [pct, setPct] = useState('');
  const [num, setNum] = useState('');
  const pick = sel.filter((b) => buildings.includes(b));
  const list = pick.flatMap((b) => roomsIn(b));
  const seats = list.reduce((a, r) => a + Number(r.capacity), 0);
  const base = list.reduce((a, r) => a + Number(r.base ?? r.capacity), 0);
  const rooms = list.filter(inUse).length;
  if (!buildings.length) return null;
  const tog = (b) => setSel((x) => (x.includes(b) ? x.filter((y) => y !== b) : [...x, b]));
  const each = (how, v) => pick.forEach((b) => adjustCap(b, how, v, roomsIn(b).filter(inUse).map(roomKey)));
  return (
    <div className="captool multi">
      <div className="chips">
        {buildings.map((b) => <button key={b} type="button" className={`chip-btn sm ${pick.includes(b) ? 'on' : ''}`} onClick={() => tog(b)}>{b}</button>)}
        <button type="button" className="link small" onClick={() => setSel(pick.length === buildings.length ? [] : buildings.slice())}>{pick.length === buildings.length ? 'Clear' : 'Select all'}</button>
      </div>
      {pick.length > 0 ? <span className="muted small">{pl(pick.length, 'building')}: {seats} seats in {pl(rooms, 'room')} in use{seats !== base ? ` (normally ${base})` : ''}</span> : <span className="muted small">Pick one or more buildings.</span>}
      <div className="row">
        <label className="small">increase by <input className="cap sm" type="number" placeholder="10" value={pct} onChange={(e) => setPct(e.target.value)} aria-label="Percent to add to normal capacity" /> %</label>
        <button className="btn ghost sm" disabled={pct === '' || !pick.length} onClick={() => { each('pct', Number(pct)); setPct(''); }}>Apply %</button>
        <label className="small">or add <input className="cap sm" type="number" placeholder="2" value={num} onChange={(e) => setNum(e.target.value)} aria-label="Seats to add to every room (minus to remove)" /> seats to every room</label>
        <button className="btn ghost sm" disabled={num === '' || !pick.length} onClick={() => { each('num', Number(num)); setNum(''); }}>Add seats</button>
        {pick.length > 0 && seats !== base && <button className="link small" onClick={() => each('reset')}>Reset</button>}
      </div>
      
    </div>
  );
}

// Seating rules (step 1): seat order, the RPT girls rule and brothers / sisters apart. Nothing is pre-selected:
// the operator answers each one before the seating can start.
function SeatRules({ settings, setSettings, students }) {
  const COL = { name: ['Student_Name', 'student name'], father: ['Father_Name', "father's name"], dob: ['DOB', 'date of birth'], contact: ['Contact_Number', 'contact number'] };
  const order = settings.seatOrder || '';
  const g = settings.girlsLate || { on: null, after: '17:30' };
  const YesNo = ({ value, set, label }) => (
    <div className="seg sm" role="group" aria-label={label}>
      <button type="button" className={value === true ? 'on' : ''} aria-pressed={value === true} onClick={() => set(true)}>Yes</button>
      <button type="button" className={value === false ? 'on' : ''} aria-pressed={value === false} onClick={() => set(false)}>No</button>
    </div>
  );
  return (
    <div className="rules">
      <div className={`rule ${order && settings.seatOrder2 ? '' : 'todo'}`}>
        <span className="rule-l">Seat order</span>
        <div className="rule-layers">
          <label className="rule-then"><span className="muted small">First rule</span>
            <select value={order} onChange={(e) => setSettings((x) => ({ ...x, seatOrder: e.target.value, seatOrder2: '' }))} aria-label="Seat order">
              <option value="" disabled>Choose a seat order…</option>
              {Object.entries(SEAT_ORDERS).map(([k, l]) => <option key={k} value={k}>{l}</option>)}
            </select>
          </label>
          {order && (
            <label className="rule-then"><span className="muted small">Then</span>
              <select value={settings.seatOrder2 || ''} onChange={(e) => setSettings((x) => ({ ...x, seatOrder2: e.target.value }))} aria-label="Second seat order">
                <option value="" disabled>Choose the second rule…</option>
                {order !== 'mixed' && <option value="mixed">Mixed batches (no two of one batch side by side)</option>}
                {order !== 'roll' && Object.entries(SEAT_ORDERS).filter(([k]) => !['mixed', 'roll', order].includes(k)).map(([k, l]) => <option key={k} value={k}>{l}{order === 'mixed' ? ' inside each batch' : ''}</option>)}
                <option value="none">No second rule</option>
              </select>
            </label>
          )}
        </div>
      </div>
      {COL[order] && students.length > 0 && (() => {
        const [k, w] = COL[order];
        const n = students.filter((x) => String(x[k] || '').trim()).length;
        return n < students.length ? <p className="small bad">{n === 0 ? `The admission list has no ${w} column (or it is empty), so seats would follow roll numbers. Add a ${k} column.` : `${students.length - n} students have no ${w}; they are seated last.`}</p> : null;
      })()}
      <div className={`rule ${g.on == null ? 'todo' : ''}`}>
        <span className="rule-l">Girls rule (RPT only): no girls from{' '}
          <input type="time" value={g.after || '17:30'} onChange={(e) => setSettings((x) => ({ ...x, girlsLate: { ...g, after: e.target.value || '17:30' } }))} aria-label="Girls rule time" /></span>
        <YesNo value={g.on} label="Girls rule" set={(v) => setSettings((x) => ({ ...x, girlsLate: { ...g, on: v } }))} />
      </div>
      <div className={`rule ${settings.apart == null ? 'todo' : ''}`}>
        <span className="rule-l">Keep brothers and sisters apart <em className="muted small rule-sub">Same father's name or contact number</em></span>
        <YesNo value={settings.apart} label="Brothers and sisters apart" set={(v) => setSettings((x) => ({ ...x, apart: v }))} />
      </div>
    </div>
  );
}

// Roll number box: keeps what the operator types (commas, spaces, new lines) and reads the roll numbers from it
function RollBox({ rolls, onChange, label }) {
  const [text, setText] = useState(rolls.join(', '));
  useEffect(() => { if (parseRolls(text).join(',') !== rolls.join(',')) setText(rolls.join(', ')); }, [rolls]); // a file was uploaded
  return <textarea rows="2" placeholder="Paste roll numbers, or upload a file" value={text} onChange={(e) => { setText(e.target.value); onChange(parseRolls(e.target.value)); }} aria-label={label} />;
}

function RollUpload({ onFile }) {
  const inp = useRef(null);
  return (
    <div className="roll-up">
      <button type="button" className="btn ghost sm" onClick={() => inp.current.click()}>{Ico.upload}Upload</button>
      <input ref={inp} hidden type="file" accept=".xlsx" onChange={(e) => { onFile(e.target.files[0]); e.target.value = ''; }} />
      <button type="button" className="tpl" onClick={() => downloadTemplate('rolls')}>{Ico.down}Template</button>
    </div>
  );
}

// Rooms (offline) and labs (online) kept for monitoring or due fee students. Nothing is picked for the operator.
// Offline shows the buildings and their classrooms, Online shows the labs. Capacity can be changed per room or lab.
// Those rooms and labs are theirs only at that time (no other student sits there).
function PinPicker({ rooms, labs, order = [], value, other = [], otherLabel = '', onChange, label, need = 0, setCap }) {
  const [kind, setKind] = useState('');
  const [b, setB] = useState('');
  const all = [...rooms, ...labs];
  const picked = value.filter((k) => all.some((r) => roomKey(r) === k));
  const seats = all.filter((r) => picked.includes(roomKey(r))).reduce((a, r) => a + Number(r.capacity || 0), 0);
  const rank = (x) => { const i = order.indexOf(x); return i < 0 ? 1e9 : i; };
  const list = kind === 'Online' ? labs : rooms;
  const blds = [...new Set(list.map((r) => r.building))].sort((x, y) => rank(x) - rank(y));
  const cur = b && blds.includes(b) ? b : blds[0];
  const nIn = (x) => list.filter((r) => r.building === x && picked.includes(roomKey(r))).length;
  const nKind = (src) => src.filter((r) => picked.includes(roomKey(r))).length;
  const short = need - seats;
  return (
    <div className="pinpick">
      <p className="muted small">Where do they sit? Pick classrooms, labs or both.</p>
      <div className="seg sm" role="group" aria-label={`${label} students: offline rooms or online labs`}>
        <button type="button" className={kind === 'Offline' ? 'on' : ''} onClick={() => { setKind('Offline'); setB(''); }}>Offline · buildings{nKind(rooms) ? ` (${nKind(rooms)})` : ''}</button>
        <button type="button" className={kind === 'Online' ? 'on' : ''} onClick={() => { setKind('Online'); setB(''); }}>Online · labs{nKind(labs) ? ` (${nKind(labs)})` : ''}</button>
      </div>
      {kind && (
        <>
          <p className="muted small">{kind === 'Offline' ? '1. Building (offline, classrooms)' : '1. Building of the lab (online)'}</p>
          <div className="chips">
            {blds.map((x) => { const n = nIn(x); return <button key={x} type="button" className={`chip-btn ${cur === x ? 'on' : ''}`} onClick={() => setB(x)}>{x}{n ? ` · ${n} picked` : ''}</button>; })}
          </div>
          {cur && (
            <>
              <p className="muted small">2. {kind === 'Offline' ? 'Rooms' : 'Labs'} in {cur} for {label.toLowerCase()} students · type a number to change the seats</p>
              <div className="room-chips">
                {list.filter((r) => r.building === cur).map((r) => {
                  const k = roomKey(r), on = picked.includes(k), theirs = other.includes(k);
                  return (
                    <div key={k} className={`room-chip ${on ? 'on filled' : ''}`} title={theirs ? `Kept for ${otherLabel} students` : ''}>
                      <label><input type="checkbox" checked={on} disabled={theirs && !on} onChange={() => onChange(on ? picked.filter((x) => x !== k) : [...picked, k])} /> <b>{r.room}</b></label>
                      <input className="cap sm" type="number" min="0" value={r.capacity} onChange={(e) => setCap(k, e.target.value)} aria-label={`Seats in ${r.building} ${r.room}`} />
                      <span>{theirs ? otherLabel : r.base != null && Number(r.base) !== Number(r.capacity) ? `normally ${r.base}` : 'seats'}</span>
                    </div>
                  );
                })}
              </div>
            </>
          )}
        </>
      )}
      {need > 0 && (short > 0
        ? <p className="small bad">{pl(need, 'student')} need a seat, {pl(seats, 'seat')} picked: pick {short} more seats (another room or lab, or raise a capacity).</p>
        : <p className="small good">{pl(need, 'student')} · {pl(seats, 'seat')} kept · enough seats.</p>)}
    </div>
  );
}

function RoomTable({ title, kind, list, edit, use, labs }) {
  const groups = {};
  list.forEach((r, i) => (groups[r.building] ||= []).push({ ...r, i }));
  return (
    <>
      <h2>{title}</h2>
      {Object.entries(groups).map(([b, rooms]) => {
        const on = rooms.filter((r) => r.enabled);
        const seats = on.reduce((a, r) => a + Number(r.capacity || 0), 0);
        return (
          <details key={b} className="bldg">
            <summary><span className="bldg-name">{b}</span><span className="muted">{on.length} of {rooms.length} {labs ? 'labs' : 'rooms'} on · {seats} seats{use.includes(b) ? '' : ' · building not used today'}</span></summary>
            <table className="rooms">
              <thead><tr><th>Use</th><th>{labs ? 'Lab' : 'Room'}</th><th>Capacity</th>{labs && <th>Girls allowed</th>}<th>Note</th></tr></thead>
              <tbody>
                {rooms.map((r) => (
                  <tr key={r.i} className={r.enabled ? '' : 'off'}>
                    <td><input type="checkbox" checked={r.enabled} onChange={(e) => edit(kind, r.i, { enabled: e.target.checked })} aria-label={`Use ${b} ${r.room}`} /></td>
                    <td>{r.room}</td>
                    <td><input className="cap" type="number" min="0" value={r.capacity} onChange={(e) => edit(kind, r.i, { capacity: Math.max(0, Number(e.target.value)) })} aria-label={`Capacity of ${b} ${r.room}`} /></td>
                    {labs && <td><input type="checkbox" checked={r.girls !== false} onChange={(e) => edit(kind, r.i, { girls: e.target.checked })} aria-label={`Girls allowed in ${b} ${r.room}`} /></td>}
                    <td className="muted">{r.note}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </details>
        );
      })}
    </>
  );
}

// Rooms of one building on the result page: students, seats, girls and special students per room
function RoomCards({ rooms, b }) {
  return (
    <div className="rcards">
      {rooms.map((r) => {
        const sp = r.occupants.filter((s) => s.Flag).length;
        const g = r.occupants.filter(isGirl).length;
        const w = (n) => `${(n / Math.max(r.capacity, 1)) * 100}%`;
        return (
          <div className="rcard" key={`${r.kind}${r.room}`} title={`${b} ${r.room}: ${r.used} students, ${g} girls${sp ? `, ${sp} special` : ''}${r.taken ? `, seats 1–${r.taken} used by an overlapping test` : ''}`}>
            <div className="rc-top"><b>{r.room}</b><span className="num"><b>{r.used}</b> / {r.capacity}</span></div>
            <div className="rc-bar"><span className="taken" style={{ '--w': w(r.taken) }} /><span className="home" style={{ '--w': w(r.used - sp) }} /><span className="moved" style={{ '--w': w(sp) }} /></div>
            <span className="rc-s">Seats {r.taken + 1}–{r.taken + r.used}{g ? ` · ${pl(g, 'girl')}` : ''}{sp ? ` · ${sp} special` : ''}</span>
          </div>
        );
      })}
    </div>
  );
}
function SeatingBlock({ x, order, look, open = true }) {
  const result = x.result, online = x.kind === 'Online';
  const byBuilding = {};
  for (const r of result.usedRooms.slice().sort((a, b) => order.indexOf(a.building) - order.indexOf(b.building))) (byBuilding[r.building] ||= []).push(r);
  const name = (x.paper.name || '').replace(/ · (Online|Offline) seating$/, '');
  return (
    <details className={`seatblock seatblock-fold ${online ? 'on' : 'off'}`} open={open}>
      <summary className="sb-head">
        <span className={`kind ${online ? 'on' : 'off'}`}>{online ? Ico.lab : Ico.room}{online ? 'Online · computer labs' : 'Offline · classrooms'}</span>
        <b>{name}</b><span className="muted">{paperTime(x.paper)}</span>
        <span className="grow" />
        <span className="sb-n"><b className="num">{result.assigned.length.toLocaleString('en-IN')}</b> seated in {pl(result.usedRooms.length, online ? 'lab' : 'room')}{result.unseated.length ? <span className="pill bad">{result.unseated.length} without a seat</span> : null}</span>
      </summary>
      {look === 'table' ? (
        <div className="tablewrap">
          <table className="rtable">
            <thead><tr><th scope="col">Building</th><th scope="col">{online ? 'Lab' : 'Room'}</th><th scope="col" className="num">Students</th><th scope="col" className="num">Seats</th><th scope="col">Seat numbers</th><th scope="col" className="num">Girls</th><th scope="col" className="num">Special</th></tr></thead>
            <tbody>{Object.entries(byBuilding).flatMap(([b, rooms]) => rooms.map((r) => (
              <tr key={`${b}${r.kind}${r.room}`}><td>{b}</td><td><b>{r.room}</b></td><td className="num">{r.used}</td><td className="num">{r.capacity}</td><td className="muted">{r.taken + 1}–{r.taken + r.used}</td>
                <td className="num">{r.occupants.filter(isGirl).length}</td><td className="num">{r.occupants.filter((s) => s.Flag).length || ''}</td></tr>)))}</tbody>
          </table>
        </div>
      ) : Object.entries(byBuilding).map(([b, rooms]) => (
        <div className="rbldg" key={b}>
          <div className="rb-head"><b>{b}</b><span className="muted">{pl(rooms.reduce((a, r) => a + r.used, 0), 'student')}</span></div>
          <RoomCards rooms={rooms} b={b} />
        </div>
      ))}
    </details>
  );
}
// SMD sheet, asked at the end: which paper codes there are and which batches write each code.
// The SMD sheet then counts students per room under each paper code.
function SmdCodes({ batches, codes, setCodes }) {
  const list = codes.length ? codes : [{ name: '', batches: [] }];
  const set = (i, f) => setCodes((cur) => { const l = cur.length ? cur : [{ name: '', batches: [] }]; return l.map((c, j) => (j === i ? { ...c, ...(typeof f === 'function' ? f(c) : f) } : c)); });
  const owner = {};
  list.forEach((c, i) => c.batches.forEach((b) => { owner[b] = i; }));
  const left = batches.filter((b) => owner[b] === undefined);
  const named = list.some((c) => c.name.trim() && c.batches.length);
  return (
    <div className="card smdcodes">
      <div className="smd-head"><b>Paper codes for the SMD sheet</b><span className="muted small">{left.length ? 'Add each paper code and tick its batches.' : 'Every batch has a paper code'}</span></div>
      {list.map((c, i) => (
        <div className="smd-row" key={i}>
          <div className="row"><input type="text" placeholder="Paper code, e.g. P1" value={c.name} onChange={(e) => set(i, { name: e.target.value })} aria-label={`Paper code ${i + 1}`} />
            {left.length > 0 && <button type="button" className="link small" onClick={() => set(i, { batches: [...new Set([...c.batches, ...left])] })}>Add all batches left</button>}
            <button type="button" className="iconbtn danger" onClick={() => setCodes(list.filter((_, j) => j !== i))} aria-label="Remove paper code">{Ico.bin}</button></div>
          {/* only this code's batches and the ones still without a code (batches of other codes are not repeated) */}
          <div className="chips">{batches.filter((b) => c.batches.includes(b) || owner[b] === undefined).map((b) => {
            const mine = c.batches.includes(b);
            return <button key={b} type="button" className={`chip-btn ${mine ? 'on' : ''}`} onClick={() => set(i, (cc) => ({ batches: mine ? cc.batches.filter((x) => x !== b) : [...new Set([...cc.batches, b])] }))}>{b}</button>;
          })}
            {(() => { const k = batches.filter((b) => owner[b] !== undefined && owner[b] !== i).length; return k > 0 ? <span className="muted small">+{k} in other codes</span> : null; })()}</div>
        </div>
      ))}
      <button type="button" className="addslot" onClick={() => setCodes([...list, { name: '', batches: [] }])}>{Ico.plus}Add a paper code</button>
    </div>
  );
}

// Seating ready: the answer first (does everyone have a seat?), then what to do (download), then where everyone sits.
// Every seating of the day is on one page: no tabs to click through.
function ResultStep({ results, order, reshuffle, download, downloadBoard, boardData = [], back, goRooms, dateISO }) {
  const [menu, setMenu] = useState(false);
  const [board, setBoard] = useState(false);
  // PDF cards and the More menu close on a click anywhere outside them
  const boardRef = useRef(null), menuRef = useRef(null);
  useEffect(() => {
    if (!board && !menu) return undefined;
    const off = (e) => {
      if (board && boardRef.current && !boardRef.current.contains(e.target)) setBoard(false);
      if (menu && menuRef.current && !menuRef.current.contains(e.target)) setMenu(false);
    };
    const esc = (e) => { if (e.key === 'Escape') { setBoard(false); setMenu(false); } };
    document.addEventListener('mousedown', off); document.addEventListener('keydown', esc);
    return () => { document.removeEventListener('mousedown', off); document.removeEventListener('keydown', esc); };
  }, [board, menu]);
  // printing shows every seating, folded ones too, then folds them back
  useEffect(() => {
    let closed = [];
    const before = () => { closed = [...document.querySelectorAll('details.seatblock-fold:not([open])')]; closed.forEach((d) => { d.open = true; }); };
    const after = () => { closed.forEach((d) => { d.open = false; }); closed = []; };
    window.addEventListener('beforeprint', before); window.addEventListener('afterprint', after);
    return () => { window.removeEventListener('beforeprint', before); window.removeEventListener('afterprint', after); };
  }, []);
  const hasDue = boardData.some((p) => p.rows.some((st) => st.Flag === 'Due fee'));
  const pdfCards = [
    { id: 'board', ic: '📋', t: 'Notice board', s: 'Without due fee' },
    ...(hasDue ? [{ id: 'boardDue', ic: '📋', t: 'Notice board', s: 'With due fee' }] : []),
    { id: 'attendance', ic: '✍', t: 'Attendance sheet', s: 'Room by room' },
    { id: 'smd', ic: '#', t: 'SMD sheet', s: 'By paper code' },
    { id: 'feedback', ic: '✎', t: 'Feedback sheet', s: 'Batches in each room' },
  ];
  const [look, setLook] = useState('cards');
  const n = (v) => Number(v || 0).toLocaleString('en-IN');
  const all = results.flatMap((x) => x.result.assigned), unseated = results.flatMap((x) => x.result.unseated);
  const online = all.filter((s) => s.Mode === 'Online').length, offline = all.length - online;
  const labs = results.filter((x) => x.kind === 'Online').reduce((a, x) => a + x.result.usedRooms.length, 0);
  const rooms = results.filter((x) => x.kind !== 'Online').reduce((a, x) => a + x.result.usedRooms.length, 0);
  const girls = all.filter(isGirl).length, special = all.filter((s) => s.Flag).length, total = all.length + unseated.length;
  const files = results.filter((y) => y.batches.length).length;
  const warnings = [...new Set(results.flatMap((x) => x.result.warnings))];
  const overlaps = [...new Set(results.flatMap((x) => x.overlapsWith))];
  const ok = unseated.length === 0;
  const times = [...new Set(results.map((x) => paperTime(x.paper)))];
  const title = ok ? `All ${n(total)} students have a seat` : `${n(unseated.length)} of ${n(total)} students have no seat`;
  const parts = [online && `${n(online)} online in ${pl(labs, 'lab')}`, offline && `${n(offline)} offline in ${pl(rooms, 'room')}`].filter(Boolean);
  const hasSpecial = results.some((x) => x.result.usedRooms.some((r) => r.occupants.some((s) => s.Flag)));
  const hasTaken = results.some((x) => x.result.usedRooms.some((r) => r.taken));
  return (
    <section className="result">
      <div className={`rhero ${ok ? 'ok' : 'bad'}`}>
        <DoneMark bad={!ok} />
        <div>
          <span className="kicker">{fmtDateDMY(dateISO)} · {times.join(' · ')}</span>
          <h1 className="words">{title.split(' ').map((w, i) => <span key={i} style={{ '--k': i }}>{w} </span>)}</h1>
          <p className="rsub">{[...parts, `${n(girls)} girls`, ...(special > 0 ? [`${n(special)} monitoring/due fee/special`] : [])].join(' · ')}</p>
        </div>
        <div className="rhero-art"><Seats3D full missing={unseated.length} /></div>
      </div>
      {!ok && <div className="alert bad"><span>They are in the Not_Seated sheet with the reason. Add a building or room and prepare again.</span><button className="btn sm" onClick={goRooms}>Add rooms</button></div>}
      <div className="ractions">
        <button className="btn cta xl" onClick={download} disabled={!files} title="Seating plan, student list, attendance, SMD and master list in one Excel file">{Ico.down}Download seating sheet</button>
        <div className="menu pdfmenu" ref={boardRef}>
          <button className="btn secondary" onClick={() => setBoard(!board)} aria-expanded={board}>PDF ▾</button>
          {board && (
            <div className="pdf-cards" role="menu">
              {pdfCards.map((c) => (
                <button key={c.id} role="menuitem" className="pdf-card" onClick={() => { setBoard(false); downloadBoard(c.id); }}>
                  <span className="pdf-ic" aria-hidden="true">{c.ic}</span><b>{c.t}</b><small>{c.s}</small><span className="pdf-tag">PDF ↓</span>
                </button>
              ))}
            </div>
          )}
        </div>
        <div className="menu" ref={menuRef}>
          <button className="btn ghost" onClick={() => setMenu(!menu)} aria-expanded={menu}>More ▾</button>
          {menu && (
            <div className="menu-list">
              <button onClick={() => { setMenu(false); reshuffle(); }}>Reshuffle seats<small>Every student gets a new seat</small></button>
              <button onClick={() => { setMenu(false); goRooms(); }}>Change rooms<small>Buildings, rooms, capacity</small></button>
              <button onClick={() => { setMenu(false); window.print(); }}>Print this page</button>
            </div>
          )}
        </div>
      </div>
      {(warnings.length > 0 || overlaps.length > 0) && (
        <ul className="rchecks">
          {warnings.map((w) => <li key={w} className="warn">{w}</li>)}
          {overlaps.length > 0 && <li className="info">Shares rooms with {overlaps.join(', ')} at the same time: only the free seats were used.</li>}
        </ul>
      )}
      <div className="rwhere">
        <h2>Where everyone sits</h2>
        <span className="legend"><i className="home" />This test{hasSpecial && <><i className="moved" />Monitoring, due fee, special</>}{hasTaken && <><i className="taken" />Another test</>}</span>
        <span className="grow" />
        <div className="seg sm viewseg" role="group" aria-label="Show rooms as">
          {[['cards', 'Cards'], ['table', 'Table']].map(([k, l]) => <button key={k} className={look === k ? 'on' : ''} aria-pressed={look === k} onClick={() => setLook(k)}>{l}</button>)}
        </div>
      </div>
      {/* long days fold: the first seating and any with students left are open */}
      {results.map((x, i) => <SeatingBlock key={x.paper.id} x={x} order={order} look={look} open={results.length <= 2 || x.result.unseated.length > 0 || i === 0} />)}
    </section>
  );
}

// ---------- Multi-day online test (third test type, 12 Dec 2026) ----------
const MDT_NEW = { start: '', days: 3, courses: [], phases: [], papers: 2, special: [], specialDate: '', systems: {} };
const addDays = (iso, n) => { const d = new Date(`${iso}T00:00:00Z`); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };

// Step 2: the multi-day test card, laid out like the RPT card: course, phases, papers (shifts), special batches
function MdtSetup({ mdt, setMdt, batches, courses, phases, noCourse }) {
  const cs = noCourse ? ['Other'] : (mdt.courses || []);
  const mine = phases.filter((g) => cs.includes(g.course));
  const toggleCourse = (c) => { const n = toggleIn(cs, c); setMdt({ courses: n, phases: (mdt.phases || []).filter((k) => n.includes(k.split('|')[0])).concat(n.includes(c) ? phases.filter((g) => g.course === c).map((g) => g.key) : []) }); };
  const picked = batches.filter((b) => mdt.batches.includes(b.batch));
  const n = picked.reduce((a, b) => a + b.count, 0), girls = picked.reduce((a, b) => a + b.girls, 0);
  const spN = picked.filter((b) => mdt.special.includes(b.batch)).reduce((a, b) => a + b.count, 0);
  const dates = mdt.start ? Array.from({ length: Math.max(1, Number(mdt.days) || 1) }, (_, k) => addDays(mdt.start, k)) : [];
  return (
    <div className="papers">
      <div className="card paper">
        <div className="paper-top">
          <span className="slot-n">1</span>
          <b className="grow">Multi-day test{cs.length && !noCourse ? ` · ${cs.join(', ')}` : ''}</b>
          <span className="muted small">{dates.length ? `${fmtDateDMY(dates[0])} to ${fmtDateDMY(dates[dates.length - 1])} · ${pl(dates.length, 'day')}` : 'Pick the start date above'}</span>
        </div>
        {!noCourse && <div className="q">
          <b className="q-l">Course</b>
          <div className="chips">{courses.map((c) => <button key={c} type="button" className={`chip-btn ${cs.includes(c) ? 'on' : ''}`} onClick={() => toggleCourse(c)}>{c}</button>)}</div>
        </div>}
        {cs.length > 0 && (
          <div className="q">
            <b className="q-l">Phases in this test</b>
            <p className="muted small">{(mdt.phases || []).length} of {mine.length} phases · <button className="link" onClick={() => setMdt({ phases: mine.map((g) => g.key) })}>Select all</button> · <button className="link" onClick={() => setMdt({ phases: [] })}>Clear</button></p>
            <div className="chips">
              {mine.map((g) => (
                <button key={g.key} type="button" className={`chip-btn ${(mdt.phases || []).includes(g.key) ? 'on' : ''}`} title={g.batches.map((b) => b.batch).join(', ')} onClick={() => setMdt({ phases: toggleIn(mdt.phases || [], g.key) })}>
                  {cs.length > 1 ? `${g.course} · ` : ''}{g.phase} <small>{g.count}</small>
                </button>
              ))}
            </div>
          </div>
        )}
        {picked.length > 0 && (
          <div className="q">
            <b className="q-l">Shifts</b>
            <div className="seg sm" role="group" aria-label="Shifts">
              <button className={Number(mdt.papers) === 1 ? 'on' : ''} onClick={() => setMdt({ papers: 1 })}>1 shift (4 times a day)</button>
              <button className={Number(mdt.papers) === 2 ? 'on' : ''} onClick={() => setMdt({ papers: 2 })}>2 shifts (same seat in both)</button>
            </div>
            <p className="muted small">{Number(mdt.papers) === 2 ? 'Times each day: 6:00 AM + 2:00 PM (girls allowed, not LAB-2) and 10:00 AM + 5:30 PM (boys only), one slot empty between the two papers.' : 'Times each day: 6:00 AM, 10:00 AM, 2:00 PM, 5:30 PM. Girls never at 5:30 PM or in LAB-2.'}</p>
          </div>
        )}
        {picked.length > 0 && (
          <div className="q">
            <b className="q-l">Special batches <span className="muted small">· optional: Paper 1 at 9:00 AM, Paper 2 at 2:00 PM, seated first</span></b>
            <div className="chips">{picked.map((b) => <button key={b.batch} type="button" className={`chip-btn ${mdt.special.includes(b.batch) ? 'on' : ''}`} title={mdt.special.includes(b.batch) ? 'Special batch' : 'Tick to make it a special batch'} onClick={() => setMdt({ special: toggleIn(mdt.special, b.batch) })}>{mdt.special.includes(b.batch) ? '★ ' : ''}{b.batch}<small>{b.count}</small></button>)}</div>
            {mdt.special.length > 0 && dates.length > 1 && (
              <label className="field mdt-spdate"><span>Day for the special batches</span>
                <select value={mdt.specialDate || ''} onChange={(e) => setMdt({ specialDate: e.target.value })}>
                  <option value="">Day 1</option>
                  {dates.map((d, k) => <option key={d} value={d}>Day {k + 1} · {fmtDateDMY(d)}</option>)}
                </select>
              </label>
            )}
          </div>
        )}
        {picked.length > 0 && <p className="rpt-batches"><b>{pl(n, 'student')}</b> · {pl(picked.length, 'batch')} · {pl(girls, 'girl')}{spN ? ` · ${spN} in special batches` : ''}</p>}
      </div>
    </div>
  );
}

// Step 4: online or offline, like RPT: labs ticked on or off (seats can change for this test), buildings for offline
function MdtSystems({ mdt, setMdt, dates, labs, rooms, blds, order, places, girlsOk, students, plan, ready, back, next }) {
  const two = Number(mdt.papers) === 2;
  const off = mdt.labsOff || [], cap = mdt.cap || {};
  const togLab = (k) => setMdt({ labsOff: off.includes(k) ? off.filter((x) => x !== k) : [...off, k] });
  const setCap = (l, v) => { const c = { ...cap }; if (v === '' || Number(v) === Number(l.capacity)) delete c[roomKey(l)]; else c[roomKey(l)] = Math.max(0, Number(v) || 0); setMdt({ cap: c }); };
  const allB = order.filter((b) => rooms.some((r) => r.building === b));
  const togB = (b) => setMdt({ blds: blds.includes(b) ? blds.filter((x) => x !== b) : [...blds, b] });
  const labSeats = places.filter((x) => x.mode === 'Online').reduce((a, x) => a + Number(x.capacity), 0);
  const roomSeats = places.filter((x) => x.mode === 'Offline').reduce((a, x) => a + Number(x.capacity), 0);
  const girlSeats = places.filter((x) => labGirls(x, girlsOk)).reduce((a, x) => a + Number(x.capacity), 0);
  const perDay = two ? 2 : 4; // times a day: 2 pairs of shifts, or 4 single times
  const seats = (labSeats + roomSeats) * perDay * dates.length;
  const gSeats = girlSeats * (two ? 1 : 3) * dates.length; // girls: pair 6:00 AM + 2:00 PM, or 6, 10 and 2 o'clock
  const nGirls = students.filter(isGirl).length;
  return (
    <section>
      <div className="papers"><div className="card paper">
        <div className="paper-top"><span className="slot-n">1</span><b className="grow">Multi-day test</b><span className="muted small">{dates.length ? `${fmtDateDMY(dates[0])} to ${fmtDateDMY(dates[dates.length - 1])} · ${pl(dates.length, 'day')}` : ''}</span></div>
        <div className="q">
          <b className="q-l">Online or offline?</b>
          <div className="seg" role="group" aria-label="Online or offline">
            {[['Online', 'Online'], ['Offline', 'Offline'], ['Both', 'Both (labs first, the rest offline)']].map(([m, t]) => <button key={m} className={mdt.mode === m ? 'on' : ''} onClick={() => setMdt({ mode: m })}>{t}</button>)}
          </div>
        </div>
        {mdt.mode && mdt.mode !== 'Offline' && (
          <div className="q">
            <b className="q-l">Labs</b>
            <p className="muted small"><b>{labSeats} lab seats</b> at one time in {pl(places.filter((x) => x.mode === 'Online').length, 'lab')} · <button className="link" onClick={() => setMdt({ labsOff: [] })}>Select all labs</button> · <button className="link" onClick={() => setMdt({ labsOff: labs.map(roomKey) })}>Clear</button></p>
            <div className="lab-list">
              {labs.map((l) => { const k = roomKey(l), on = !off.includes(k), v = cap[k] ?? l.capacity; return (
                <label key={k} className={`lab-row ${on ? 'on' : ''}`}>
                  <input type="checkbox" checked={on} onChange={() => togLab(k)} />
                  <span className="lab-name">{l.building} · {l.room}{!labGirls(l, girlsOk) ? <small className="muted"> · no girls</small> : null}</span>
                  <input className="cap sm" type="number" min="0" value={v} disabled={!on} onChange={(e) => setCap(l, e.target.value)} aria-label={`Seats in ${l.room}`} />
                  {Number(v) !== Number(l.capacity) && <span className="muted small">normally {l.capacity}</span>}
                </label>
              ); })}
            </div>
          </div>
        )}
        {mdt.mode && mdt.mode !== 'Online' && (
          <div className="q">
            <b className="q-l">Buildings for offline</b>
            <p className="muted small"><b>{roomSeats} room seats</b> at one time{mdt.mode === 'Both' ? ', used after the labs are full' : ''} · capacities from the room list (step 1) · <button className="link" onClick={() => setMdt({ blds: allB })}>Select all</button> · <button className="link" onClick={() => setMdt({ blds: [] })}>Clear</button></p>
            <div className="chips">{allB.map((b) => <button key={b} type="button" className={`chip-btn ${blds.includes(b) ? 'on' : ''}`} onClick={() => togB(b)}>{b} <small>{rooms.filter((r) => r.building === b).reduce((a, r) => a + Number(r.capacity), 0)}{girlsOk[b] === false ? ' · no girls' : ''}</small></button>)}</div>
          </div>
        )}
        {mdt.mode && (
          <p className="rpt-batches"><b>{pl(students.length, 'student')}</b> ({pl(nGirls, 'girl')}) · <b>{seats.toLocaleString('en-IN')}</b> {two ? 'seats (2 shifts, same seat)' : 'seats'} over {pl(dates.length, 'day')} · {gSeats.toLocaleString('en-IN')} where girls may sit
            {seats < students.length ? <span className="bad"> · {students.length - seats} short: add a day, labs or buildings</span> : null}
            {gSeats < nGirls ? <span className="bad"> · too few girls seats</span> : null}</p>
        )}
      </div></div>
      {plan && <MdtPlan plan={plan} dates={dates} />}
      <Nav back={back} next={next} nextOk={ready} nextLabel="Make seating" hint={!mdt.mode ? 'Choose online or offline' : ready ? '' : 'Pick at least one lab or building'} />
    </section>
  );
}

// Plan for all days, like the RPT times list: every day, every time, its students, working systems, labs and batches
function MdtPlan({ plan, dates }) {
  const clockOf = (t) => { const m = /(\d+):(\d+)\s*(AM|PM)/.exec(t); return m ? ((Number(m[1]) % 12) + (m[3] === 'PM' ? 12 : 0)) * 60 + Number(m[2]) : 0; };
  return (
    <div className="card paper mdt-plan">
      <div className="paper-top"><b className="grow">Plan for all days</b><span className="muted small">{pl(plan.assigned.length, 'student')} seated{plan.unseated.length ? ` · ${plan.unseated.length} without a seat` : ''}</span></div>
      <table className="mdt-grid sum mdt-days-sum">
        <thead><tr><th>Day</th><th>Date</th><th>Students</th><th>Girls</th><th>Batches</th></tr></thead>
        <tbody>{dates.map((d, k) => { const day = plan.assigned.filter((x) => x.Date === d); return (
          <tr key={d}><td>Day {k + 1}</td><td>{fmtDateDMY(d)}</td><td>{day.length.toLocaleString('en-IN')}</td><td>{day.filter(isGirl).length}</td><td>{new Set(day.map((x) => x.Batch)).size}</td></tr>
        ); })}</tbody>
      </table>
      {dates.map((d, k) => {
        const day = plan.assigned.filter((x) => x.Date === d);
        const times = [...new Set(day.map((x) => `${x.Slot === 'Special' ? 'S' : ''}|${x._shifts.join(' + ')}`))].sort((a, b) => clockOf(a.split('|')[1]) - clockOf(b.split('|')[1]));
        return (
          <div key={d} className="q">
            <b className="q-l">Day {k + 1} · {fmtDateDMY(d)} <span className="muted small">· {pl(day.length, 'student')}</span></b>
            {!times.length && <p className="muted small">Nobody on this day.</p>}
            {times.map((t) => {
              const [sp, label] = t.split('|');
              const at = day.filter((x) => (x.Slot === 'Special' ? 'S' : '') === sp && x._shifts.join(' + ') === label);
              const work = plan.report.totals.filter((u) => u.date === d && u.slots === label && (u.kind === 'Special') === !!sp && (!sp || u.seated > 0)).reduce((a, u) => a + u.working, 0);
              const nm = (x) => (x.Mode === 'Offline' ? `${x.Building} ${x['Room No.']}` : x['Room No.']); const labs = [...new Set(at.map(nm))];
              const byB = [...new Set(at.map((x) => x.Batch))].sort(naturalCompare);
              const g = at.filter(isGirl).length;
              return (
                <div className="rpt-time" key={t}>
                  <p className="rpt-batches"><b>{label}{sp ? ' · special batches' : ''}</b> · <b>{pl(at.length, 'student')}</b> of {work} seats · {labs.map((l) => `${l} (${at.filter((x) => nm(x) === l).length})`).join(', ')} · {g ? `${g} girls` : 'no girls'}</p>
                  <div className="chips">{byB.map((b) => <span key={b} className="chip-btn">{sp ? '★ ' : ''}{b} <small>{at.filter((x) => x.Batch === b).length}</small></span>)}</div>
                </div>
              );
            })}
          </div>
        );
      })}
      {plan.unseated.length > 0 && <p className="small bad">{pl(plan.unseated.length, 'student')} without a seat: {plan.unseated.slice(0, 6).map((x) => `${x.Roll_Number} (${x.Batch})`).join(', ')}{plan.unseated.length > 6 ? ' …' : ''}. Add a day, labs or buildings.</p>}
    </div>
  );
}

// Step 7: result of a multi-day test
function MdtResult({ results, report, dates, papers, download, downloadBoard, hasDue, back }) {
  const all = results.flatMap((x) => x.result.assigned), notSeated = results.flatMap((x) => x.result.unseated);
  const rep = report || { splits: [], over: [], totals: [] };
  const [board, setBoard] = useState(false);
  const ref = useRef(null);
  useEffect(() => {
    if (!board) return undefined;
    const off = (e) => { if (ref.current && !ref.current.contains(e.target)) setBoard(false); };
    const esc = (e) => { if (e.key === 'Escape') setBoard(false); };
    document.addEventListener('mousedown', off); document.addEventListener('keydown', esc);
    return () => { document.removeEventListener('mousedown', off); document.removeEventListener('keydown', esc); };
  }, [board]);
  const cards = [
    { id: 'board', ic: '📋', t: 'Notice board', s: 'Without due fee' },
    ...(hasDue ? [{ id: 'boardDue', ic: '📋', t: 'Notice board', s: 'With due fee' }] : []),
    { id: 'attendance', ic: '✍', t: 'Attendance sheet', s: Number(papers) === 2 ? 'Paper 1 and Paper 2' : 'Room by room' },
    { id: 'smd', ic: '#', t: 'SMD sheet', s: 'By paper code' },
  ];
  return (
    <section>
      <div className={`card mdt-hero ${notSeated.length ? 'bad' : 'good'}`}>
        <b>{notSeated.length ? `${pl(all.length, 'student')} seated, ${notSeated.length} without a seat` : `All ${all.length.toLocaleString('en-IN')} students have a seat`}</b>
        <span className="muted">over {pl(dates.length, 'date')} · {Number(papers) === 2 ? '2 papers, same seat' : '1 paper'}</span>
      </div>
      <div className="ractions">
        <button className="btn cta xl" onClick={download} title="Student list, seating, attendance per paper, SMD and allocation report in one Excel file">{Ico.down}Download seating sheet</button>
        <div className="menu pdfmenu" ref={ref}>
          <button className="btn secondary" onClick={() => setBoard(!board)} aria-expanded={board}>PDF ▾</button>
          {board && (
            <div className="pdf-cards" role="menu">
              {cards.map((c) => <button key={c.id} role="menuitem" className="pdf-card" onClick={() => { setBoard(false); downloadBoard(c.id); }}><span className="pdf-ic" aria-hidden="true">{c.ic}</span><b>{c.t}</b><small>{c.s}</small></button>)}
            </div>
          )}
        </div>
      </div>
      {dates.map((d) => {
        const rows = rep.totals.filter((t) => t.date === d && (t.seated || t.working));
        if (!rows.length) return null;
        const seated = rows.reduce((a, t) => a + t.seated, 0);
        return (
          <details key={d} className="fold" open={d === dates[0]}>
            <summary>{fmtDateDMY(d)} <span className="muted">· {pl(seated, 'student')}</span></summary>
            <table className="mdt-grid sum">
              <thead><tr><th>Time</th><th>Room / lab</th><th>Seated / seats</th><th>Girls</th></tr></thead>
              <tbody>{rows.filter((t) => t.seated).map((t, i) => (
                <tr key={i} className={t.seated > t.working ? 'over' : ''}><td>{t.slots}{t.kind === 'Special' ? ' · special' : ''}</td><td>{t.lab} <small className="muted">{t.building}</small></td><td>{t.seated} / {t.working}{t.seated > t.working ? ` (+${t.seated - t.working})` : ''}</td><td>{t.girls ? 'Yes' : 'No'}</td></tr>
              ))}</tbody>
            </table>
          </details>
        );
      })}
      {(notSeated.length > 0 || rep.splits.length > 0) && (
        <div className="alert warn"><span>
          {notSeated.length > 0 && <><b>Not seated:</b> {notSeated.slice(0, 8).map((x) => `${x.Roll_Number} (${x.Reason})`).join('; ')}{notSeated.length > 8 ? ' …' : ''}<br /></>}
          {rep.splits.length > 0 && <><b>Batches split:</b> {rep.splits.slice(0, 6).join('; ')}{rep.splits.length > 6 ? ' …' : ''}</>}
          <br /><span className="small">Full list in the Allocation_Report sheet of the Excel file.</span>
        </span></div>
      )}
      <Nav back={back} />
    </section>
  );
}
