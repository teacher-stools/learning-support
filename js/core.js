// 資料模型、日期、鐘點規則
// 這個檔案在瀏覽器裡執行，不會把資料傳到任何地方。
'use strict';
const WD = '日一二三四五六';
const GRADE = '一二三四五六七八九';
const KLASS = '甲乙丙丁戊己庚辛壬癸';
const $ = id => document.getElementById(id);
const tch = n => /老師$/.test(n) ? n : n + '老師';
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const FONT = { ascii: '標楷體', eastAsia: '標楷體', hAnsi: '標楷體', cs: '標楷體' };
const uid = () => Math.random().toString(36).slice(2, 10);
const cmp = (a, b) => String(a).localeCompare(String(b), 'zh-Hant', { numeric: true });

let data = null;     // 由 state 推導出來、給產生器用的資料
let sessions = [];   // 每班 × 每個星期

// ---------- 日期（民國） ----------
const roc = s => { const m = String(s).match(/(\d{2,3})[.\/-](\d{1,2})[.\/-](\d{1,2})/); return m ? new Date(Date.UTC(+m[1] + 1911, +m[2] - 1, +m[3])) : null; };
const md = s => { const m = String(s).match(/^\s*(\d{1,2})[\/.-](\d{1,2})\s*$/); return m ? [+m[1], +m[2]] : null; };
const fmt = d => `${d.getUTCFullYear() - 1911}.${String(d.getUTCMonth() + 1).padStart(2, '0')}.${String(d.getUTCDate()).padStart(2, '0')}`;
const fmtW = d => `${fmt(d)}(${WD[d.getUTCDay()]})`;
const DAY = 864e5;
const hm = m => `${String(Math.floor(m / 60)).padStart(2, '0')}：${String(m % 60).padStart(2, '0')}`;

function holidaySet(startYear) {
  const set = new Set();
  for (const line of String(state.holidays || '').split('\n')) {
    const tok = line.trim().split(/\s+/)[0]; if (!tok) continue;
    let d = roc(tok);
    if (!d) { const p = md(tok); if (p && startYear) d = new Date(Date.UTC(startYear, p[0] - 1, p[1])); }
    if (d) set.add(d.getTime());
  }
  return set;
}
function classLabel(code) {
  const m = String(code).trim().match(/^(\d)(\d{2})$/);
  if (!m || +m[2] < 1 || +m[2] > 10) return null;
  return `${GRADE[+m[1] - 1]}年${KLASS[+m[2] - 1]}班`;
}
function minutes(t) {
  const m = String(t).replace(/：/g, ':').match(/(\d{1,2}):(\d{2})\s*[~～\-－到至]\s*(\d{1,2}):(\d{2})/);
  return m ? { start: +m[1] * 60 + +m[2], len: (+m[3] * 60 + +m[4]) - (+m[1] * 60 + +m[2]) } : null;
}
const normTime = t => { const x = minutes(t); return x && x.len > 0 ? `${hm(x.start)}~${hm(x.start + x.len)}` : String(t).trim(); };
const normPhone = v => { let s = String(v ?? '').trim(); if (/^9\d{8}$/.test(s)) s = '0' + s; return s; };

// ---------- 狀態（自動存在這台電腦的瀏覽器） ----------
const BLANK = () => ({ v: 1, school: '', year: '', sem: '', start: '', end: '', holidays: '', notice: '注意事項：學習扶助課程不包括使用晚餐，請家長準時至學校大門口接送學生，若有請假請先告知授課老師或撥打教務處電話。', sort: 'home', students: {}, courses: [], changed: 0, exported: 0 });
let state = BLANK();
let current = null; // 目前編輯的班 id
try { const s = JSON.parse(localStorage.getItem('lh2_state') || 'null'); if (s && s.v === 1) state = Object.assign(BLANK(), s); } catch (e) {}
function persist(changed = true) {
  if (changed) state.changed = Date.now();
  try { localStorage.setItem('lh2_state', JSON.stringify(state)); } catch (e) {}
  backupNote();
}
function backupNote() {
  const el = $('bkNote'); if (!el) return;
  const t = d => new Date(d).toLocaleString('zh-TW', { month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit' });
  if (!state.courses.length) { el.textContent = '還沒有資料。可以直接開班，或匯入點名單 Excel／備份檔。'; el.className = 'bk'; return; }
  if (state.changed > state.exported) { el.textContent = `有變更還沒匯出備份${state.exported ? `（上次匯出：${t(state.exported)}）` : ''}，換電腦前記得按「匯出備份」。`; el.className = 'bk due'; }
  else { el.textContent = `已匯出備份（${t(state.exported)}），沒有新變更。`; el.className = 'bk ok'; }
}

// ---------- 由 state 推導出產生器用的資料 ----------
const course = id => state.courses.find(c => c.id === id);
const daysOf = c => WD.split('').filter(d => (c.days || []).includes(d));
const sheetName = c => `${c.name || '未命名'}(${daysOf(c).join('')})`;
function derive() {
  const semStart = roc(state.start), semEnd = roc(state.end);
  const warnings = [];
  const w = m => warnings.push(m);
  if (!state.year || !state.sem) w('第 1 步還沒填學年度、學期。');
  if (!semStart || !semEnd) w('第 1 步還沒填學期的開始日、結束日（例如 116.02.22、116.05.28）。');
  const courses = [];
  const names = new Map();
  for (const c of state.courses) {
    const nm = sheetName(c);
    const lab = `「${nm}」`;
    if (!c.name) w(`有一班還沒填班名。`);
    if (!c.teacher) w(`${lab}還沒填授課教師。`);
    if (!c.room) w(`${lab}還沒填教室。`);
    const days = daysOf(c);
    if (!days.length) w(`${lab}還沒勾上課星期。`);
    const tm = minutes(c.time);
    if (!tm || tm.len <= 0) w(`${lab}的上課時間看不懂：「${c.time || ''}」，請寫成 16:00~17:20。`);
    if (names.has(nm)) w(`有兩班都叫${lab}，產生的表格會分不清楚，請改班名（例如加「早」「午」）。`);
    names.set(nm, 1);
    const start = roc(c.start) || semStart, end = roc(c.end) || semEnd;
    const students = (c.sids || []).map(id => state.students[id]).filter(Boolean)
      .sort((a, b) => cmp(a.cls, b.cls) || cmp(a.name, b.name))
      .map(s => ({ ...s, label: classLabel(s.cls) || s.cls }));
    if (!students.length) w(`${lab}還沒有學生。`);
    for (const s of students) if (!classLabel(s.cls)) w(`${lab}：${s.name} 的班級「${s.cls}」看不懂，請寫 3 位數，例如 203。`);
    const noTel = students.filter(s => !s.dad && !s.mom).map(s => s.name);
    if (noTel.length) w(`${lab}有 ${noTel.length} 位學生沒有家長電話：${noTel.join('、')}（點名單上會是空白）`);
    if (start && end && days.length && tm) courses.push({ id: c.id, src: c, sheet: nm, name: c.name, teacher: c.teacher, room: c.room, time: c.time, tm, start, end, days, students });
  }
  // 名冊：需扶助但還沒排班、已結案卻還在班上
  const miss = new Map();
  for (const [id, s] of Object.entries(state.students)) {
    const cs = state.courses.filter(c => (c.sids || []).includes(id));
    if (s.will === 'no' && cs.length) w(`${s.cls} ${s.name} 的同意書回條是「不參加」，但還在「${cs.map(c => c.name).join('、')}」。`);
    if (s.status !== 'active' && cs.length) w(`${s.cls} ${s.name} 在名冊是「${s.status === 'grad' ? '已畢業' : '已結案'}」，但還在「${cs.map(c => c.name).join('、')}」班上。`);
    if (s.status !== 'active') continue;
    for (const k of s.subj || []) if (!cs.some(c => subjectOf(c.name) === k)) { const key = `${GRADE[+String(s.cls)[0] - 1] || ''}年級${{ 國: '國語', 數: '數學', 英: '英語' }[k]}`; if (!miss.has(key)) miss.set(key, []); miss.get(key).push(s.name); }
  }
  for (const [key, ns] of miss) w(`名冊中${key}需扶助、但還沒排進任何${key.slice(-2)}班：${ns.join('、')}（共 ${ns.length} 位）`);
  // 同一個學生在同一天時間重疊
  const slots = [];
  for (const c of courses) for (const d of c.days) for (const s of c.src.sids || []) slots.push({ s, d, a: c.tm.start, b: c.tm.start + c.tm.len, c });
  for (let i = 0; i < slots.length; i++) for (let j = i + 1; j < slots.length; j++) {
    const x = slots[i], y = slots[j];
    if (x.s === y.s && x.d === y.d && x.c !== y.c && x.a < y.b && y.a < x.b) {
      const st = state.students[x.s]; w(`${st ? st.name : ''} 同時排在「${x.c.sheet}」和「${y.c.sheet}」（星期${x.d}時間重疊）。`);
    }
  }
  return { school: state.school, year: state.year, sem: state.sem, courses, warnings };
}

// ---------- 鐘點拆段 ----------
const RATE = m => m >= 16 * 60 ? 486 : 405;
// 一節 40 分鐘；跨過 16:00 的課拆成兩段（16:00 前、後鐘點不同），例如 15:10~16:40 → 15:10~15:50 + 16:00~16:40
function splitParts(c) {
  if (!c.tm) return [{ time: c.time, periods: 1, rate: 405 }];
  const st = c.tm.start, en = st + c.tm.len, B = 16 * 60;
  if (st < B && en > B) {
    const k = Math.max(1, Math.floor((B - st) / 40)), k2 = Math.max(1, Math.floor((en - B) / 40));
    return [{ time: `${hm(st)}~${hm(st + 40 * k)}`, periods: k, rate: RATE(st) }, { time: `${hm(B)}~${hm(en)}`, periods: k2, rate: RATE(B) }];
  }
  return [{ time: c.time, periods: Math.max(1, Math.floor(c.tm.len / 40)), rate: RATE(st) }];
}
const per = s => s.parts.reduce((a, p) => a + p.periods, 0);
const amt = s => s.parts.reduce((a, p) => a + p.periods * p.rate, 0);
function buildSessions() {
  const hol = holidaySet(data.courses[0]?.start?.getUTCFullYear());
  sessions = [];
  for (const c of data.courses) for (const wd of c.days) {
    const dates = [], skipped = [];
    let d = new Date(c.start);
    while (WD[d.getUTCDay()] !== wd) d = new Date(d.getTime() + DAY);
    for (; d <= c.end; d = new Date(d.getTime() + 7 * DAY)) (hol.has(d.getTime()) ? skipped : dates).push(d);
    const parts = c.src.parts || splitParts(c);
    sessions.push({ key: c.id + '|' + wd, c, wd, dates, skipped, parts, on: !(c.src.off || []).includes(wd) });
  }
}
