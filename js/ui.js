// 匯入匯出、學期設定、開班編輯、檢查與鐘點
// 這個檔案在瀏覽器裡執行，不會把資料傳到任何地方。
'use strict';

// ---------- 匯入：點名單 Excel ----------
const HEAD = /授課班級[：:]\s*(.*?)\s*授課教師[：:]\s*(.*?)\s*授課教室[：:]\s*(.*?)\s*上課起[迄訖]日[：:]\s*(.*?)\s*上課時間[：:]?\s*(.*)$/;
async function importRoll(buf) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  const st = BLANK(); st.notice = state.notice; st.holidays = state.holidays; st.sort = state.sort;
  const skipped = [];
  const key = new Map(); // 班級|姓名 → id
  const raw = [];
  for (const ws of wb.worksheets) {
    const title = ws.name.trim(), a1 = ws.getCell('A1').text || '';
    if (title.startsWith('總表')) { const m = a1.match(/(\d+)學年度第(.)學期/); if (m && !st.year) { st.year = m[1]; st.sem = m[2]; } continue; }
    const sm = a1.match(/^(.*?)(\d+)學年度第(.)學期/);
    if (sm && !st.school) st.school = sm[1].trim();
    if (sm && !st.year) { st.year = sm[2]; st.sem = sm[3]; }
    const a2 = (ws.getCell('A2').text || '').replace(/\u3000/g, ' ').replace(/\s+/g, ' ').trim();
    const m = a2.match(HEAD);
    if (!m) { skipped.push(title); continue; }
    const [, name, teacher, room, dates, time] = m.map(s => s.trim());
    const ds = [...dates.matchAll(/(\d{2,3}\.\d{1,2}\.\d{1,2})\s*\((.)\)/g)];
    if (ds.length < 2) { skipped.push(title); continue; }
    const days = new Set(ds.map(x => x[2]));
    const tn = title.match(/\(([一二三四五六日]+)\)/); if (tn) for (const ch of tn[1]) days.add(ch);
    const sids = [];
    for (let r = 4; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      if (row.getCell(1).text.trim().startsWith('*')) break;
      const cls = row.getCell(2).text.trim(), nm = row.getCell(3).text.trim();
      if (!nm) continue;
      const k = cls + '|' + nm;
      let id = key.get(k);
      if (!id) { id = uid(); key.set(k, id); st.students[id] = { cls, name: nm, dad: normPhone(row.getCell(4).text), mom: normPhone(row.getCell(5).text), note: row.getCell(6).text.trim() }; }
      if (!sids.includes(id)) sids.push(id);
    }
    raw.push({ name, teacher, room, time: normTime(time), days: [...days], sids, s: roc(ds[0][1]), e: roc(ds[ds.length - 1][1]) });
  }
  // 同班名、教師、教室、時間 → 合併成一班（例如 六數B 星期二、四）
  for (const r of raw) {
    const same = st.courses.find(c => c.name === r.name && c.teacher === r.teacher && c.room === r.room && c.time === r.time);
    if (same) { for (const d of r.days) if (!same.days.includes(d)) same.days.push(d); for (const id of r.sids) if (!same.sids.includes(id)) same.sids.push(id); same._s.push(r.s); same._e.push(r.e); }
    else st.courses.push({ id: uid(), name: r.name, teacher: r.teacher, room: r.room, time: r.time, days: r.days, sids: r.sids, start: '', end: '', _s: [r.s], _e: [r.e] });
  }
  // 學期起訖：最早的開始日那一週的星期一、最晚的結束日
  const all = st.courses.flatMap(c => c._s), alle = st.courses.flatMap(c => c._e);
  if (all.length) {
    const first = new Date(Math.min(...all)), last = new Date(Math.max(...alle));
    const mon = new Date(first.getTime() - ((first.getUTCDay() + 6) % 7) * DAY);
    st.start = fmt(mon); st.end = fmt(last);
    for (const c of st.courses) {
      const s = new Date(Math.min(...c._s)), e = new Date(Math.max(...c._e));
      if (s - mon >= 7 * DAY) c.start = fmt(s);
      if (last - e >= 7 * DAY) c.end = fmt(e);
    }
  }
  for (const c of st.courses) { delete c._s; delete c._e; }
  return { st, skipped };
}

// ---------- 匯入、匯出備份 ----------
async function importFile(file) {
  const msg = $('ioMsg'); msg.textContent = '讀取中…';
  try {
    let st, note = '';
    if (/\.json$/i.test(file.name)) {
      st = JSON.parse(await file.text());
      if (!st || st.v !== 1) throw new Error('這不是本工具的備份檔');
      st = Object.assign(BLANK(), st);
    } else {
      const r = await importRoll(await file.arrayBuffer());
      st = r.st; if (r.skipped.length) note = `（略過看不懂的分頁：${r.skipped.join('、')}）`;
      if (!st.courses.length) throw new Error('找不到任何班級分頁');
    }
    if (state.courses.length && !confirm(`匯入「${file.name}」會取代目前畫面上的資料（${state.courses.length} 個班）。\n如果目前的資料還沒匯出備份，請先按「取消」去匯出。\n\n確定要匯入嗎？`)) { msg.textContent = '已取消匯入。'; return; }
    const exported = /\.json$/i.test(file.name) ? Date.now() : 0;
    state = normalize(st); state.exported = exported; state.changed = exported || Date.now();
    current = state.courses[0]?.id || null;
    persist(false); renderAll();
    msg.textContent = `已匯入：${state.courses.length} 個班、${Object.keys(state.students).length} 位學生${note}`;
  } catch (e) { console.error(e); msg.textContent = '匯入失敗：' + e.message + '。請選本工具匯出的備份檔（.json）或點名單（.xlsx）。'; }
}
$('importFile').addEventListener('change', e => { const f = e.target.files[0]; e.target.value = ''; f && importFile(f); });
$('bExport').addEventListener('click', () => {
  const now = new Date(), stamp = `${now.getMonth() + 1}${String(now.getDate()).padStart(2, '0')}-${String(now.getHours()).padStart(2, '0')}${String(now.getMinutes()).padStart(2, '0')}`;
  state.exported = Date.now(); persist(false);
  save(new Blob([JSON.stringify(state, null, 1)], { type: 'application/json' }), `學習扶助備份_${state.year || ''}-${state.sem === '一' ? 1 : 2}_${stamp}.json`);
  $('ioMsg').textContent = '已匯出備份。請把這個檔案存到雲端硬碟（下次在別台電腦按「匯入」選它）。';
});
$('bNewSem').addEventListener('click', () => {
  if (!state.courses.length) return;
  if (!confirm('開始新學期：\n・保留所有班（班名、教師、教室、星期、時間），之後再修改\n・清空各班的學生（個案名冊會保留，開班時再勾選）\n・清空學期日期與放假日\n\n新學年的話，請另外到「個案名冊」按「升年級」。\n建議先匯出這學期的備份。確定要開始新學期嗎？')) return;
  for (const c of state.courses) { c.sids = []; c.start = ''; c.end = ''; c.parts = null; c.off = []; }
  state.start = state.end = state.holidays = '';
  persist(); renderAll(); $('ioMsg').textContent = '已開始新學期：請在第 1 步填新的學年度、學期與日期。';
});
$('bClear').addEventListener('click', () => {
  if (!confirm('清除這台電腦上的所有資料（班級、學生、設定）？\n清除後無法復原，除非你有匯出的備份檔。')) return;
  state = BLANK(); current = null; persist(false); try { localStorage.removeItem('lh2_state'); } catch (e) {}
  renderAll(); $('ioMsg').textContent = '已清除這台電腦上的資料。';
});

// ---------- 第 1 步：學期設定 ----------
const SET = ['school', 'year', 'sem', 'start', 'end', 'holidays', 'notice', 'sort'];
for (const k of SET) $(k).addEventListener('change', () => {
  let v = $(k).value.trim();
  if ((k === 'start' || k === 'end') && v) { const d = roc(v) || (md(v) && state.year ? new Date(Date.UTC(+state.year + 1911 + (md(v)[0] < 8 ? 1 : 0), md(v)[0] - 1, md(v)[1])) : null); if (d) v = fmt(d); $(k).value = v; }
  state[k] = k === 'holidays' || k === 'notice' ? $(k).value : v; persist(); refresh();
});
function renderSettings() { for (const k of SET) $(k).value = state[k] ?? ''; }

// ---------- 第 2 步：開班與學生 ----------
function renderList() {
  const box = $('clist');
  const list = [...state.courses].sort((a, b) => cmp(a.name, b.name));
  box.innerHTML = list.map(c => `<button type="button" class="ci${c.id === current ? ' on' : ''}" data-id="${c.id}"><b>${esc(c.name || '（未命名）')}</b><span>${daysOf(c).join('') ? '星期' + daysOf(c).join('、') : '未選星期'} · ${(c.sids || []).length} 人</span></button>`).join('') || '<p class="hint">還沒有班，按下面的「新增一班」開始。</p>';
  $('cnt').textContent = `${state.courses.length} 個班 · ${Object.keys(state.students).length} 位學生`;
}
$('clist').addEventListener('click', e => { const b = e.target.closest('.ci'); if (b) { current = b.dataset.id; renderList(); renderEditor(); } });
$('bAdd').addEventListener('click', () => {
  const c = { id: uid(), name: '', teacher: '', room: '', time: '', days: [], sids: [], start: '', end: '' };
  state.courses.push(c); current = c.id; persist(); renderList(); renderEditor(); refresh(); $('f_name').focus();
});

function others(sid, cid) { return state.courses.filter(c => c.id !== cid && (c.sids || []).includes(sid)).map(c => c.name); }
function renderEditor() {
  const c = course(current), ed = $('editor');
  if (!c) { ed.innerHTML = '<p class="hint">從左邊選一個班，或新增一班。</p>'; return; }
  const studs = (c.sids || []).map(id => [id, state.students[id]]).filter(x => x[1]).sort((a, b) => cmp(a[1].cls, b[1].cls) || cmp(a[1].name, b[1].name));
  ed.innerHTML = `
  <div class="fields">
    <div><label for="f_name">班名</label><input id="f_name" value="${esc(c.name)}" placeholder="例如 二數A、三數A早"></div>
    <div><label for="f_teacher">授課教師</label><input id="f_teacher" value="${esc(c.teacher)}"></div>
    <div><label for="f_room">教室</label><input id="f_room" value="${esc(c.room)}"></div>
    <div><label for="f_time">上課時間</label><input id="f_time" value="${esc(c.time)}" placeholder="16:00~17:20"></div>
  </div>
  <fieldset class="days"><legend>上課星期</legend>${'一二三四五六'.split('').map(d => `<label><input type="checkbox" data-day="${d}" ${(c.days || []).includes(d) ? 'checked' : ''}> ${d}</label>`).join('')}</fieldset>
  <details class="more"${c.start || c.end ? ' open' : ''}><summary>這班的起訖日跟學期不同？</summary>
    <div class="fields"><div><label for="f_start">這班開始日</label><input id="f_start" value="${esc(c.start)}" placeholder="${esc(state.start || '同學期')}"></div>
    <div><label for="f_end">這班結束日</label><input id="f_end" value="${esc(c.end)}" placeholder="${esc(state.end || '同學期')}"></div></div>
    <p class="hint">空白就用第 1 步的學期開始日、結束日。</p></details>
  <div class="erow"><button type="button" class="ghost" id="bDup">複製這一班</button><button type="button" class="ghost danger" id="bDel">刪除這一班</button></div>

  <h3>學生（${studs.length} 人）</h3>
  <div class="scroll"><table class="stu">
    <thead><tr><th>班級</th><th>姓名</th><th>父電話</th><th>母電話</th><th>備註</th><th></th></tr></thead>
    <tbody>${studs.map(([id, s]) => { const o = others(id, c.id); return `<tr data-sid="${id}">
      <td><input data-f="cls" value="${esc(s.cls)}" size="4" aria-label="班級"></td>
      <td><input data-f="name" value="${esc(s.name)}" size="6" aria-label="姓名">${o.length ? `<div class="sub">也參加：${esc(o.join('、'))}</div>` : ''}</td>
      <td><input data-f="dad" value="${esc(s.dad)}" size="11" aria-label="父電話"></td>
      <td><input data-f="mom" value="${esc(s.mom)}" size="11" aria-label="母電話"></td>
      <td><input data-f="note" value="${esc(s.note)}" size="10" aria-label="備註"></td>
      <td><button type="button" class="x" data-rm="${id}" aria-label="移除 ${esc(s.name)}">移除</button></td></tr>`; }).join('')}
    </tbody>
    <tfoot><tr class="addrow">
      <td><input id="n_cls" size="4" placeholder="203" aria-label="新學生班級"></td>
      <td><input id="n_name" size="6" placeholder="姓名" list="stuList" aria-label="新學生姓名"></td>
      <td><input id="n_dad" size="11" aria-label="新學生父電話"></td>
      <td><input id="n_mom" size="11" aria-label="新學生母電話"></td>
      <td><input id="n_note" size="10" aria-label="新學生備註"></td>
      <td><button type="button" id="bStu">加入</button></td></tr></tfoot>
  </table></div>
  <p class="hint">輸入姓名時會列出名冊中的學生，選了就自動帶入班級和電話。修改電話會同步到名冊和這位學生參加的每一班。新輸入的學生也會自動加進名冊。</p>
  ${pickerHTML(c)}
  <div class="tools">
    <details><summary>一次貼上多位學生</summary>
      <p class="hint">從 Excel 或測驗結果名單複製「班級、姓名、父電話、母電話、備註」貼在下面，一行一位。欄位順序不拘，只要有班級（203 或 二年丙班）和姓名就可以，電話可以之後再補。</p>
      <textarea id="paste" placeholder="203	陳小美	0912000111	0933000222"></textarea>
      <button type="button" id="bPaste">加入這些學生</button> <span id="pasteMsg" class="msg"></span>
    </details>
    <div class="copyfrom"><label for="copyFrom">從另一班複製全部學生</label>
      <select id="copyFrom"><option value="">選擇班級…</option>${state.courses.filter(x => x.id !== c.id && (x.sids || []).length).sort((a, b) => cmp(a.name, b.name)).map(x => `<option value="${x.id}">${esc(sheetName(x))}（${x.sids.length} 人）</option>`).join('')}</select></div>
  </div>`;
  $('stuList').innerHTML = Object.entries(state.students).filter(([id]) => !(c.sids || []).includes(id)).sort((a, b) => cmp(a[1].cls, b[1].cls)).map(([id, s]) => `<option value="${esc(s.name)}（${esc(s.cls)}）">`).join('');
}

function findStudent(cls, name) { return Object.entries(state.students).find(([, s]) => s.name === name && (!cls || s.cls === cls)); }
function addStudent(c, s) {
  let hit = findStudent(s.cls, s.name), id;
  if (hit) { id = hit[0]; const t = hit[1]; for (const k of ['dad', 'mom', 'note']) if (s[k] && !t[k]) t[k] = s[k]; }
  else { id = uid(); state.students[id] = { cls: s.cls, name: s.name, dad: s.dad || '', mom: s.mom || '', note: s.note || '', subj: [], status: 'active' }; }
  const st = state.students[id], k = subjectOf(c.name); if (k && !st.subj.includes(k) && subjOK(st, k)) st.subj.push(k); st.status = 'active';
  c.sids = c.sids || []; if (c.sids.includes(id)) return false;
  c.sids.push(id); return true;
}
function parseLine(line) {
  const toks = line.split(/\t|,|，|\s{2,}|\s/).map(t => t.trim()).filter(Boolean);
  let cls = '', name = '', dad = '', mom = '', rest = [];
  for (const t of toks) {
    const p = t.replace(/-/g, '');
    const cm = t.match(/^([一二三四五六1-6])年([甲乙丙丁戊己庚辛壬癸]|[一二三四五六七八九十]|\d{1,2})班$/);
    if (!cls && /^\d{3}$/.test(t)) cls = t;
    else if (!cls && cm) { const g = '一二三四五六'.indexOf(cm[1]) + 1 || +cm[1]; const k = KLASS.indexOf(cm[2]) + 1 || '一二三四五六七八九十'.indexOf(cm[2]) + 1 || +cm[2]; cls = `${g}${String(k).padStart(2, '0')}`; }
    else if (/^0?9\d{8}$/.test(p) || /^0\d{7,9}$/.test(p)) { if (!dad) dad = normPhone(t); else if (!mom) mom = normPhone(t); else rest.push(t); }
    else if (!name && /[\u3400-\u9fff]/.test(t) && !/班$|年/.test(t)) name = t;
    else if (!/^\d{1,2}$/.test(t)) rest.push(t);
  }
  return name && cls ? { cls, name, dad, mom, note: rest.join(' ') } : null;
}
function cleanupOrphans() { const used = new Set(state.courses.flatMap(c => c.sids || [])); for (const id of Object.keys(state.students)) if (!used.has(id)) delete state.students[id]; }

$('editor').addEventListener('change', e => {
  const c = course(current); if (!c) return;
  const t = e.target;
  if (t.id && t.id.startsWith('f_')) {
    const k = t.id.slice(2); let v = t.value.trim();
    if (k === 'time') { v = normTime(v); t.value = v; c.parts = null; }
    if ((k === 'start' || k === 'end') && v) { const d = roc(v); if (d) { v = fmt(d); t.value = v; } }
    c[k] = v; persist(); renderList(); refresh(); return;
  }
  if (t.dataset.day) { c.days = ' 一二三四五六'.split('').filter(d => d.trim() && ($('editor').querySelector(`[data-day="${d}"]`)?.checked)); persist(); renderList(); refresh(); return; }
  const tr = t.closest('tr[data-sid]');
  if (tr && t.dataset.f) {
    const s = state.students[tr.dataset.sid]; let v = t.value.trim();
    if (t.dataset.f === 'dad' || t.dataset.f === 'mom') { v = normPhone(v); t.value = v; }
    s[t.dataset.f] = v; persist(); refresh(); return;
  }
  if (t.id === 'pickAll') { renderEditor(); return; }
  if (t.id === 'copyFrom' && t.value) {
    const src = course(t.value); let n = 0;
    for (const id of src.sids || []) if (!c.sids.includes(id)) { c.sids.push(id); n++; }
    persist(); renderList(); renderEditor(); refresh(); return;
  }
  if (t.id === 'n_name') {
    const m = t.value.match(/^(.+?)（(\d+)）$/);
    if (m) { const hit = findStudent(m[2], m[1]); if (hit) { t.value = m[1]; $('n_cls').value = hit[1].cls; $('n_dad').value = hit[1].dad; $('n_mom').value = hit[1].mom; $('n_note').value = hit[1].note; } }
  }
});
$('editor').addEventListener('click', e => {
  const c = course(current); if (!c) return;
  const t = e.target;
  if (t.dataset.rm) { c.sids = c.sids.filter(x => x !== t.dataset.rm); persist(); renderList(); renderEditor(); refresh(); }
  if (t.id === 'bStu') {
    const s = { cls: $('n_cls').value.trim(), name: $('n_name').value.trim().replace(/（\d+）$/, ''), dad: normPhone($('n_dad').value), mom: normPhone($('n_mom').value), note: $('n_note').value.trim() };
    if (!s.name) { $('n_name').focus(); return; }
    addStudent(c, s); persist(); renderList(); renderEditor(); refresh(); $('n_cls').focus();
  }
  if (t.id === 'bPaste') {
    let ok = 0, dup = 0, bad = [];
    for (const line of $('paste').value.split('\n')) { if (!line.trim()) continue; const s = parseLine(line); if (!s) { bad.push(line.trim()); continue; } addStudent(c, s) ? ok++ : dup++; }
    persist(); renderList(); renderEditor(); refresh();
    $('pasteMsg').textContent = `加入 ${ok} 位${dup ? `，${dup} 位原本就在班上` : ''}${bad.length ? `；看不懂 ${bad.length} 行：${bad.slice(0, 3).join(' / ')}` : ''}`;
  }
  if (t.id === 'bPickAllNew') { for (const x of $('editor').querySelectorAll('.pi:not(.dim) input')) x.checked = true; return; }
  if (t.id === 'bPick') {
    const ids = [...$('editor').querySelectorAll('.pi input:checked')].map(x => x.value);
    if (!ids.length) return;
    const k = subjectOf(c.name);
    for (const id of ids) { if (!c.sids.includes(id)) c.sids.push(id); const s = state.students[id]; if (k && !s.subj.includes(k) && subjOK(s, k)) s.subj.push(k); }
    persist(); renderList(); renderEditor(); refresh(); return;
  }
  if (t.id === 'bDup') {
    const n = JSON.parse(JSON.stringify(c)); n.id = uid(); n.name = c.name + '（複製）'; n.days = [];
    state.courses.push(n); current = n.id; persist(); renderList(); renderEditor(); refresh(); $('f_name').select();
  }
  if (t.id === 'bDel') {
    if (!confirm(`刪除「${sheetName(c)}」（${(c.sids || []).length} 位學生）？`)) return;
    state.courses = state.courses.filter(x => x !== c); current = state.courses[0]?.id || null;
    persist(); renderList(); renderEditor(); refresh();
  }
});
$('editor').addEventListener('keydown', e => { if (e.key === 'Enter' && e.target.closest('.addrow')) { e.preventDefault(); $('bStu').click(); } });

// ---------- 第 3 步：檢查與鐘點 ----------
function renderTable() {
  const tb = $('sessions').querySelector('tbody');
  tb.innerHTML = sessions.map((s, i) => `<tr>
    <td><input type="checkbox" data-i="${i}" data-k="on" ${s.on ? 'checked' : ''} aria-label="產生簽到表"></td>
    <td><b>${esc(s.c.name)}</b></td>
    <td>${s.wd}</td><td>${esc(s.c.teacher)}</td><td>${esc(s.c.room)}</td><td>${s.parts.length > 1 ? s.parts.map(p => `<div class="part">${esc(p.time)}</div>`).join('') : esc(s.c.time)}</td>
    <td>${s.c.students.length}</td>
    <td>${s.dates.length}${s.skipped.length ? `<div class="sub">略過 ${s.skipped.map(d => `${d.getUTCMonth() + 1}/${d.getUTCDate()}`).join('、')}</div>` : ''}</td>
    <td>${s.parts.map((p, j) => `<div class="part"><input type="number" min="1" max="9" value="${p.periods}" data-i="${i}" data-p="${j}" data-k="periods" aria-label="節數 ${esc(p.time)}"></div>`).join('')}</td>
    <td>${s.parts.map((p, j) => `<div class="part"><input type="number" min="0" step="1" value="${p.rate}" data-i="${i}" data-p="${j}" data-k="rate" aria-label="鐘點費 ${esc(p.time)}"></div>`).join('')}</td>
    <td class="num">${(s.dates.length * amt(s)).toLocaleString()}</td></tr>`).join('');
  const tot = sessions.filter(s => s.on).reduce((a, s) => a + s.dates.length * amt(s), 0);
  $('total').textContent = `合計 ${tot.toLocaleString()} 元（${sessions.filter(s => s.on).length} 張簽到表）`;
}
$('sessions').addEventListener('change', e => {
  const t = e.target, s = sessions[t.dataset.i]; if (!s) return;
  const src = s.c.src;
  if (t.dataset.k === 'on') { src.off = (src.off || []).filter(d => d !== s.wd); if (!t.checked) src.off.push(s.wd); }
  else { if (!src.parts) src.parts = JSON.parse(JSON.stringify(s.parts)); src.parts[+t.dataset.p][t.dataset.k] = Math.max(0, +t.value || 0); }
  persist(); refresh();
});
function refresh() {
  data = derive(); buildSessions(); renderTable();
  const nStu = data.courses.reduce((a, c) => a + c.students.length, 0);
  const homes = new Set(data.courses.flatMap(c => c.students.map(s => s.cls)));
  $('stats').innerHTML = `<b>${data.courses.length}</b> 個班 · <b>${nStu}</b> 人次 · <b>${Object.keys(state.students).length}</b> 位學生 · <b>${homes.size}</b> 個原班`;
  $('warn').innerHTML = data.warnings.length ? `<h3>請檢查（${data.warnings.length}）</h3><ul>${data.warnings.map(x => `<li>${esc(x)}</li>`).join('')}</ul>` : '<p class="ok">沒有發現資料問題。</p>';
  document.body.classList.toggle('loaded', data.courses.length > 0);
  const miss = Object.values(state.students).filter(s => s.status === 'active' && !s.dad && !s.mom).sort((a, b) => cmp(a.cls, b.cls) || cmp(a.name, b.name));
  $('telMissing').value = miss.length ? '班級\t姓名\t父電話\t母電話\n' + miss.map(s => `${s.cls}\t${s.name}\t\t`).join('\n') : '';
  $('telMissing').placeholder = '所有學生都有家長電話了。';
  $('telCnt').textContent = miss.length ? `（${miss.length} 位沒有電話）` : '（全部都有電話）';
  $('tabWarn').textContent = data.warnings.length ? ` (${data.warnings.length})` : '';
}
function renderAll() { renderSettings(); $('reshuffle').value = state.reshuffle || ''; renderRoster(); if (!course(current)) current = state.courses[0]?.id || null; renderList(); renderEditor(); refresh(); backupNote(); $('passLow').value = state.passLow || ''; $('passHigh').value = state.passHigh || ''; $('noEng').value = state.noEng ?? '123'; $('scYear').value = state.testYear || ''; $('scYear').placeholder = $('year').value || '115'; if (typeof renderConsent === 'function') renderConsent(); }

// ---------- 分頁 ----------
const TABS = ['set', 'stu', 'cls', 'chk', 'out'];
function showTab(t) {
  if (!TABS.includes(t)) t = 'set';
  for (const x of TABS) { $('p_' + x).hidden = x !== t; $('t_' + x).setAttribute('aria-selected', x === t); }
}
document.querySelector('nav').addEventListener('click', e => { const b = e.target.closest('[data-tab]'); if (b) { showTab(b.dataset.tab); try { localStorage.setItem('lh2_tab', b.dataset.tab); } catch (x) {} window.scrollTo(0, 0); } });

$('telMissing').addEventListener('focus', e => e.target.select());
$('bTel').addEventListener('click', () => {
  let ok = 0, none = [], bad = 0;
  const all = Object.values(state.students);
  for (const line of $('telPaste').value.split('\n')) {
    if (!line.trim() || /姓名/.test(line)) continue;
    const r = parseLine(line);
    if (!r) { bad++; continue; }
    if (!r.dad && !r.mom) continue;
    let hits = all.filter(s => s.name === r.name && s.cls === r.cls);
    if (!hits.length) hits = all.filter(s => s.name === r.name);
    if (hits.length !== 1) { none.push(`${r.cls} ${r.name}`); continue; }
    if (r.dad) hits[0].dad = r.dad; if (r.mom) hits[0].mom = r.mom; ok++;
  }
  persist(); renderEditor(); renderRoster(); refresh();
  $('telMsg').textContent = `已更新 ${ok} 位` + (none.length ? `；找不到或同名不只一位：${none.join('、')}` : '') + (bad ? `；看不懂 ${bad} 行` : '');
  if (ok && !none.length && !bad) $('telPaste').value = '';
});
