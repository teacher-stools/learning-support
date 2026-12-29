// 個案學生名冊
// 這個檔案在瀏覽器裡執行，不會把資料傳到任何地方。
'use strict';

// ---------- 個案學生名冊 ----------
const SUBJS = ['國', '數', '英'];
const SUBJ_NAME = { 國: '國語', 數: '數學', 英: '英語' };
const STATUS = { active: '扶助中', closed: '已結案', grad: '已畢業' };
const subjectOf = name => (String(name).match(/國|數|英/) || [''])[0];
const gradeOfCourse = name => '一二三四五六'.indexOf(String(name)[0]) + 1;
const gradeOfStu = s => +String(s.cls)[0] || 0;
// 沒有英語扶助的年級（名冊上的年級），預設一～三年級
const noEngSet = st => new Set(String(st.noEng ?? '123').replace(/[^1-6]/g, '').split('').map(Number));
// 有英語測驗成績的（例如三年級考了英語，升四年級要上）不擋
const subjOK = (s, k) => !(k === '英' && noEngSet(state).has(gradeOfStu(s)) && typeof s.scores?.英 !== 'number');
const fixSubj = s => { s.subj = (s.subj || []).filter(k => subjOK(s, k)); };
// 舊資料補上科目、狀態：依學生參加的班推出科目
function normalize(st) {
  for (const [id, s] of Object.entries(st.students || {})) {
    if (!Array.isArray(s.subj)) s.subj = [...new Set(st.courses.filter(c => (c.sids || []).includes(id)).map(c => subjectOf(c.name)).filter(Boolean))];
    if (!STATUS[s.status]) s.status = 'active';
    if (!s.scores) s.scores = {};
    if (s.will == null) s.will = '';
    if (s.seat == null) s.seat = '';
  }
  if (st.reshuffle == null) st.reshuffle = '35';
  if (!Array.isArray(st.templates)) st.templates = [];
  if (st.noEng == null) st.noEng = '123';
  const ne = noEngSet(st);
  for (const s of Object.values(st.students || {})) if (ne.has(gradeOfStu(s)) && typeof s.scores?.英 !== 'number') s.subj = s.subj.filter(k => k !== '英');
  return st;
}
normalize(state);
const coursesOf = id => state.courses.filter(c => (c.sids || []).includes(id));

let rf = { g: '', s: '', st: 'active', q: '', w: '' }; // 名冊篩選
function renderRoster() {
  const rows = Object.entries(state.students)
    .filter(([, s]) => (!rf.g || gradeOfStu(s) === +rf.g) && (!rf.s || s.subj.includes(rf.s) || (rf.s === '-' && !s.subj.length)) && (!rf.st || s.status === rf.st) && (!rf.q || (s.name + s.cls + s.note).includes(rf.q)) && (!rf.w || (rf.w === '-' ? !s.will : s.will === rf.w)))
    .sort((a, b) => cmp(a[1].cls, b[1].cls) || cmp(a[1].name, b[1].name));
  const all = Object.values(state.students);
  $('rStats').innerHTML = `共 <b>${all.length}</b> 位：扶助中 <b>${all.filter(s => s.status === 'active').length}</b>・已結案 ${all.filter(s => s.status === 'closed').length}・已畢業 ${all.filter(s => s.status === 'grad').length}　｜　目前顯示 ${rows.length} 位`;
  $('roster').querySelector('tbody').innerHTML = rows.map(([id, s]) => {
    const cs = coursesOf(id).map(c => c.name);
    return `<tr data-sid="${id}" class="${s.recheck ? 'recheck' : ''}">
      <td><input data-f="cls" value="${esc(s.cls)}" size="4" aria-label="班級">${s.recheck ? '<div class="sub warnc">升級後重新編班，請確認</div>' : ''}</td>
      <td><input data-f="seat" value="${esc(s.seat || '')}" size="2" aria-label="座號"></td>
      <td><input data-f="name" value="${esc(s.name)}" size="6" aria-label="姓名"></td>
      <td><input data-f="dad" value="${esc(s.dad)}" size="11" aria-label="父電話"></td>
      <td><input data-f="mom" value="${esc(s.mom)}" size="11" aria-label="母電話"></td>
      <td class="subjs">${SUBJS.map(k => subjOK(s, k) ? `<label><input type="checkbox" data-subj="${k}" ${s.subj.includes(k) ? 'checked' : ''}>${k}</label>` : `<label class="off" title="${GRADE[gradeOfStu(s) - 1] || ''}年級沒有英語扶助"><input type="checkbox" disabled>${k}</label>`).join('')}</td>
      <td class="sub nowrap">${esc(scoreText(s)) || '—'}</td>
      <td><select data-f="will" aria-label="同意書回條" class="${s.will === 'no' ? 'warnc' : ''}">${Object.entries(WILL).map(([k, v]) => `<option value="${k}" ${(s.will || '') === k ? 'selected' : ''}>${v}</option>`).join('')}</select></td>
      <td><select data-f="status" aria-label="狀態">${Object.entries(STATUS).map(([k, v]) => `<option value="${k}" ${s.status === k ? 'selected' : ''}>${v}</option>`).join('')}</select></td>
      <td><input data-f="note" value="${esc(s.note)}" size="10" aria-label="備註"></td>
      <td class="sub">${esc(cs.join('、')) || '—'}</td>
      <td><button type="button" class="x" data-del="${id}" aria-label="刪除 ${esc(s.name)}">刪除</button></td></tr>`;
  }).join('') || '<tr><td colspan="12" class="hint">沒有符合條件的學生。</td></tr>';
}
for (const [id, k] of [['rfG', 'g'], ['rfS', 's'], ['rfSt', 'st'], ['rfQ', 'q'], ['rfW', 'w']]) $(id).addEventListener('input', e => { rf[k] = e.target.value.trim(); renderRoster(); });
$('roster').addEventListener('change', e => {
  const t = e.target, tr = t.closest('tr[data-sid]'); if (!tr) return;
  const s = state.students[tr.dataset.sid];
  if (t.dataset.subj) { s.subj = SUBJS.filter(k => tr.querySelector(`[data-subj="${k}"]`)?.checked); }
  else if (t.dataset.f) {
    let v = t.value.trim();
    if (t.dataset.f === 'dad' || t.dataset.f === 'mom') { v = normPhone(v); t.value = v; }
    if (t.dataset.f === 'cls') delete s.recheck;
    s[t.dataset.f] = v;
    if (t.dataset.f === 'cls') fixSubj(s);
  }
  persist(); refresh(); renderList(); renderEditor();
  if (t.dataset.f === 'status' || t.dataset.f === 'cls' || t.dataset.f === 'will') renderRoster();
  renderConsent();
});
$('roster').addEventListener('click', e => {
  const id = e.target.dataset.del; if (!id) return;
  const s = state.students[id], cs = coursesOf(id);
  if (!confirm(`從名冊刪除「${s.cls} ${s.name}」？${cs.length ? `\n他也會從這些班移除：${cs.map(c => c.name).join('、')}` : ''}\n\n（只是通過了的話，建議把狀態改成「已結案」，資料會保留。）`)) return;
  for (const c of cs) c.sids = c.sids.filter(x => x !== id);
  delete state.students[id]; persist(); renderRoster(); renderList(); renderEditor(); refresh();
});

// 整批貼上測驗結果
$('bRPaste').addEventListener('click', () => {
  const subj = SUBJS.filter(k => $('rp_' + k).checked);
  const seen = new Set(); let added = 0, upd = 0, bad = [];
  for (const line of $('rPaste').value.split('\n')) {
    if (!line.trim() || /姓名/.test(line)) continue;
    const r = parseLine(line);
    if (!r) { bad.push(line.trim()); continue; }
    let hit = findStudent(r.cls, r.name);
    if (!hit) { const id = uid(); state.students[id] = { cls: r.cls, name: r.name, dad: r.dad, mom: r.mom, note: r.note, subj: [], status: 'active' }; hit = [id, state.students[id]]; added++; }
    else upd++;
    const s = hit[1]; seen.add(hit[0]);
    if (r.dad) s.dad = r.dad; if (r.mom) s.mom = r.mom; if (r.note && !s.note) s.note = r.note;
    for (const k of subj) if (!s.subj.includes(k) && subjOK(s, k)) s.subj.push(k);
    if (subj.length) s.status = 'active';
  }
  let passed = 0;
  if ($('rpPass').checked && subj.length) {
    const grades = new Set([...seen].map(id => gradeOfStu(state.students[id])));
    for (const [id, s] of Object.entries(state.students)) {
      if (seen.has(id) || s.status !== 'active' || !grades.has(gradeOfStu(s))) continue;
      const before = s.subj.length; s.subj = s.subj.filter(k => !subj.includes(k));
      if (s.subj.length < before) { passed++; if (!s.subj.length) s.status = 'closed'; }
    }
  }
  persist(); renderRoster(); renderEditor(); refresh();
  $('rpMsg').textContent = `新增 ${added} 位、更新 ${upd} 位${subj.length ? `，標記需扶助：${subj.map(k => SUBJ_NAME[k]).join('、')}` : ''}${passed ? `；名單外 ${passed} 位標為這科已通過` : ''}${bad.length ? `；看不懂 ${bad.length} 行：${bad.slice(0, 3).join(' / ')}` : ''}`;
  if (!bad.length) $('rPaste').value = '';
});

// 升年級
$('reshuffle').addEventListener('change', e => { state.reshuffle = e.target.value.replace(/[^1-6一二三四五六]/g, ''); e.target.value = state.reshuffle; persist(false); });
$('bPromote').addEventListener('click', () => {
  const rs = new Set([...String(state.reshuffle || '')].map(ch => /\d/.test(ch) ? +ch : '一二三四五六'.indexOf(ch) + 1));
  const act = Object.values(state.students).filter(s => s.status !== 'grad');
  if (!act.length) return;
  if (!confirm(`升年級（新學年用，一年只按一次）：\n・所有學生的班級 +100（例如 203 → 303）\n・六年級改為「已畢業」\n・升上${[...rs].map(g => GRADE[g - 1]).join('、') || '（無）'}年級的學生會標示「請確認新班級」\n\n建議先匯出備份。確定要升年級嗎？`)) return;
  let n = 0, chk = 0, auto = 0;
  for (const s of act) {
    const m = String(s.cls).match(/^(\d)(\d{2})$/); if (!m) continue;
    const g = +m[1] + 1;
    if (g > 6) { s.status = 'grad'; continue; }
    if (s.next?.cls && +s.next.cls[0] === g) { s.cls = s.next.cls; if (s.next.seat) s.seat = s.next.seat; delete s.next; n++; auto++; continue; } // 測驗報告有新班級
    s.cls = `${g}${m[2]}`; n++;
    if (rs.has(g)) { s.recheck = true; chk++; }
  }
  persist(); renderRoster(); renderEditor(); refresh();
  $('rMsg').textContent = `已升年級：${n} 位${auto ? `（${auto} 位依測驗報告的新班級直接換班）` : ''}${chk ? `，其中 ${chk} 位要確認新班級（黃色標示，改好班級後標示會消失）` : ''}。`;
});

// 開班編輯器裡的「從名冊勾選」
function pickerHTML(c) {
  const g = gradeOfCourse(c.name), sj = subjectOf(c.name), showAll = $('pickAll')?.checked;
  const cand = Object.entries(state.students)
    .filter(([id, s]) => s.status === 'active' && s.will !== 'no' && !(c.sids || []).includes(id) && (showAll || ((!g || gradeOfStu(s) === g) && (!sj || s.subj.includes(sj)))))
    .map(x => [...x, coursesOf(x[0]).filter(y => sj && subjectOf(y.name) === sj)])
    .sort((a, b) => (a[2].length > 0) - (b[2].length > 0) || cmp(a[1].cls, b[1].cls) || cmp(a[1].name, b[1].name));
  const label = `${g ? GRADE[g - 1] + '年級' : ''}${sj ? SUBJ_NAME[sj] : ''}`;
  return `<div class="pick">
    <div class="phead"><b>從名冊勾選學生</b><span class="sub">${showAll ? '顯示所有扶助中的學生' : `名冊中「${esc(label || '扶助中')}」需扶助、還沒在這班的學生`}</span>
      <label class="inl"><input type="checkbox" id="pickAll" ${showAll ? 'checked' : ''}> 顯示全部年級、科目</label></div>
    ${cand.length ? `<div class="plist">${cand.map(([id, s, same]) => {
      return `<label class="pi${same.length ? ' dim' : ''}"><input type="checkbox" value="${id}"> ${esc(s.cls)} ${esc(s.name)}${s.will === 'morning' ? '<span class="sub warnc">只能早修</span>' : ''}${same.length ? `<span class="sub">已在 ${esc(same.map(x => x.name).join('、'))}</span>` : ''}</label>`;
    }).join('')}</div>
    <div class="erow"><button type="button" id="bPickAllNew">全選還沒排班的</button><button type="button" id="bPick">加入勾選的學生</button></div>`
    : `<p class="hint">${Object.keys(state.students).length ? '沒有符合的學生。可以勾「顯示全部年級、科目」，或到「個案名冊」新增。' : '名冊還是空的。先到「個案名冊」貼上測驗結果，或在下方直接輸入。'}</p>`}
  </div>`;
}
