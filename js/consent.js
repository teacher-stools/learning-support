// 測驗成績、報名表暨家長同意書（用你上傳的 Word 範本套印）
// 這個檔案在瀏覽器裡執行，不會把資料傳到任何地方。
'use strict';
const SC = [['國', '國語'], ['數', '數學'], ['英', '英語']];
const WILL = { '': '未回收', yes: '願意', morning: '只能早修', no: '不參加' };
const passLine = g => g >= 5 ? +(state.passHigh || 72) : +(state.passLow || 80);
function scoreInfo(s) {
  const out = {}, g = gradeOfStu(s);
  for (const [k] of SC) {
    if (!subjOK(s, k)) continue; // 這個年級沒有英語扶助
    const v = s.scores?.[k];
    if (v === '' || v == null || isNaN(+v)) continue;
    const p = s.pass?.[k];
    out[k] = { score: +v, pass: typeof p === 'boolean' ? p : +v >= passLine(g) };
  }
  return out;
}
const failedSubj = s => Object.entries(scoreInfo(s)).filter(([, x]) => !x.pass).map(([k]) => k);
const scoreText = s => Object.entries(scoreInfo(s)).map(([k, x]) => `${k}${x.score}${x.pass ? '' : '✗'}`).join(' ');

// 班級：203、二年丙班、2年3班 → 203
function toCls(t) {
  t = String(t ?? '').trim();
  if (/^\d{3}$/.test(t)) return t;
  const m = t.match(/^([一二三四五六1-6])年([甲乙丙丁戊己庚辛壬癸]|[一二三四五六七八九十]|\d{1,2})班?$/);
  if (!m) return '';
  const g = '一二三四五六'.indexOf(m[1]) + 1 || +m[1];
  const k = KLASS.indexOf(m[2]) + 1 || '一二三四五六七八九十'.indexOf(m[2]) + 1 || +m[2];
  return `${g}${String(k).padStart(2, '0')}`;
}

// ---------- 貼上測驗成績 ----------
$('noEng').addEventListener('change', e => {
  state.noEng = e.target.value.replace(/[^1-6]/g, ''); e.target.value = state.noEng;
  for (const s of Object.values(state.students)) fixSubj(s);
  persist(); renderRoster(); renderEditor(); refresh(); renderConsent();
});
for (const k of ['passLow', 'passHigh']) $(k).addEventListener('change', e => { state[k] = +e.target.value || ''; persist(); renderRoster(); refresh(); renderConsent(); });
// 欄位：有標題列就照標題對應；沒有就照「班級、座號、姓名、國語、數學、英語」（沒有座號也可以）
// 也認得學扶測驗報告：入學年度、班級、座號、新班級、新座號、姓名、各科分數與通過（Y／N）
function scoreCols(h) {
  const f = re => h.findIndex(x => re.test(x));
  const m = { cls: f(/^(原)?班級$|^班別$|^班$/), grade: f(/年級/), enroll: f(/入學年度|入學年/), seat: f(/^(原)?座號$|^座$/), name: f(/姓名/), ncls: f(/新班級|新班/), nseat: f(/新座號/) };
  const RE = { 國: /國/, 數: /數學|^數$/, 英: /英/ };
  SC.forEach(([k]) => { m[k] = h.findIndex(x => RE[k].test(x) && !/通過|結果|等第/.test(x)); m['p' + k] = h.findIndex(x => RE[k].test(x) && /通過/.test(x)); });
  return m.name >= 0 ? m : null;
}
$('scYear').addEventListener('change', e => { state.testYear = e.target.value.replace(/\D/g, ''); e.target.value = state.testYear; persist(false); });
// 測驗學年度：有填就用；沒填就從報告推算（報告裡最小的是二年級，一年級不考）＝最大入學年度＋1
let autoYear = 0;
const testYear = () => +(state.testYear || autoYear || 0);
function guessTestYear(text) {
  let idx = -1, max = 0;
  for (const line of text.split('\n')) {
    const c = line.includes('\t') ? line.split('\t').map(x => x.trim()) : line.trim().split(/\s+/);
    if (c.some(x => /姓名/.test(x))) { idx = c.findIndex(x => /入學年度|入學年/.test(x)); continue; }
    if (idx >= 0 && /^\d{2,3}$/.test(c[idx] || '')) max = Math.max(max, +c[idx]);
  }
  return max ? max + 1 : 0;
}
$('bScore').addEventListener('click', () => readScores());
function readScores() {
  let tested = 0, add = 0, upd = 0, passAll = 0, closed = 0, nxt = 0, map = null; const bad = [], gmap = new Map(), guess = [];
  autoYear = state.testYear ? 0 : guessTestYear($('scPaste').value);
  for (const line of $('scPaste').value.split('\n')) {
    if (!line.trim()) continue;
    const c = line.includes('\t') ? line.split('\t').map(x => x.trim()) : line.trim().split(/\s+/);
    if (c.filter(Boolean).length < 2) continue; // 標題列、空白列
    if (c.some(x => /姓名/.test(x))) { map = scoreCols(c); continue; }
    let cls = '', g = 0, seat, name, sc, ps = [], ncls = '', nseat = '';
    if (map) {
      const k = map.cls >= 0 ? c[map.cls] : '';
      if (map.grade >= 0) g = +String(c[map.grade]).replace(/\D/g, '') || '一二三四五六'.indexOf(String(c[map.grade])[0]) + 1;
      else if (map.enroll >= 0 && +c[map.enroll] && testYear()) { g = testYear() - +c[map.enroll] + 1; gmap.set(c[map.enroll], g); }
      cls = g && /^\d{1,2}$/.test(k) ? toCls(`${g}年${+k}班`) : toCls(k);
      if (!g && cls) g = +cls[0];
      seat = map.seat >= 0 ? c[map.seat] : ''; name = c[map.name];
      sc = SC.map(([k]) => map[k] >= 0 ? c[map[k]] : ''); ps = SC.map(([k]) => map['p' + k] >= 0 ? c[map['p' + k]] : '');
      if (map.ncls >= 0 && g && /^\d{1,2}$/.test(c[map.ncls] || '') && g < 6) { ncls = `${g + 1}${String(+c[map.ncls]).padStart(2, '0')}`; nseat = map.nseat >= 0 ? String(c[map.nseat] || '').replace(/\D/g, '') : ''; }
    } else {
      const hasSeat = /^\d{1,2}$/.test(c[1] ?? '');
      cls = toCls(c[0]); g = +cls[0] || 0; seat = hasSeat ? c[1] : ''; name = c[hasSeat ? 2 : 1]; sc = c.slice(hasSeat ? 3 : 2, (hasSeat ? 3 : 2) + 3);
    }
    seat = String(seat ?? '').replace(/\D/g, '').replace(/^0+(?=\d)/, ''); nseat = nseat.replace(/^0+(?=\d)/, ''); name = String(name ?? '').trim();
    if (!name || !(g >= 1 && g <= 6)) { bad.push(line.trim()); continue; }
    const scores = {}, pass = {};
    SC.forEach(([k], i) => {
      const v = String(sc[i] ?? '').trim(); scores[k] = v !== '' && !isNaN(+v) ? +v : '';
      const p = String(ps[i] ?? '').trim().toUpperCase(); if (scores[k] !== '' && (p === 'Y' || p === 'N')) pass[k] = p === 'Y';
    });
    tested++;
    // 找名冊裡的學生：班級＋姓名 → 同年級同名（原班級空白時）→ 姓名有「?」（匯出時無法顯示的字）
    let hit = cls ? findStudent(cls, name) : null;
    if (!hit) { const sameG = Object.entries(state.students).filter(([, x]) => gradeOfStu(x) === g && x.status !== 'grad');
      const re = new RegExp('^' + name.replace(/[.*+^${}()|[\]\\]/g, '\\$&').replace(/\?/g, '.') + '$');
      const cand = sameG.filter(([, x]) => (cls ? x.cls === cls : true) && re.test(x.name));
      const cand2 = cand.length ? cand : sameG.filter(([, x]) => x.name === name);
      if (cand2.length === 1 && (!cls || name.includes('?') || !cand.length)) { hit = cand2[0]; if (hit[1].name !== name) guess.push(`${name}→${hit[1].name}`); }
    }
    const probe = { cls: cls || `${g}00`, scores, pass }, info = scoreInfo(probe);
    const fail = Object.keys(info).filter(k => !info[k].pass), ok = Object.keys(info).filter(k => info[k].pass);
    if (!hit) {
      if (!fail.length) { passAll++; continue; }
      if (!cls) { bad.push(line.trim() + '（沒有原班級，名冊也找不到）'); tested--; continue; }
      const id = uid(); state.students[id] = { cls, name, seat, dad: '', mom: '', note: '', subj: [], status: 'active', scores: {}, will: '' }; hit = [id, state.students[id]]; add++;
    } else upd++;
    const s = hit[1];
    s.seat = seat || s.seat || ''; s.scores = scores; s.pass = pass; s.will = '';
    // 這次有考的科目照結果；沒考（未選考）的科目維持原本
    s.subj = SUBJS.filter(k => fail.includes(k) || (s.subj.includes(k) && !ok.includes(k)));
    if (ncls) { s.next = { cls: ncls, seat: nseat }; nxt++; }
    if (s.subj.length) s.status = 'active'; else if (s.status === 'active') { s.status = 'closed'; closed++; }
  }
  persist(); renderRoster(); renderEditor(); refresh(); renderConsent();
  $('scMsg').textContent = `讀到 ${tested} 位：新增 ${add} 位、更新 ${upd} 位` + (passAll ? `；${passAll} 位全部通過（不加入名冊）` : '') + (closed ? `；${closed} 位原本扶助中、這次全部通過 → 已結案` : '')
    + (gmap.size ? `。年級依測驗學年度 ${testYear()}${autoYear ? '（依報告自動判斷：最小的入學年度是二年級）' : ''} 推算：` + [...gmap].sort().map(([y, g]) => `${y} 入學→${GRADE[g - 1] || g}年級`).join('、') + '（不對請改「測驗學年度」再讀一次）' : '')
    + (nxt ? `；已記下 ${nxt} 位的新班級，升年級時會自動換班` : '') + (guess.length ? `；姓名有缺字，已對到：${guess.join('、')}` : '')
    + (bad.length ? `；看不懂 ${bad.length} 行：${bad.slice(0, 3).join(' / ')}` : '');
  if (!bad.length) $('scPaste').value = '';
}

// ---------- 同意書範本 ----------
const b64 = buf => { let s = ''; const a = new Uint8Array(buf); for (let i = 0; i < a.length; i += 0x8000) s += String.fromCharCode.apply(null, a.subarray(i, i + 0x8000)); return btoa(s); };
const unb64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
const newGrade = s => gradeOfStu(s); // 範本對應名冊上（測驗時）的年級
const gradesOf = t => [...new Set(String(t.grades || '').replace(/[^1-6]/g, '').split('').map(Number))];
function guessGrades(fname) {
  const m = fname.replace(/\d{3}學年度?/, '').match(/([1-6一二三四五六])\s*[~～\-至、]?\s*([1-6一二三四五六])?\s*年級/);
  if (!m) return '';
  const n = x => /\d/.test(x) ? +x : '一二三四五六'.indexOf(x) + 1;
  const a = n(m[1]), b = m[2] ? n(m[2]) : a;
  let out = ''; for (let g = Math.min(a, b); g <= Math.max(a, b); g++) out += g; return out; // 檔名的年級＝升上的新年級
}
// 使用中的範本：自己上傳的優先；內建範本只用在自己上傳的範本沒涵蓋的年級
function allTemplates() {
  const mine = state.templates || [], used = new Set(mine.flatMap(gradesOf));
  const bi = (typeof BUILTIN_TEMPLATES === 'undefined' ? [] : BUILTIN_TEMPLATES).filter(t => !gradesOf(t).some(g => used.has(g)));
  return [...mine, ...bi];
}
function renderConsent(list = true) {
  const box = $('tplList'); if (!box) return;
  state.templates = state.templates || [];
  if (list) box.innerHTML = allTemplates().map(t => t.builtin
    ? `<div class="tpl"><b>${esc(t.name)}</b><span class="sub">（內建）</span><span>適用年級 ${esc(t.grades)}</span></div>`
    : `<div class="tpl" data-id="${t.id}"><b>${esc(t.name)}</b><span class="sub">（自己上傳）</span>
    <label class="inl">適用年級 <input data-g value="${esc(t.grades)}" size="6" placeholder="3456" aria-label="適用年級"></label>
    <button type="button" class="x" data-tdel="${t.id}">移除</button></div>`).join('') || '<p class="hint">還沒有範本。請上傳 Word 範本（.docx）。</p>';
  const tg = Object.values(state.students).filter(s => s.status === 'active' && failedSubj(s).length);
  const byT = new Map(), none = [];
  for (const s of tg) { const t = allTemplates().find(x => gradesOf(x).includes(newGrade(s))); if (t) byT.set(t, (byT.get(t) || 0) + 1); else none.push(`${s.cls} ${s.name}`); }
  const noScore = Object.values(state.students).filter(s => s.status === 'active' && !Object.keys(scoreInfo(s)).length).length;
  $('cnInfo').innerHTML = `會產生 <b>${tg.length}</b> 份（扶助中、至少一科沒通過）` + [...byT].map(([t, n]) => `<br>・${esc(t.name)}：${n} 份`).join('')
    + (none.length ? `<br><span class="warnc">・沒有適用範本（請設定適用年級）：${esc(none.slice(0, 8).join('、'))}${none.length > 8 ? ` 等 ${none.length} 位` : ''}</span>` : '')
    + (noScore ? `<br><span class="sub">另有 ${noScore} 位扶助中的學生沒有測驗成績，不會產生同意書。</span>` : '');
}
$('tplFile').addEventListener('change', async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  if (!/\.docx$/i.test(f.name)) { $('cnMsg').textContent = '請上傳 .docx 檔（.doc 請先用 Word 另存為 .docx）。'; return; }
  try {
    const buf = await f.arrayBuffer(); const zip = await JSZip.loadAsync(buf);
    if (!zip.file('word/document.xml')) throw new Error('不是 Word 檔');
    state.templates = state.templates || [];
    const nt = { id: uid(), name: f.name.replace(/\.docx$/i, ''), grades: guessGrades(f.name), data: b64(buf) };
    // 同年級已經有自己上傳的範本：換成新的
    const old = state.templates.filter(t => gradesOf(t).some(g => gradesOf(nt).includes(g)));
    if (old.length && confirm(`用「${nt.name}」取代原本的「${old.map(t => t.name).join('、')}」？`)) state.templates = state.templates.filter(t => !old.includes(t));
    state.templates.push(nt);
    persist(); renderConsent();
    const { fields } = await inspectTemplate(state.templates[state.templates.length - 1]);
    const unknown = fields.filter(x => !(x in fieldValues({ cls: '201', name: '', scores: {} })));
    $('cnMsg').textContent = `已加入範本「${f.name}」，找到欄位：${fields.join('、') || '（沒有合併欄位）'}` + (unknown.length ? `。工具不認得的欄位會保留原樣：${unknown.join('、')}` : '');
  } catch (err) { console.error(err); $('cnMsg').textContent = '範本讀取失敗：' + err.message; }
});
$('tplList').addEventListener('change', e => { const t = state.templates.find(x => x.id === e.target.closest('.tpl')?.dataset.id); if (t && 'g' in e.target.dataset) { t.grades = e.target.value.replace(/[^1-6]/g, ''); e.target.value = t.grades; persist(); renderConsent(false); } });
$('tplList').addEventListener('click', e => { const id = e.target.dataset.tdel; if (id && confirm('移除這個範本？')) { state.templates = state.templates.filter(x => x.id !== id); persist(); renderConsent(); } });

// ---------- 套印 ----------
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
function fieldValues(s) {
  const g = gradeOfStu(s), k = +String(s.cls).slice(1), info = scoreInfo(s), v = {};
  v['姓名'] = s.name; v['年級'] = GRADE[g - 1] || ''; v['班級'] = KLASS[k - 1] || ''; v['座號'] = s.seat || '';
  v['班級名稱'] = classLabel(s.cls) || s.cls; v['新年級'] = GRADE[g] || ''; v['合格分數'] = String(passLine(g));
  for (const [key, label] of SC) {
    const x = info[key];
    const sc = x ? String(x.score) : '—', ps = x ? (x.pass ? '通過' : '未通過') : '（未選考）';
    for (const nm of [label, label === '國語' ? '國語文' : label, label === '英語' ? '英文' : label, label === '國語' ? '國文' : label]) { v[nm + '分數'] = sc; v[nm + '通過'] = ps; }
  }
  return v;
}
// 一個段落裡的合併欄位：依畫面上看到的 «名稱» 填值（範本的欄位代碼可能設錯）
function fillFields(root, vals, unknown, found) {
  const runs = [...root.getElementsByTagNameNS(W, 'r')];
  let depth = 0, cur = null;
  for (const r of runs) {
    if (!r.parentNode) continue;
    const fc = [...r.childNodes].find(n => n.localName === 'fldChar');
    const type = fc && fc.getAttributeNS(W, 'fldCharType');
    if (type === 'begin') { depth++; if (depth === 1) cur = { runs: [], instr: '', disp: '', dispRun: null, sep: false }; }
    if (!cur) continue;
    cur.runs.push(r);
    if (depth === 1 && !fc) {
      for (const n of r.childNodes) {
        if (n.localName === 'instrText' && !cur.sep) cur.instr += n.textContent;
        if (n.localName === 't' && cur.sep) { cur.disp += n.textContent; cur.dispRun = cur.dispRun || r; }
      }
    }
    if (type === 'separate' && depth === 1) cur.sep = true;
    if (type === 'end') {
      depth--;
      if (depth === 0) {
        const m = cur.disp.match(/«([^»]+)»/), isMerge = /MERGEFIELD/i.test(cur.instr);
        let text = cur.disp;
        if (isMerge && m) { found && found.add(m[1]); if (m[1] in vals) text = cur.disp.replace(m[0], vals[m[1]]); else unknown && unknown.add(m[1]); }
        if (isMerge || /«/.test(cur.disp)) {
          const doc = r.ownerDocument, nr = doc.createElementNS(W, 'w:r');
          const rp = (cur.dispRun || cur.runs[0]).getElementsByTagNameNS(W, 'rPr')[0];
          if (rp) nr.appendChild(rp.cloneNode(true));
          const t = doc.createElementNS(W, 'w:t'); t.setAttribute('xml:space', 'preserve'); t.textContent = text; nr.appendChild(t);
          cur.runs[0].parentNode.insertBefore(nr, cur.runs[0]);
          for (const x of cur.runs) x.parentNode && x.parentNode.removeChild(x);
        }
        cur = null;
      }
    }
  }
  for (const fs of [...root.getElementsByTagNameNS(W, 'fldSimple')]) {
    const disp = fs.textContent, m = disp.match(/«([^»]+)»/);
    if (!/MERGEFIELD/i.test(fs.getAttributeNS(W, 'instr') || '')) continue;
    if (m) { found && found.add(m[1]); if (!(m[1] in vals)) unknown && unknown.add(m[1]); }
    const ts = fs.getElementsByTagNameNS(W, 't');
    if (m && ts[0] && m[1] in vals) { ts[0].textContent = disp.replace(m[0], vals[m[1]]); for (const x of [...ts].slice(1)) x.textContent = ''; }
    while (fs.firstChild) fs.parentNode.insertBefore(fs.firstChild, fs);
    fs.parentNode.removeChild(fs);
  }
}
function pageBreakBefore(p) {
  const doc = p.ownerDocument;
  let pPr = [...p.childNodes].find(n => n.localName === 'pPr');
  if (!pPr) { pPr = doc.createElementNS(W, 'w:pPr'); p.insertBefore(pPr, p.firstChild); }
  if ([...pPr.childNodes].some(n => n.localName === 'pageBreakBefore')) return;
  const pb = doc.createElementNS(W, 'w:pageBreakBefore');
  const after = [...pPr.childNodes].filter(n => ['pStyle', 'keepNext', 'keepLines'].includes(n.localName)).pop();
  pPr.insertBefore(pb, after ? after.nextSibling : pPr.firstChild);
}
// 在段落裡刪掉符合的文字（文字可能被拆在好幾個 w:t 裡）
function dropLabel(root, re) {
  const ps = root.localName === 'p' ? [root] : [...root.getElementsByTagNameNS(W, 'p')];
  for (const p of ps) {
    const ts = [...p.getElementsByTagNameNS(W, 't')]; if (!ts.length) continue;
    const full = ts.map(t => t.textContent).join(''), m = full.match(re); if (!m) continue;
    let start = m.index, end = start + m[0].length, pos = 0;
    for (const t of ts) {
      const tx = t.textContent, a = pos, b = pos + tx.length; pos = b;
      if (b <= start || a >= end) continue;
      t.textContent = tx.slice(0, Math.max(0, start - a)) + tx.slice(Math.min(tx.length, end - a));
    }
  }
}
async function inspectTemplate(t) {
  const zip = await JSZip.loadAsync(unb64(t.data));
  const doc = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  const found = new Set(); fillFields(doc.documentElement, {}, null, found);
  return { fields: [...found] };
}
async function fillTemplate(t, list) {
  const zip = await JSZip.loadAsync(unb64(t.data));
  const doc = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
  const body = doc.getElementsByTagNameNS(W, 'body')[0];
  const kids = [...body.childNodes].filter(n => n.nodeType === 1);
  const sect = kids.find(n => n.localName === 'sectPr') || null;
  const content = kids.filter(n => n !== sect);
  for (const n of content) body.removeChild(n);
  const unknown = new Set();
  list.forEach((s, i) => {
    const copies = content.map(n => n.cloneNode(true));
    for (const c of copies) {
      for (const bm of [...c.getElementsByTagNameNS(W, 'bookmarkStart'), ...c.getElementsByTagNameNS(W, 'bookmarkEnd')]) bm.parentNode.removeChild(bm);
      const vals = { ...fieldValues(s), 座號: '' }; // 同意書一律不印座號
      fillFields(c, vals, unknown);
      dropLabel(c, /座號\s*[:：]\s*(?=姓名|$)/); // 連「座號:」一起拿掉
      body.insertBefore(c, sect);
    }
    if (i > 0) { const p = copies.find(n => n.localName === 'p') || copies[0].getElementsByTagNameNS(W, 'p')[0]; if (p) pageBreakBefore(p); }
  });
  for (const el of [...doc.getElementsByTagName('*')]) { el.removeAttribute('w14:paraId'); el.removeAttribute('w14:textId'); }
  zip.file('word/document.xml', new XMLSerializer().serializeToString(doc));
  const st = zip.file('word/settings.xml');
  if (st) zip.file('word/settings.xml', (await st.async('string')).replace(/<w:mailMerge>[\s\S]*?<\/w:mailMerge>/, ''));
  return { blob: await zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }), unknown };
}
async function makeConsent() {
  const tg = Object.values(state.students).filter(s => s.status === 'active' && failedSubj(s).length)
    .sort((a, b) => cmp(a.cls, b.cls) || (+a.seat || 99) - (+b.seat || 99) || cmp(a.name, b.name));
  if (!allTemplates().length) throw new Error('請先上傳同意書範本');
  let n = 0; const unknown = new Set();
  for (const t of allTemplates()) {
    const list = tg.filter(s => gradesOf(t).includes(newGrade(s)));
    if (!list.length) continue;
    const r = await fillTemplate(t, list);
    r.unknown.forEach(x => unknown.add(x));
    save(r.blob, `${t.name}_套印${list.length}份.docx`); n += list.length;
    await new Promise(res => setTimeout(res, 600));
  }
  if (!n) {
    const act = Object.values(state.students).filter(s => s.status === 'active'), scored = act.filter(s => Object.keys(scoreInfo(s)).length);
    if (!scored.length) throw new Error(`名冊裡還沒有學生有測驗成績。請先在左邊「① 貼上篩選測驗成績」上傳測驗報告（可以先下載範例檔試試看）${act.length ? `；目前名冊 ${act.length} 位扶助中的學生都沒有成績` : ''}`);
    if (!tg.length) throw new Error(`有成績的 ${scored.length} 位學生都通過了，沒有要發同意書的學生`);
    throw new Error(`有 ${tg.length} 位要發，但他們的年級（${[...new Set(tg.map(gradeOfStu))].sort().map(g => GRADE[g - 1]).join('、')}年級）沒有對應的範本，請檢查範本的「適用年級」`);
  }
  if (unknown.size) $('cnMsg').textContent = `提醒：範本裡有工具不認得的欄位，已保留原樣：${[...unknown].join('、')}`;
  return n;
}

// ---------- 上傳 Excel／CSV：讀成一行一筆（欄位用 Tab 分隔），放進對應的貼上框再執行 ----------
async function fileLines(f) {
  if (/\.xls$/i.test(f.name)) throw new Error('舊版 .xls 讀不了，請在 Excel「另存新檔」選 .xlsx 再上傳');
  if (/\.(csv|txt)$/i.test(f.name)) {
    let t = new TextDecoder('utf-8').decode(await f.arrayBuffer());
    if (t.includes('\uFFFD')) t = new TextDecoder('big5').decode(await f.arrayBuffer());
    return t.replace(/^\uFEFF/, '').split(/\r?\n/).map(l => l.includes('\t') ? l : l.split(',').map(x => x.replace(/^"|"$/g, '').trim()).join('\t'));
  }
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(await f.arrayBuffer());
  const sheets = wb.worksheets.filter(ws => ws.state !== 'hidden');
  const rowsOf = ws => { const out = []; ws.eachRow(r => { const v = []; for (let i = 1; i <= r.cellCount; i++) { const c = r.getCell(i); v.push(String(c.text ?? '').replace(/\s+/g, ' ').trim()); } if (v.some(Boolean)) out.push(v.join('\t')); }); return out; };
  const withHead = sheets.filter(ws => rowsOf(ws).slice(0, 10).some(l => /姓名/.test(l)));
  return (withHead.length ? withHead : sheets.slice(0, 1)).flatMap(rowsOf);
}
for (const [fid, ta, btn, msg] of [['scFile', 'scPaste', 'bScore', 'scMsg'], ['rpFile', 'rPaste', 'bRPaste', 'rpMsg'], ['ncFile', 'ncPaste', 'bNewCls', 'ncMsg'], ['telFile', 'telPaste', 'bTel', 'telMsg']]) {
  const el = $(fid); if (!el) continue;
  el.addEventListener('change', async e => {
    const f = e.target.files[0]; e.target.value = ''; if (!f) return;
    try {
      const lines = await fileLines(f);
      if (!lines.length) throw new Error('檔案裡沒有資料');
      $(ta).value = lines.join('\n'); $(btn).click();
      $(msg).textContent = `「${f.name}」${$(msg).textContent}`;
    } catch (err) { console.error(err); $(msg).textContent = '讀取失敗：' + err.message; }
  });
}

// ---------- 升年級後：整批更新新班級（重新編班的年級） ----------
$('bNewCls').addEventListener('click', () => {
  let map = null, upd = 0, same = 0; const miss = [], dup = [], bad = [];
  const pool = Object.values(state.students).filter(s => s.status !== 'grad');
  for (const line of $('ncPaste').value.split('\n')) {
    if (!line.trim()) continue;
    const c = line.includes('\t') ? line.split('\t').map(x => x.trim()) : line.trim().split(/\s+/);
    if (c.filter(Boolean).length < 2) continue; // 標題列、空白列
    if (c.some(x => /姓名/.test(x))) {
      const f = re => c.findIndex(x => re.test(x));
      map = { nw: f(/新班|編班後|^班級$|^班別$/), old: f(/原班|舊班|原就讀|編班前/), seat: f(/新座號|^座號$|座號/), name: f(/姓名/) };
      if (map.nw < 0) map = null; continue;
    }
    let nw, old = '', seat = '', name;
    if (map) { nw = toCls(c[map.nw]); old = map.old >= 0 ? toCls(c[map.old]) : ''; seat = map.seat >= 0 ? c[map.seat] : ''; name = c[map.name]; }
    else {
      const cl = c.map(toCls), idx = cl.map((x, i) => x ? i : -1).filter(i => i >= 0);
      if (idx.length >= 2) { old = cl[idx[0]]; nw = cl[idx[1]]; } else nw = cl[idx[0]] || '';
      name = c.find((x, i) => !idx.includes(i) && x && !/^\d+$/.test(x));
      seat = c.find((x, i) => !idx.includes(i) && /^\d{1,2}$/.test(x)) || '';
    }
    name = String(name ?? '').trim(); seat = String(seat ?? '').replace(/\D/g, '');
    if (!nw || !name) { bad.push(line.trim()); continue; }
    let cand = pool.filter(s => s.name === name);
    if (old) { const o = cand.filter(s => s.cls === old || s.cls === String(+old + 100)); if (o.length) cand = o; }
    if (cand.length > 1) { const r = cand.filter(s => s.recheck); if (r.length) cand = r; }
    if (cand.length > 1) { const g = cand.filter(s => gradeOfStu(s) === +nw[0]); if (g.length) cand = g; }
    if (!cand.length) { miss.push(name); continue; }
    if (cand.length > 1) { dup.push(`${name}（${cand.map(s => s.cls).join('、')}）`); continue; }
    const s = cand[0];
    if (s.cls === nw && !s.recheck) same++; else upd++;
    s.cls = nw; if (seat) s.seat = seat; delete s.recheck;
  }
  persist(); renderRoster(); renderEditor(); refresh();
  const left = pool.filter(s => s.recheck).length;
  $('ncMsg').textContent = `已更新 ${upd} 位的新班級` + (same ? `，${same} 位沒變` : '') + (miss.length ? `；名單上 ${miss.length} 位不在個案名冊（不用處理）` : '')
    + (dup.length ? `；同名無法判斷，請手動改：${dup.join('、')}` : '') + (bad.length ? `；看不懂 ${bad.length} 行：${bad.slice(0, 3).join(' / ')}` : '')
    + (left ? `。還有 ${left} 位黃色標示沒更新到，請在下方名冊手動改。` : '。重新編班的學生都更新好了。');
  if (!bad.length && !dup.length) $('ncPaste').value = '';
});
