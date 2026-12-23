// 測驗成績、報名表暨家長同意書（用你上傳的 Word 範本套印）
// 這個檔案在瀏覽器裡執行，不會把資料傳到任何地方。
'use strict';
const SC = [['國', '國語'], ['數', '數學'], ['英', '英語']];
const WILL = { '': '未回收', yes: '願意', morning: '只能早修', no: '不參加' };
const passLine = g => g >= 5 ? +(state.passHigh || 72) : +(state.passLow || 80);
function scoreInfo(s) {
  const out = {}, g = gradeOfStu(s);
  for (const [k] of SC) {
    const v = s.scores?.[k];
    if (v === '' || v == null || isNaN(+v)) continue;
    out[k] = { score: +v, pass: +v >= passLine(g) };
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
for (const k of ['passLow', 'passHigh']) $(k).addEventListener('change', e => { state[k] = +e.target.value || ''; persist(); renderRoster(); refresh(); renderConsent(); });
// 欄位：有標題列就照標題對應；沒有就照「班級、座號、姓名、國語、數學、英語」（沒有座號也可以）
function scoreCols(h) {
  const f = re => h.findIndex(x => re.test(x));
  const m = { cls: f(/^班級|班別|^班$/), grade: f(/年級/), seat: f(/座號|座/), name: f(/姓名/) };
  const RE = { 國: /國/, 數: /數學|^數$/, 英: /英/ };
  SC.forEach(([k]) => { m[k] = h.findIndex(x => RE[k].test(x) && !/通過|結果|等第/.test(x)); });
  return m.name >= 0 ? m : null;
}
$('bScore').addEventListener('click', () => {
  let tested = 0, add = 0, upd = 0, passAll = 0, closed = 0, map = null; const bad = [];
  for (const line of $('scPaste').value.split('\n')) {
    if (!line.trim()) continue;
    const c = line.includes('\t') ? line.split('\t').map(x => x.trim()) : line.trim().split(/\s+/);
    if (c.some(x => /姓名/.test(x))) { map = scoreCols(c); continue; }
    let cls, seat, name, sc;
    if (map) {
      cls = map.grade >= 0 && map.cls >= 0 && /^\d{1,2}$/.test(c[map.cls]) ? toCls(`${c[map.grade]}年${c[map.cls]}班`) : toCls(c[map.cls]);
      seat = map.seat >= 0 ? c[map.seat] : ''; name = c[map.name]; sc = SC.map(([k]) => map[k] >= 0 ? c[map[k]] : '');
    } else {
      const hasSeat = /^\d{1,2}$/.test(c[1] ?? '');
      cls = toCls(c[0]); seat = hasSeat ? c[1] : ''; name = c[hasSeat ? 2 : 1]; sc = c.slice(hasSeat ? 3 : 2, (hasSeat ? 3 : 2) + 3);
    }
    seat = String(seat ?? '').replace(/\D/g, ''); name = String(name ?? '').trim();
    if (!cls || !name) { bad.push(line.trim()); continue; }
    const scores = {}; SC.forEach(([k], i) => { const v = String(sc[i] ?? '').trim(); scores[k] = v !== '' && !isNaN(+v) ? +v : ''; });
    tested++;
    let hit = findStudent(cls, name);
    const fail = failedSubj({ cls, scores });
    if (!hit) {
      if (!fail.length) { passAll++; continue; }
      const id = uid(); state.students[id] = { cls, name, seat, dad: '', mom: '', note: '', subj: [], status: 'active', scores: {}, will: '' }; hit = [id, state.students[id]]; add++;
    } else upd++;
    const s = hit[1];
    s.seat = seat || s.seat || ''; s.scores = scores; s.subj = fail; s.will = '';
    if (fail.length) s.status = 'active'; else if (s.status === 'active') { s.status = 'closed'; closed++; }
  }
  persist(); renderRoster(); renderEditor(); refresh(); renderConsent();
  $('scMsg').textContent = `讀到 ${tested} 位：新增 ${add} 位、更新 ${upd} 位` + (passAll ? `；${passAll} 位全部通過（不加入名冊）` : '') + (closed ? `；${closed} 位原本扶助中、這次全部通過 → 已結案` : '') + (bad.length ? `；看不懂 ${bad.length} 行：${bad.slice(0, 3).join(' / ')}` : '');
  if (!bad.length) $('scPaste').value = '';
});

// ---------- 同意書範本 ----------
const b64 = buf => { let s = ''; const a = new Uint8Array(buf); for (let i = 0; i < a.length; i += 0x8000) s += String.fromCharCode.apply(null, a.subarray(i, i + 0x8000)); return btoa(s); };
const unb64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
const newGrade = s => gradeOfStu(s) + 1; // 測驗在 5～6 月，名冊是舊年級；範本照升上的新年級
const gradesOf = t => [...new Set(String(t.grades || '').replace(/[^1-6]/g, '').split('').map(Number))];
function guessGrades(fname) {
  const m = fname.replace(/\d{3}學年度?/, '').match(/([1-6一二三四五六])\s*[~～\-至、]?\s*([1-6一二三四五六])?\s*年級/);
  if (!m) return '';
  const n = x => /\d/.test(x) ? +x : '一二三四五六'.indexOf(x) + 1;
  const a = n(m[1]), b = m[2] ? n(m[2]) : a;
  let out = ''; for (let g = Math.min(a, b); g <= Math.max(a, b); g++) out += g; return out; // 檔名的年級＝升上的新年級
}
function renderConsent() {
  const box = $('tplList'); if (!box) return;
  state.templates = state.templates || [];
  box.innerHTML = state.templates.map(t => `<div class="tpl" data-id="${t.id}"><b>${esc(t.name)}</b>
    <label class="inl">適用年級 <input data-g value="${esc(t.grades)}" size="6" placeholder="3456" aria-label="適用年級"></label>
    <button type="button" class="x" data-tdel="${t.id}">移除</button></div>`).join('') || '<p class="hint">還沒有範本。請上傳 Word 範本（.docx）。</p>';
  const tg = Object.values(state.students).filter(s => s.status === 'active' && failedSubj(s).length);
  const byT = new Map(), none = [];
  for (const s of tg) { const t = state.templates.find(x => gradesOf(x).includes(newGrade(s))); if (t) byT.set(t, (byT.get(t) || 0) + 1); else none.push(`${s.cls} ${s.name}`); }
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
    state.templates.push({ id: uid(), name: f.name.replace(/\.docx$/i, ''), grades: guessGrades(f.name), data: b64(buf) });
    persist(); renderConsent();
    const { fields } = await inspectTemplate(state.templates[state.templates.length - 1]);
    const unknown = fields.filter(x => !(x in fieldValues({ cls: '201', name: '', scores: {} })));
    $('cnMsg').textContent = `已加入範本「${f.name}」，找到欄位：${fields.join('、') || '（沒有合併欄位）'}` + (unknown.length ? `。工具不認得的欄位會保留原樣：${unknown.join('、')}` : '');
  } catch (err) { console.error(err); $('cnMsg').textContent = '範本讀取失敗：' + err.message; }
});
$('tplList').addEventListener('change', e => { const t = state.templates.find(x => x.id === e.target.closest('.tpl')?.dataset.id); if (t && 'g' in e.target.dataset) { t.grades = e.target.value.replace(/[^1-6]/g, ''); e.target.value = t.grades; persist(); renderConsent(); } });
$('tplList').addEventListener('click', e => { const id = e.target.dataset.tdel; if (id && confirm('移除這個範本？')) { state.templates = state.templates.filter(x => x.id !== id); persist(); renderConsent(); } });

// ---------- 套印 ----------
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
function fieldValues(s) {
  const g = gradeOfStu(s), k = +String(s.cls).slice(1), info = scoreInfo(s), v = {};
  v['姓名'] = s.name; v['年級'] = GRADE[g - 1] || ''; v['班級'] = KLASS[k - 1] || ''; v['座號'] = s.seat || '';
  v['班級名稱'] = classLabel(s.cls) || s.cls; v['新年級'] = GRADE[g] || ''; v['合格分數'] = String(passLine(g));
  for (const [key, label] of SC) {
    const x = info[key];
    const sc = x ? String(x.score) : '—', ps = x ? (x.pass ? '通過' : '未通過') : '（未施測）';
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
      fillFields(c, fieldValues(s), unknown);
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
  if (!(state.templates || []).length) throw new Error('請先上傳同意書範本');
  let n = 0; const unknown = new Set();
  for (const t of state.templates) {
    const list = tg.filter(s => gradesOf(t).includes(newGrade(s)));
    if (!list.length) continue;
    const r = await fillTemplate(t, list);
    r.unknown.forEach(x => unknown.add(x));
    save(r.blob, `${t.name}_套印${list.length}份.docx`); n += list.length;
    await new Promise(res => setTimeout(res, 600));
  }
  if (!n) throw new Error('沒有要發同意書的學生（需要有測驗成績、至少一科沒通過，且年級有對應的範本）');
  if (unknown.size) $('cnMsg').textContent = `提醒：範本裡有工具不認得的欄位，已保留原樣：${[...unknown].join('、')}`;
  return n;
}
