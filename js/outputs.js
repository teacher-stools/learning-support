// 產生開課通知單、導師通知單、教師簽到表
// 這個檔案在瀏覽器裡執行，不會把資料傳到任何地方。
'use strict';
// ---------- shared ----------
const Y = () => $('year').value.trim(), S = () => $('sem').value.trim(), SCH = () => $('school').value.trim();
let CAPTURE = null; // 預覽時把要下載的檔案先收起來，不下載
function save(blob, name) {
  if (CAPTURE) { CAPTURE.push({ blob, name }); return; }
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}
function dateText(list) { // list of sessions of one course group
  const all = list.flatMap(s => s.dates).sort((a, b) => a - b);
  const days = [...new Set(list.map(s => s.wd))].sort((a, b) => WD.indexOf(a) - WD.indexOf(b)).join('、');
  if (!all.length) return `每週${days}`;
  return `${fmt(all[0])}～${fmt(all[all.length - 1])}，每週${days}`;
}
// group sheets that are really one course (same name/teacher/room/time) and merge students
function groups() {
  const g = new Map();
  for (const c of data.courses) {
    const k = [c.name, c.teacher, c.room, c.time].join('|');
    if (!g.has(k)) g.set(k, { name: c.name, teacher: c.teacher, room: c.room, time: c.time, sess: [], students: [] });
    const x = g.get(k);
    x.sess.push(...sessions.filter(s => s.c === c));
    for (const st of c.students) if (!x.students.some(y => y.name === st.name && y.cls === st.cls)) x.students.push(st);
  }
  return [...g.values()];
}
const D = () => window.docx;
const run = (text, o = {}) => new (D().TextRun)({ text, font: FONT, size: o.size || 28, bold: o.bold });
const para = (children, o = {}) => new (D().Paragraph)({ children: Array.isArray(children) ? children : [run(children, o)], alignment: o.align, spacing: { line: o.line || 276, lineRule: 'auto', after: o.after || 0, before: o.before || 0 }, indent: o.indent, tabStops: o.tabStops, pageBreakBefore: o.pageBreakBefore, keepNext: o.keepNext });
const PAGE = () => ({ page: { size: { width: 11906, height: 16838 }, margin: { top: 720, bottom: 720, left: 720, right: 720 } } });

// ---------- 開課通知單 ----------
async function makeNotices() {
  const { Document, Packer, Table, TableRow, TableCell, WidthType, BorderStyle, HeightRule, VerticalAlign, AlignmentType } = D();
  const items = [];
  for (const g of groups()) for (const st of g.students) items.push({ g, st });
  const mode = $('sort').value, cmp = (a, b) => String(a).localeCompare(String(b), 'zh-Hant', { numeric: true });
  const SUBJ = ['國', '數', '英'];
  const subj = name => (String(name).match(/國|數|英/) || [String(name).replace(/^[一二三四五六]/, '').replace(/[A-Z早午晚]+$/g, '')])[0];
  if (mode === 'home') items.sort((a, b) => cmp(a.st.cls, b.st.cls));
  if (mode === 'subject') items.sort((a, b) => {
    const x = SUBJ.indexOf(subj(a.g.name)), y = SUBJ.indexOf(subj(b.g.name));
    return (x < 0 ? 99 : x) - (y < 0 ? 99 : y) || cmp(subj(a.g.name), subj(b.g.name)) || cmp(a.st.cls[0], b.st.cls[0]) || cmp(a.g.name, b.g.name) || cmp(a.st.cls, b.st.cls);
  });
  const note = $('notice').value.trim().split('\n');
  const line = () => ({ style: BorderStyle.SINGLE, size: 4, color: '000000' });
  const b = { top: line(), bottom: line(), left: line(), right: line() };
  // 「●」＋全形空格＝兩個字寬（14 pt 標楷體：280 × 2 = 560），第二行縮排同寬，文字對齊
  const BI = { indent: { left: 560, hanging: 560 } };
  const dot = () => [run('●　')];
  const bullet = (label, val) => para([...dot(), run(label), run(val)], BI);
  // 注意事項：換行的文字對齊在「注意事項：」後面（全形字 280、半形 140 twip）
  const noteText = note.join(''), lab = (noteText.match(/^[^：:]{1,8}[：:]/) || [''])[0];
  const labW = [...lab].reduce((w, ch) => w + (ch.charCodeAt(0) > 255 ? 280 : 140), 0);
  const noteP = () => para([...dot(), run(noteText)], { indent: { left: 560 + labW, hanging: 560 + labW } });
  const row = ({ g, st }) => new TableRow({
    cantSplit: true, height: { value: 3780, rule: HeightRule.ATLEAST },
    children: [new TableCell({
      borders: b, width: { size: 10456, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER,
      margins: { left: 160, right: 160, top: 60, bottom: 60 },
      children: [
        para(`${Y()}學年度 第${S()}學期學習扶助開課通知`, { bold: true, size: 32, align: AlignmentType.CENTER }),
        para([run(`${st.label}  `), run(st.name, { bold: true }), run(`  參與${Y()}學年度第${S()}學期學扶課程「${g.name}」班`)], { indent: { firstLine: 280 } }),
        bullet('地點：', g.room), bullet('授課教師：', tch(g.teacher)), bullet('上課日期：', dateText(g.sess)), bullet('上課時間：', g.time),
        noteP(),
      ],
    })],
  });
  // 依科目時，每個科目從新的一頁開始
  const parts = [];
  for (const it of items) {
    const k = mode === 'subject' ? subj(it.g.name) : '';
    if (!parts.length || parts[parts.length - 1].k !== k) parts.push({ k, items: [] });
    parts[parts.length - 1].items.push(it);
  }
  const doc = new Document({ sections: parts.map(pt => ({ properties: PAGE(), children: [new Table({ width: { size: 10456, type: WidthType.DXA }, columnWidths: [10456], rows: pt.items.map(row) })] })) });
  save(await Packer.toBlob(doc), `${Y()}-${S() === '一' ? 1 : 2}學習扶助開課通知單.docx`);
  return items.length;
}

// ---------- 導師通知單 ----------
async function makeHomeroom() {
  const { Document, Packer, Table, TableRow, TableCell, WidthType, BorderStyle, VerticalAlign, AlignmentType, ShadingType } = D();
  const byClass = new Map();
  for (const g of groups()) for (const st of g.students) {
    if (!byClass.has(st.cls)) byClass.set(st.cls, { label: st.label, rows: [] });
    byClass.get(st.cls).rows.push({ st, g });
  }
  const order = [...byClass.keys()].sort((a, b) => a.localeCompare(b, 'zh-Hant', { numeric: true }));
  const line = () => ({ style: BorderStyle.SINGLE, size: 4, color: '000000' });
  const b = { top: line(), bottom: line(), left: line(), right: line() };
  const W = [1500, 1300, 4000, 2056, 1600]; // 13 pt 時「每週三、四 08：05~08：45」放得下一行
  const cell = (t, i, o = {}) => new TableCell({ borders: b, width: { size: W[i], type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, margins: { left: 60, right: 60, top: 50, bottom: 50 }, shading: o.head ? { type: ShadingType.CLEAR, fill: 'E8E8E8', color: 'auto' } : undefined, rowSpan: o.span, children: [].concat(t).map((x, k) => para(x, { size: k ? 22 : 26, bold: o.head, align: AlignmentType.CENTER, line: 240 })) });
  const blocks = [];
  // 每班包在一個不能分割的外框列（無框線）裡：一頁放得下就接著放，放不下 Word 會自動整班移到下一頁
  const none = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const nob = { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none };
  order.forEach((cls, idx) => {
    const { label, rows } = byClass.get(cls);
    const children = [];
    rows.sort((x, y) => x.st.name.localeCompare(y.st.name, 'zh-Hant') || WD.indexOf(x.g.sess[0]?.wd) - WD.indexOf(y.g.sess[0]?.wd));
    const names = [...new Set(rows.map(r => r.st.name))];
    children.push(para(`${SCH()}${Y()}學年度第${S()}學期學習扶助課程　導師通知單`, { bold: true, size: 28, align: AlignmentType.CENTER, after: 80 }));
    children.push(para([run(`${label}導師您好：`, { bold: true, size: 24 }), run(`貴班共有 ${names.length} 位學生參加本學期學習扶助課程（如下表），上課日請協助提醒學生準時前往上課教室。若學生請假，請告知授課教師，謝謝！`, { size: 24 })], { after: 100 }));
    const trs = [new TableRow({ tableHeader: true, children: ['學生姓名', '課程', '上課時間', '上課地點', '授課教師'].map((t, i) => cell(t, i, { head: true })) })];
    for (const nm of names) {
      const mine = rows.filter(r => r.st.name === nm);
      mine.forEach((r, j) => {
        const days = [...new Set(r.g.sess.map(s => s.wd))].join('、');
        const all = r.g.sess.flatMap(s => s.dates).sort((a, b) => a - b);
        const cells = [cell(r.g.name, 1), cell([`每週${days} ${r.g.time}`, all.length ? `${fmt(all[0])}～${fmt(all[all.length - 1])}` : ''], 2), cell(r.g.room, 3), cell(tch(r.g.teacher), 4)];
        if (j === 0) cells.unshift(cell(nm, 0, { span: mine.length }));
        trs.push(new TableRow({ cantSplit: true, children: cells }));
      });
    }
    children.push(new Table({ width: { size: 10456, type: WidthType.DXA }, columnWidths: W, rows: trs }));
    children.push(para(idx < order.length - 1 ? '- - - - - - - - - - - - - - - - - - - - - - - - ✂ - - - - - - - - - - - - - - - - - - - - - - - -' : '', { size: 18, align: AlignmentType.CENTER, before: 160, after: 160 }));
    blocks.push(new TableRow({ cantSplit: true, children: [new TableCell({ borders: nob, width: { size: 10466, type: WidthType.DXA }, margins: { left: 0, right: 0, top: 0, bottom: 0 }, children })] }));
  });
  const doc = new Document({ sections: [{ properties: PAGE(), children: [new Table({ borders: nob, width: { size: 10466, type: WidthType.DXA }, columnWidths: [10466], rows: blocks })] }] });
  save(await Packer.toBlob(doc), `${Y()}-${S() === '一' ? 1 : 2}學習扶助導師通知單.docx`);
  return order.length;
}

// ---------- 教師簽到表 ----------
async function makeSignIn() {
  const wb = new ExcelJS.Workbook();
  const font = { name: '標楷體', size: 14 };
  const thin = { style: 'thin' }, box = { top: thin, left: thin, bottom: thin, right: thin };
  const center = { horizontal: 'center', vertical: 'middle', wrapText: true };
  const list = sessions.filter(s => s.on).sort((a, b) => WD.indexOf(a.wd) - WD.indexOf(b.wd) || (a.c.tm?.start ?? 0) - (b.c.tm?.start ?? 0));
  // 總名單
  const sum = wb.addWorksheet('總名單', { pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true, margins: { left: 0.3, right: 0.3, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 } } });
  sum.columns = [4.5, 34, 12.5, 11, 16, 18, 7, 7, 11].map(width => ({ width }));
  sum.mergeCells('A1:I1');
  sum.getCell('A1').value = `${Y()}學年度第${S()}學期【學習扶助開班一覽表】`;
  sum.getCell('A1').font = { ...font, size: 16, bold: true }; sum.getCell('A1').alignment = center; sum.getRow(1).height = 26;
  sum.addRow(['編號', '上課起訖日', '班級名稱', '授課教師', '教室地點', '上課時間', '次數', '總節數', '鐘點費']);
  list.forEach((s, i) => {
    const r = i + 3;
    sum.addRow([i + 1, s.dates.length ? `${fmtW(s.dates[0])}~${fmtW(s.dates[s.dates.length - 1])}` : '', s.c.name, s.c.teacher, s.c.room, s.c.time, s.dates.length, { formula: `G${r}*${per(s)}`, result: s.dates.length * per(s) }, { formula: `G${r}*(${s.parts.map(p => p.periods + '*' + p.rate).join('+')})`, result: s.dates.length * amt(s) }]);
  });
  const lastSum = list.length + 2;
  sum.addRow(['總計', '', '', '', '', '', { formula: `SUM(G3:G${lastSum})` }, { formula: `SUM(H3:H${lastSum})` }, { formula: `SUM(I3:I${lastSum})` }]);
  sum.mergeCells(`A${lastSum + 1}:F${lastSum + 1}`);
  for (let r = 2; r <= lastSum + 1; r++) { const row = sum.getRow(r); row.height = 26; for (let c = 1; c <= 9; c++) { const x = row.getCell(c); x.font = { ...font, size: 12, bold: r === 2 || r === lastSum + 1 }; x.alignment = center; x.border = box; } }
  for (let r = 3; r <= lastSum + 1; r++) sum.getRow(r).getCell(9).numFmt = '#,##0';
  // per sheet
  const used = new Set(['總名單']);
  for (const s of list) {
    let nm = `${s.c.name}(${s.wd})-${s.c.teacher}`.replace(/[\[\]:*?\/\\]/g, '').slice(0, 31);
    for (let k = 2; used.has(nm); k++) nm = nm.slice(0, 28) + '_' + k;
    used.add(nm);
    const ws = wb.addWorksheet(nm, { pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true, margins: { left: 0.5, right: 0.5, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 } } });
    ws.columns = [6.6, 16, 18.9, 9.1, 7, 8.6, 18].map(width => ({ width }));
    ws.mergeCells('A1:G1'); ws.mergeCells('A2:G2');
    ws.getCell('A1').value = `${SCH()}${Y()}學年度第${S()}學期學習扶助課程教師簽到表`;
    ws.getCell('A1').font = { ...font, size: 16, bold: true }; ws.getCell('A1').alignment = center;
    ws.getCell('A2').value = `授課班級：${s.c.name}　授課教師：${s.c.teacher}　授課教室：${s.c.room}`;
    ws.getCell('A2').font = font; ws.getCell('A2').alignment = { horizontal: 'left', vertical: 'middle' };
    ws.addRow(['編號', '日期', '授課時間', '鐘點/節', '節數', '小計', '教師簽到']);
    const n = s.parts.length;
    s.dates.forEach((d, i) => {
      const r0 = 4 + i * n;
      s.parts.forEach((p, j) => { const r = r0 + j; ws.addRow([j ? null : i + 1, j ? null : d, p.time, p.rate, p.periods, { formula: `D${r}*E${r}`, result: p.rate * p.periods }, '']); });
      if (n > 1) { ws.mergeCells(`A${r0}:A${r0 + n - 1}`); ws.mergeCells(`B${r0}:B${r0 + n - 1}`); }
    });
    const last = s.dates.length * n + 3;
    ws.addRow(['總計', '', '', '', { formula: `SUM(E4:E${last})`, result: per(s) * s.dates.length }, { formula: `SUM(F4:F${last})`, result: amt(s) * s.dates.length }, '']);
    ws.mergeCells(`A${last + 1}:D${last + 1}`);
    for (let r = 1; r <= last + 1; r++) {
      const row = ws.getRow(r); row.height = 39.95;
      if (r < 3) continue;
      for (let c = 1; c <= 7; c++) { const x = row.getCell(c); x.font = { ...font, bold: r === 3 || r === last + 1 }; x.alignment = center; x.border = box; }
      if (r > 3 && r <= last) row.getCell(2).numFmt = 'm/d\\(aaa\\)';
    }
  }
  const buf = await wb.xlsx.writeBuffer();
  save(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `${Y()}-${S() === '一' ? 1 : 2}教師簽到表.xlsx`);
  return list.length;
}

