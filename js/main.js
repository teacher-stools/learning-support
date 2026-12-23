// 產生學生點名單、下載按鈕、啟動
// 這個檔案在瀏覽器裡執行，不會把資料傳到任何地方。
'use strict';

// ---------- 學生點名單（含開班一覽表） ----------
async function makeRoll() {
  const wb = new ExcelJS.Workbook();
  const thin = { style: 'thin' }, box = { top: thin, left: thin, bottom: thin, right: thin };
  const center = { horizontal: 'center', vertical: 'middle', wrapText: true };
  const range = list => { const all = list.flatMap(s => s.dates).sort((a, b) => a - b); return all.length ? `${fmtW(all[0])}~${fmtW(all[all.length - 1])}` : ''; };
  // 開班一覽表兩種排法：依年級、依星期
  const grade = n => '一二三四五六'.indexOf(String(n)[0]);
  const byGrade = [...sessions].sort((a, b) => grade(a.c.name) - grade(b.c.name) || cmp(a.c.name, b.c.name) || WD.indexOf(a.wd) - WD.indexOf(b.wd));
  const byDay = [...sessions].sort((a, b) => WD.indexOf(a.wd) - WD.indexOf(b.wd) || a.c.tm.start - b.c.tm.start || cmp(a.c.name, b.c.name));
  for (const [title, list] of [['總表 (年級)', byGrade], ['總表(日)', byDay]]) {
    const ws = wb.addWorksheet(title, { pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1, horizontalCentered: true, margins: { left: 0.24, right: 0.24, top: 0.24, bottom: 0.24, header: 0.2, footer: 0.2 } } });
    ws.columns = [4.5, 34.9, 12.5, 11, 16.1, 20].map(width => ({ width }));
    ws.mergeCells('A1:F2');
    ws.getCell('A1').value = `${Y()}學年度第${S()}學期【學習扶助開班一覽表】`;
    ws.getCell('A1').font = { name: '標楷體', size: 16, bold: true }; ws.getCell('A1').alignment = center;
    ws.getRow(3).values = ['', '上課起訖日', '班級名稱', '授課教師', '教室地點', '上課時間'];
    list.forEach((s, i) => { ws.getRow(4 + i).values = [i + 1, range([s]), s.c.name, s.c.teacher, s.c.room, s.c.time]; });
    for (let r = 3; r < 4 + list.length; r++) { const row = ws.getRow(r); row.height = 30; for (let c = 1; c <= 6; c++) { const x = row.getCell(c); x.font = { name: '標楷體', size: 14, bold: r === 3 }; x.alignment = center; x.border = box; } }
  }
  // 每班一頁
  const used = new Set(wb.worksheets.map(w => w.name));
  const foot = '*每次上課前請確實點名；若學生未到課，請立即聯繫班級導師或家長確認學生行蹤，以維護學生安全。\n*下課後請務必帶領學生至校門口，確認家長接送，或引導學生返回課後照顧班，待學生安全完成交接後，教師始可離開。';
  const list = [...data.courses].sort((a, b) => grade(a.name) - grade(b.name) || cmp(a.name, b.name) || WD.indexOf(a.days[0]) - WD.indexOf(b.days[0]));
  for (const c of list) {
    let nm = c.sheet.replace(/[\[\]:*?\/\\]/g, '').slice(0, 31);
    for (let k = 2; used.has(nm); k++) nm = nm.slice(0, 28) + '_' + k;
    used.add(nm);
    const ws = wb.addWorksheet(nm, { pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 1, margins: { left: 0.24, right: 0.24, top: 0.55, bottom: 0.55, header: 0.3, footer: 0.3 } } });
    ws.columns = [5.9, 6.6, 9.1, 16.6, 16.6, 20.8, 6.6, 6.6, 6.6, 6.6, 6.6, 6.6, 6.6, 6.6, 6.6, 6.6].map(width => ({ width }));
    ws.mergeCells('A1:P1'); ws.mergeCells('A2:P2');
    ws.getCell('A1').value = `${SCH()}${Y()}學年度第${S()}學期學習扶助課程學生點名單`;
    ws.getCell('A1').font = { name: '標楷體', size: 16, bold: true }; ws.getCell('A1').alignment = center;
    ws.getCell('A2').value = `授課班級：${c.name}　授課教師：${c.teacher}　授課教室：${c.room}　上課起迄日：${range(sessions.filter(s => s.c === c))}　上課時間${c.time}`;
    ws.getCell('A2').font = { name: '標楷體', size: 13 }; ws.getCell('A2').alignment = { horizontal: 'left', vertical: 'middle' };
    ws.getRow(3).values = ['編號', '班級', '姓名', '父', '母', '備註'];
    const n = Math.max(10, c.students.length + 2);
    for (let i = 0; i < n; i++) { const s = c.students[i]; ws.getRow(4 + i).values = [i + 1, s ? (/^\d+$/.test(s.cls) ? +s.cls : s.cls) : null, s?.name ?? null, s?.dad ?? null, s?.mom ?? null, s?.note || null]; }
    for (let r = 1; r < 4 + n; r++) {
      const row = ws.getRow(r); row.height = 35.1; if (r < 3) continue;
      for (let k = 1; k <= 6; k++) { const x = row.getCell(k); x.font = { name: '標楷體', size: 13, bold: r === 3 }; x.alignment = center; x.border = box; }
      for (const k of [4, 5]) row.getCell(k).numFmt = '@';
    }
    const fr = 4 + n + 1;
    ws.mergeCells(`A${fr}:P${fr + 2}`);
    ws.getCell(`A${fr}`).value = foot; ws.getCell(`A${fr}`).font = { name: '標楷體', size: 14 }; ws.getCell(`A${fr}`).alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    for (let r = fr; r <= fr + 2; r++) ws.getRow(r).height = 16.5;
  }
  const buf = await wb.xlsx.writeBuffer();
  save(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `${Y()}-${S() === '一' ? 1 : 2}學生點名單.xlsx`);
  return data.courses.length;
}

for (const [id, fn, unit] of [['bRoll', makeRoll, '個班的點名單（含開班一覽表）'], ['bNotice', makeNotices, '張通知單'], ['bSign', makeSignIn, '張簽到表'], ['bHome', makeHomeroom, '個班的導師通知單']]) {
  $(id).addEventListener('click', async () => {
    const btn = $(id), msg = btn.nextElementSibling;
    if (!data || !data.courses.length) { msg.textContent = '還沒有可以產生的班級，請先完成第 1～3 步。'; return; }
    btn.disabled = true; msg.textContent = '產生中…';
    try { const n = await fn(); msg.textContent = `已下載，共 ${n} ${unit}` + (data.warnings.length ? `。提醒：第 4 步還有 ${data.warnings.length} 個待檢查項目` : ''); }
    catch (e) { console.error(e); msg.textContent = '產生失敗：' + e.message; }
    btn.disabled = false;
  });
}

$('bConsent').addEventListener('click', async () => {
  const btn = $('bConsent'); btn.disabled = true; $('cnMsg').textContent = '產生中…';
  try { const n = await makeConsent(); if (!$('cnMsg').textContent.startsWith('提醒')) $('cnMsg').textContent = `已下載，共 ${n} 份同意書`; else $('cnMsg').textContent += `（已下載 ${n} 份）`; }
  catch (e) { console.error(e); $('cnMsg').textContent = '產生失敗：' + e.message; }
  btn.disabled = false;
});

// ---------- 啟動 ----------
renderAll(); renderConsent();
let tab = 'set'; try { tab = localStorage.getItem('lh2_tab') || (state.courses.length ? 'cls' : 'set'); } catch (e) {}
showTab(tab);
