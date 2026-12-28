// 下載前預覽：先在記憶體裡產生檔案，顯示內容，按「下載」才存檔
// 這個檔案在瀏覽器裡執行，不會把資料傳到任何地方。
'use strict';
let pvFiles = [], pvWb = null;
const pvBody = $('pvBody');
const PV = () => ({ bRoll: makeRoll, bNotice: makeNotices, bSign: makeSignIn, bHome: makeHomeroom, bConsent: makeConsent }); // makeRoll 在 main.js，按下時才取

document.addEventListener('click', async e => {
  const id = e.target.dataset?.pv; if (!id) return;
  const btn = e.target, msg = id === 'bConsent' ? $('cnMsg') : $(id).nextElementSibling;
  if (id !== 'bConsent' && (!data || !data.courses.length)) { msg.textContent = '還沒有可以產生的班級，請先完成第 1～3 步。'; return; }
  btn.disabled = true; msg.textContent = '產生預覽中…'; CAPTURE = [];
  try { await PV()[id](); pvFiles = CAPTURE; }
  catch (err) { console.error(err); msg.textContent = '產生失敗：' + err.message; pvFiles = []; }
  finally { CAPTURE = null; btn.disabled = false; }
  if (!pvFiles.length) return;
  if (msg.textContent === '產生預覽中…') msg.textContent = '';
  $('pv').showModal(); showFile(0);
});
$('pvClose').addEventListener('click', () => $('pv').close());
$('pv').addEventListener('close', () => { pvBody.innerHTML = ''; pvWb = null; });
$('pvDl').addEventListener('click', async () => {
  for (const f of pvFiles) { save(f.blob, f.name); await new Promise(r => setTimeout(r, 400)); }
  $('pv').close();
});

function tabs(box, names, cur, onPick) {
  box.innerHTML = names.length > 1 ? names.map((n, i) => `<button type="button" role="tab" aria-selected="${i === cur}" data-i="${i}">${esc(n)}</button>`).join('') : '';
  box.onclick = e => { const i = e.target.dataset.i; if (i != null) onPick(+i); };
}
async function showFile(i) {
  const f = pvFiles[i];
  $('pvTitle').textContent = f.name;
  $('pvDl').textContent = pvFiles.length > 1 ? `下載全部（${pvFiles.length} 個檔）` : '下載';
  tabs($('pvFiles'), pvFiles.map(x => x.name), i, showFile);
  $('pvSheets').innerHTML = ''; pvBody.innerHTML = '<p class="hint">載入中…</p>';
  try {
    if (/\.docx$/i.test(f.name)) {
      $('pvNote').textContent = '版面是近似的預覽，實際以 Word 開啟為準';
      pvBody.innerHTML = '';
      await docxPreview.renderAsync(f.blob, pvBody, null, { inWrapper: true, ignoreLastRenderedPageBreak: true, experimental: true, useBase64URL: true });
    } else {
      $('pvNote').textContent = '只顯示內容與格線，列印版面以 Excel 開啟為準';
      pvWb = new ExcelJS.Workbook(); await pvWb.xlsx.load(await f.blob.arrayBuffer());
      showSheet(0);
    }
  } catch (err) { console.error(err); pvBody.innerHTML = `<p class="hint">這個檔案無法預覽（${esc(err.message)}），可以直接下載後打開。</p>`; }
}

// ---------- Excel 預覽 ----------
const colN = s => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
function cellVal(ws, addr, depth = 0) {
  const c = ws.getCell(addr), v = c.value;
  if (v && typeof v === 'object' && 'formula' in v) return v.result !== undefined && v.result !== null && typeof v.result !== 'object' ? v.result : evalF(ws, v.formula, depth);
  if (v && typeof v === 'object' && v.richText) return v.richText.map(x => x.text).join('');
  return v;
}
function evalF(ws, f, depth) {
  if (depth > 20) return '';
  let e = f.replace(/SUM\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)/g, (m, c1, r1, c2, r2) => {
    let t = 0;
    for (let r = +r1; r <= +r2; r++) for (let c = colN(c1); c <= colN(c2); c++) { const x = +cellVal(ws, ws.getCell(r, c).address, depth + 1); if (!isNaN(x)) t += x; }
    return t;
  });
  e = e.replace(/\$?([A-Z]+)\$?(\d+)/g, (m, c, r) => { const x = +cellVal(ws, `${c}${r}`, depth + 1); return isNaN(x) ? 0 : x; });
  if (!/^[\d+\-*/().\s]+$/.test(e)) return '=' + f;
  try { return Function(`return (${e})`)(); } catch (err) { return '=' + f; }
}
function fmtCell(c, v) {
  if (v instanceof Date) {
    const m = v.getUTCMonth() + 1, d = v.getUTCDate();
    return /aaa/.test(c.numFmt || '') ? `${m}/${d}(${'日一二三四五六'[v.getUTCDay()]})` : `${v.getUTCFullYear() - 1911}.${m}.${d}`;
  }
  if (typeof v === 'number') return Number.isInteger(v) ? v.toLocaleString('zh-TW') : String(Math.round(v * 100) / 100);
  return v == null ? '' : String(v);
}
function showSheet(si) {
  const sheets = pvWb.worksheets.filter(w => w.state !== 'hidden');
  tabs($('pvSheets'), sheets.map(w => w.name), si, showSheet);
  const ws = sheets[si];
  const merges = (ws.model.merges || []).map(m => { const [a, b] = m.split(':'); const p = x => { const t = x.match(/([A-Z]+)(\d+)/); return [+t[2], colN(t[1])]; }; return [...p(a), ...p(b)]; });
  const skip = new Set(), span = new Map();
  for (const [r1, c1, r2, c2] of merges) { span.set(`${r1},${c1}`, [r2 - r1 + 1, c2 - c1 + 1]); for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (r !== r1 || c !== c1) skip.add(`${r},${c}`); }
  const nr = ws.rowCount, nc = Math.max(ws.columnCount, ...merges.map(m => m[3]), 1);
  let h = `<table class="xs"><colgroup>${Array.from({ length: nc }, (_, i) => `<col style="width:${Math.round((ws.getColumn(i + 1).width || 9) * 7.5)}px">`).join('')}</colgroup>`;
  for (let r = 1; r <= Math.min(nr, 400); r++) {
    const row = ws.getRow(r);
    h += `<tr style="height:${Math.round((row.height || 18) * 1.33)}px">`;
    for (let c = 1; c <= nc; c++) {
      if (skip.has(`${r},${c}`)) continue;
      const cell = ws.getCell(r, c), sp = span.get(`${r},${c}`), f = cell.font || {}, al = cell.alignment || {}, bd = cell.border || {};
      const st = [`font-size:${Math.round((f.size || 11) * 1.25)}px`, f.bold ? 'font-weight:700' : '', `text-align:${al.horizontal === 'centerContinuous' ? 'center' : al.horizontal || (typeof cellVal(ws, cell.address) === 'number' ? 'right' : 'left')}`, `vertical-align:${al.vertical === 'middle' ? 'middle' : al.vertical || 'bottom'}`].filter(Boolean).join(';');
      const b = bd.top || bd.bottom || bd.left || bd.right ? ' class="b"' : '';
      h += `<td${b}${sp ? ` rowspan="${sp[0]}" colspan="${sp[1]}"` : ''} style="${st}">${esc(fmtCell(cell, cellVal(ws, cell.address)))}</td>`;
    }
    h += '</tr>';
  }
  pvBody.innerHTML = h + '</table>' + (nr > 400 ? `<p class="hint">（只顯示前 400 列）</p>` : '');
}
