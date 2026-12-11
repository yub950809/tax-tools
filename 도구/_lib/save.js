// 작성기 공용 저장 도구: 같은 내용(report)을 엑셀(.xlsx) 또는 PDF로 내려받기
// report = { title, subtitle, meta:[[이름, 값]], tables:[{ heading, head:[...], rows:[[...]], bold:[행번호], money:[열번호] }], notes:[...] }
// 라이브러리(ExcelJS·jsPDF·html2canvas)는 버튼을 누를 때 한 번만 불러와요.
(function () {
  const BASE = (document.currentScript && document.currentScript.src || '').replace(/[^/]*$/, '');
  const loaded = {};
  const load = f => loaded[f] || (loaded[f] = new Promise((ok, no) => {
    const s = document.createElement('script'); s.src = BASE + f; s.onload = ok; s.onerror = () => no(new Error(f + '를 불러오지 못했어요'));
    document.head.appendChild(s);
  }));
  const won = n => (typeof n === 'number') ? Math.round(n).toLocaleString('ko-KR') : (n == null ? '' : String(n));
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
  const safe = s => String(s).replace(/[\\/:*?"<>|]/g, '').replace(/\s+/g, ' ').trim();

  function download(blob, name) {
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  }

  async function xlsx(r, name) {
    if (!window.ExcelJS) await load('exceljs.min.js');
    const wb = new ExcelJS.Workbook(), ws = wb.addWorksheet('결과');
    const F = { name: '맑은 고딕', size: 10 }, thin = { style: 'thin', color: { argb: 'FFC9D1CE' } }, box = { top: thin, left: thin, bottom: thin, right: thin };
    const ncol = Math.max(2, ...r.tables.map(t => t.head.length));
    ws.columns = Array.from({ length: ncol }, (_, i) => ({ width: i === 0 ? 30 : 17 }));
    let row = 1;
    const put = (vals, style) => { const R = ws.getRow(row++); vals.forEach((v, i) => { const c = R.getCell(i + 1); c.value = v; Object.assign(c, style || {}); if (!c.font) c.font = F; }); return R; };
    ws.mergeCells(row, 1, row, ncol); put([r.title]).getCell(1).font = { name: F.name, size: 14, bold: true };
    if (r.subtitle) { ws.mergeCells(row, 1, row, ncol); put([r.subtitle]).getCell(1).font = { ...F, color: { argb: 'FF5F6B68' } }; }
    put([`작성일 ${today()}`]).getCell(1).font = { ...F, color: { argb: 'FF5F6B68' } };
    row++;
    if (r.meta && r.meta.length) {
      put(['입력한 내용']).getCell(1).font = { ...F, bold: true, size: 11 };
      r.meta.forEach(([k, v]) => { const R = put([k, v]); R.getCell(1).border = box; R.getCell(2).border = box; R.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F4F3' } };
        if (typeof v === 'number') R.getCell(2).numFmt = '#,##0'; R.getCell(2).alignment = { horizontal: typeof v === 'number' ? 'right' : 'left' }; });
      row++;
    }
    for (const t of r.tables) {
      if (t.heading) put([t.heading]).getCell(1).font = { ...F, bold: true, size: 11 };
      const H = put(t.head); t.head.forEach((_, i) => { const c = H.getCell(i + 1); c.font = { ...F, bold: true }; c.border = box;
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE5F1ED' } }; c.alignment = { horizontal: i ? 'center' : 'left', wrapText: true }; });
      t.rows.forEach((vals, k) => { const R = put(vals); const bold = (t.bold || []).includes(k);
        vals.forEach((v, i) => { const c = R.getCell(i + 1); c.border = box; c.font = { ...F, bold };
          if (typeof v === 'number') { c.numFmt = '#,##0'; c.alignment = { horizontal: 'right' }; } else c.alignment = { wrapText: true, vertical: 'top' }; }); });
      row++;
    }
    (r.notes || []).forEach(n => { ws.mergeCells(row, 1, row, ncol); const R = put(['※ ' + n]); R.getCell(1).font = { ...F, color: { argb: 'FF5F6B68' } };
      R.getCell(1).alignment = { wrapText: true, vertical: 'top' }; R.height = 15 * Math.max(1, Math.ceil(n.length / 60)); });
    ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
    download(new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), safe(name) + '.xlsx');
  }

  function html(r) {
    const tbl = t => `${t.heading ? `<h3>${esc(t.heading)}</h3>` : ''}<table class="data${t.head.length > 6 ? ' wide' : ''}"><thead><tr>${t.head.map((h, i) => `<th${i ? ' class="n"' : ''}>${esc(h)}</th>`).join('')}</tr></thead>
      <tbody>${t.rows.map((vals, k) => `<tr${(t.bold || []).includes(k) ? ' class="b"' : ''}>${vals.map(v => `<td${typeof v === 'number' ? ' class="n"' : ''}>${esc(won(v))}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
    return `<div class="rp">
      <h1>${esc(r.title)}</h1>${r.subtitle ? `<p class="sub">${esc(r.subtitle)}</p>` : ''}<p class="sub">작성일 ${today()} · 세무 실습 자료실</p>
      ${r.meta && r.meta.length ? `<h3>입력한 내용</h3><table class="kv">${r.meta.map(([k, v]) => `<tr><th>${esc(k)}</th><td>${esc(won(v))}</td></tr>`).join('')}</table>` : ''}
      ${r.tables.map(tbl).join('')}
      ${(r.notes || []).length ? `<div class="notes">${r.notes.map(n => `<p>※ ${esc(n)}</p>`).join('')}</div>` : ''}
    </div>`;
  }
  const CSS = `.rp{width:740px;padding:36px 40px;background:#fff;color:#1b2422;font:13px/1.55 "IBM Plex Sans KR","Apple SD Gothic Neo","Malgun Gothic",sans-serif}
    .rp h1{font-size:22px;margin:0 0 4px}.rp .sub{margin:0;color:#5f6b68;font-size:12px}.rp h3{font-size:14px;margin:18px 0 6px}
    .rp table{width:100%;border-collapse:collapse}.rp th,.rp td{border:1px solid #c9d1ce;padding:5px 8px;text-align:left;vertical-align:top}
    .rp thead th{background:#e5f1ed;font-weight:700}.rp .n{text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}
    .rp tr.b td{font-weight:700;background:#f6f8f7}.rp table.data td,.rp table.data th{white-space:nowrap}.rp table.data.wide{font-size:11.5px}.rp table.data.wide td,.rp table.data.wide th{padding:5px 6px}.rp table.kv th{width:38%;background:#f1f4f3;font-weight:500}
    .rp .notes{margin-top:16px;color:#5f6b68;font-size:11.5px}.rp .notes p{margin:0 0 4px}`;

  async function pdf(r, name) {
    if (!window.html2canvas) await load('html2canvas.min.js');
    if (!window.jspdf) await load('jspdf.umd.min.js');
    const host = document.createElement('div');
    host.style.cssText = 'position:fixed;left:-10000px;top:0;z-index:-1';
    host.innerHTML = `<style>${CSS}</style>` + html(r);
    document.body.appendChild(host);
    try {
      if (document.fonts && document.fonts.ready) await document.fonts.ready;
      const canvas = await html2canvas(host.querySelector('.rp'), { scale: 2, backgroundColor: '#ffffff', logging: false });
      const { jsPDF } = window.jspdf, doc = new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });
      const W = 210, H = 297, M = 12, k = canvas.width / W;          // k: mm → 캔버스 픽셀
      const rp = host.querySelector('.rp'), top = rp.getBoundingClientRect().top, sc = canvas.width / rp.offsetWidth;
      const cuts = [...rp.querySelectorAll('tr, h1, h3, .sub, .notes p')].map(e => Math.round((e.getBoundingClientRect().bottom - top) * sc)).sort((a, b) => a - b);
      for (let y = 0, page = 0; y < canvas.height - 2; page++) {
        const room = Math.floor((page ? H - M * 2 : H - M) * k);       // 이 쪽에 들어갈 높이
        let end = y + room;
        if (end < canvas.height) { const c = cuts.filter(v => v > y + 40 && v <= end).pop(); if (c) end = c; } else end = canvas.height;
        const part = document.createElement('canvas'); part.width = canvas.width; part.height = end - y;
        const g = part.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, part.width, part.height);
        g.drawImage(canvas, 0, y, canvas.width, part.height, 0, 0, canvas.width, part.height);
        if (page) doc.addPage();
        doc.addImage(part.toDataURL('image/jpeg', 0.92), 'JPEG', 0, page ? M : 0, W, part.height / k);
        y = end;
      }
      download(doc.output('blob'), safe(name) + '.pdf');
    } finally { host.remove(); }
  }

  // 버튼 묶음: <div data-save></div> 자리에 [엑셀로 저장][PDF로 저장] 버튼과 안내를 그려 줌
  function buttons(el, getReport, getName) {
    el.innerHTML = `<div class="save-row"><button type="button" class="save-b" data-t="xlsx">엑셀로 저장</button><button type="button" class="save-b" data-t="pdf">PDF로 저장</button></div><p class="save-msg" role="status"></p>`;
    const msg = el.querySelector('.save-msg');
    el.addEventListener('click', async e => {
      const b = e.target.closest('.save-b'); if (!b) return;
      const t = b.dataset.t, r = getReport(); if (!r) { msg.textContent = '먼저 계산할 내용을 입력해 주세요.'; return; }
      const name = getName(t); b.disabled = true; msg.textContent = t === 'pdf' ? 'PDF를 만드는 중이에요…' : '엑셀을 만드는 중이에요…';
      try { await (t === 'pdf' ? pdf : xlsx)(r, name); msg.innerHTML = `저장했어요: <b>${esc(safe(name))}.${t}</b> · 보통 <b>다운로드</b> 폴더에 있어요.`; }
      catch (err) { msg.textContent = '저장 중 문제가 생겼어요: ' + err.message; }
      finally { b.disabled = false; }
    });
  }
  const STYLE = document.createElement('style');
  STYLE.textContent = `.save-row{display:flex;gap:8px;flex-wrap:wrap}.save-b{flex:1 1 140px;min-height:46px;border-radius:10px;border:1px solid var(--accent,#1f6b5c);background:var(--accent,#1f6b5c);color:#fff;font:inherit;font-weight:700;cursor:pointer}
    .save-b[data-t=pdf]{background:transparent;color:var(--accent,#1f6b5c)}.save-b:disabled{opacity:.6;cursor:wait}.save-b:focus-visible{outline:3px solid var(--accent,#1f6b5c);outline-offset:2px}
    .save-msg{margin:8px 0 0;font-size:13.5px;color:var(--muted,#5f6b68);min-height:1em}
    @media (prefers-color-scheme:dark){:root:not([data-theme=light]) .save-b[data-t=xlsx]{color:#0f1413}}:root[data-theme=dark] .save-b[data-t=xlsx]{color:#0f1413}`;
  document.head.appendChild(STYLE);

  window.Save = { xlsx, pdf, buttons, download, load };
})();
