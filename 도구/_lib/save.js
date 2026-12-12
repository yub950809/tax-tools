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

  // 여러 문서를 한 파일에: { kind:'bundle', parts:[report, ...] } — 엑셀은 문서마다 탭 하나, PDF는 문서마다 새 쪽
  const partsOf = r => r.kind === 'bundle' ? r.parts : [r];
  async function xlsx(r, name, opt) {
    if (!window.ExcelJS) await load('exceljs.min.js');
    const wb = new ExcelJS.Workbook(), used = new Set();
    partsOf(r).forEach(p => {
      let sh = String(p.sheet || (p.kind === 'cert' ? '확인서' : '결과')).replace(/[\[\]:*?\/\\]/g, '').slice(0, 28) || '시트', base = sh, k = 2;
      while (used.has(sh)) sh = `${base}(${k++})`; used.add(sh);
      (p.kind === 'cert' ? certSheet : tableSheet)(wb, p, sh);
    });
    const blob = new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    if (opt && opt.blob) return blob;
    download(blob, safe(name) + '.xlsx');
  }
  function tableSheet(wb, r, sheet) {
    const ws = wb.addWorksheet(sheet);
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
  }

  // 확인서 양식: { kind:'cert', title, rows:[[이름, 값] | [소제목]], statement, date, org, signer }
  function certSheet(wb, r, sheet) {
    const ws = wb.addWorksheet(sheet);
    const F = { name: '맑은 고딕', size: 11 }, line = { bottom: { style: 'thin', color: { argb: 'FF999999' } } };
    ws.columns = [{ width: 4 }, { width: 24 }, { width: 46 }, { width: 4 }];
    let row = 2;
    ws.mergeCells(row, 2, row, 3); const T = ws.getCell(row, 2); T.value = r.title; T.font = { ...F, size: 22, bold: true }; T.alignment = { horizontal: 'center' }; ws.getRow(row).height = 40; row += 2;
    r.rows.forEach(x => {
      const a = ws.getCell(row, 2), b = ws.getCell(row, 3);
      if (x.length === 1) { a.value = x[0]; a.font = { ...F, bold: true }; }
      else { a.value = x[0]; a.font = F; b.value = x[1]; b.font = F; b.border = line; if (typeof x[1] === 'number') { b.numFmt = '#,##0"원"'; b.alignment = { horizontal: 'left' }; } }
      ws.getRow(row).height = 24; row++;
    });
    row++;
    const put = (v, opt) => { ws.mergeCells(row, 2, row, 3); const c = ws.getCell(row, 2); c.value = v; c.font = { ...F, ...(opt || {}) }; c.alignment = { horizontal: 'center' }; ws.getRow(row).height = 30; row++; };
    put(r.statement, { size: 12 }); row++; put(r.date); row++;
    const sig = (k, v) => { ws.getCell(row, 2).value = k; ws.getCell(row, 2).alignment = { horizontal: 'right' }; ws.getCell(row, 2).font = F; ws.getCell(row, 3).value = v; ws.getCell(row, 3).font = F; ws.getRow(row).height = 26; row++; };
    sig('사업장명 :', r.org || ''); sig('확인자 :', (r.signer || '') + '        (서명)');
    ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1 };
  }
  function certHtml(r) {
    return `<div class="rp cert"><h1>${esc(r.title)}</h1>
      <table class="cv">${r.rows.map(x => x.length === 1 ? `<tr><th colspan="2" class="sec">${esc(x[0])}</th></tr>`
        : `<tr><th>${esc(x[0])}</th><td>${esc(typeof x[1] === 'number' ? won(x[1]) + '원' : x[1])}</td></tr>`).join('')}</table>
      <p class="st">${esc(r.statement)}</p><p class="dt">${esc(r.date)}</p>
      <table class="sg"><tr><th>사업장명 :</th><td>${esc(r.org || '')}</td></tr><tr><th>확인자 :</th><td>${esc(r.signer || '')}<span>(서명)</span></td></tr></table></div>`;
  }

  function html(r) {
    if (r.kind === 'cert') return certHtml(r);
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
    .rp tr.b td{font-weight:700;background:#f6f8f7}.rp table.data td,.rp table.data th{white-space:nowrap}.rp table.data td:last-child:not(.n){white-space:normal;min-width:90px}.rp table.data.wide{font-size:11.5px}.rp table.data.wide td,.rp table.data.wide th{padding:5px 6px}.rp table.kv th{width:38%;background:#f1f4f3;font-weight:500}
    .rp .notes{margin-top:16px;color:#5f6b68;font-size:11.5px}.rp .notes p{margin:0 0 4px}
    .rp.cert{padding:56px 70px 30px;font-size:15px}.rp.cert h1{text-align:center;font-size:34px;letter-spacing:.5em;margin:0 0 30px}
    .rp table.cv th,.rp table.cv td,.rp table.sg th,.rp table.sg td{border:0;padding:9px 6px}.rp table.cv th{width:34%;font-weight:500}.rp table.cv th.sec{font-weight:700;padding-top:16px}
    .rp table.cv td{border-bottom:1px solid #999}.rp .st{text-align:center;font-size:17px;margin:40px 0 22px}.rp .dt{text-align:center;font-size:16px;margin:0 0 34px}
    .rp table.sg{width:60%;margin-left:auto}.rp table.sg th{text-align:right;font-weight:500;width:35%}.rp table.sg td span{float:right;color:#555}`;

  async function pdf(r, name, opt) {
    if (!window.html2canvas) await load('html2canvas.min.js');
    if (!window.jspdf) await load('jspdf.umd.min.js');
    if (document.fonts && document.fonts.ready) await document.fonts.ready;
    const { jsPDF } = window.jspdf, doc = new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });
    let first = true;
    for (const p of partsOf(r)) { await addPages(doc, p, first); first = false; }
    const blob = doc.output('blob');
    if (opt && opt.blob) return blob;
    download(blob, safe(name) + '.pdf');
  }
  async function addPages(doc, r, first) {
    const host = document.createElement('div');
    host.style.cssText = 'position:fixed;left:-10000px;top:0;z-index:-1';
    host.innerHTML = `<style>${CSS}</style>` + html(r);
    document.body.appendChild(host);
    try {
      const canvas = await html2canvas(host.querySelector('.rp'), { scale: 2, backgroundColor: '#ffffff', logging: false });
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
        if (!(first && page === 0)) doc.addPage();
        doc.addImage(part.toDataURL('image/jpeg', 0.92), 'JPEG', 0, page ? M : 0, W, part.height / k);
        y = end;
      }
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

  // 압축 없이(저장 방식) 여러 파일을 ZIP 하나로 묶기 — files: [{ name, data: Uint8Array }]
  const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  const crc32 = b => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  function zip(files) {
    const enc = new TextEncoder(), parts = [], cen = []; let off = 0;
    const d = new Date(), time = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1), date = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    for (const f of files) {
      const nm = enc.encode(f.name), data = f.data, crc = crc32(data);
      const h = new DataView(new ArrayBuffer(30));
      [[0, 0x04034b50, 4], [4, 20, 2], [6, 0x0800, 2], [8, 0, 2], [10, time, 2], [12, date, 2], [14, crc, 4], [18, data.length, 4], [22, data.length, 4], [26, nm.length, 2], [28, 0, 2]]
        .forEach(([o, v, n]) => n === 4 ? h.setUint32(o, v, true) : h.setUint16(o, v, true));
      parts.push(new Uint8Array(h.buffer), nm, data);
      const c = new DataView(new ArrayBuffer(46));
      [[0, 0x02014b50, 4], [4, 20, 2], [6, 20, 2], [8, 0x0800, 2], [10, 0, 2], [12, time, 2], [14, date, 2], [16, crc, 4], [20, data.length, 4], [24, data.length, 4], [28, nm.length, 2], [30, 0, 2], [32, 0, 2], [34, 0, 2], [36, 0, 2], [38, 0, 4], [42, off, 4]]
        .forEach(([o, v, n]) => n === 4 ? c.setUint32(o, v, true) : c.setUint16(o, v, true));
      cen.push(new Uint8Array(c.buffer), nm);
      off += 30 + nm.length + data.length;
    }
    const csize = cen.reduce((a, b) => a + b.length, 0), e = new DataView(new ArrayBuffer(22));
    [[0, 0x06054b50, 4], [4, 0, 2], [6, 0, 2], [8, files.length, 2], [10, files.length, 2], [12, csize, 4], [16, off, 4], [20, 0, 2]]
      .forEach(([o, v, n]) => n === 4 ? e.setUint32(o, v, true) : e.setUint16(o, v, true));
    return new Blob([...parts, ...cen, new Uint8Array(e.buffer)], { type: 'application/zip' });
  }

  window.Save = { xlsx, pdf, buttons, download, load, zip, safe };
})();
