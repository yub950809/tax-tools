// 날짜 칸에 숫자만 쳐도 되게 하기: 20261231 → 2026-12-31, 연월 칸은 202612 → 2026-12
// 원래 날짜 칸(type=date/month)은 그대로 두고 앞에 글자 칸을 놓아 값을 맞춰 줌. 그래서 각 도구의 코드는 고치지 않아도 됨
(function () {
  if (window.DateTyping) return; window.DateTyping = true;
  const native = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value'), done = new WeakSet();
  const SEL = 'input[type=date],input[type=month]';

  // 치는 도중 모양 맞추기. "2026.1.5"처럼 구분 기호를 써도 알아들음
  function format(text, month) {
    const d = text.replace(/^\s*(\d{4})\D*(\d)\D+/, '$1-0$2-').replace(/\D/g, '').slice(0, month ? 6 : 8);
    return [d.slice(0, 4), d.slice(4, 6), d.slice(6)].filter(Boolean).join('-');
  }
  // 다 쳤고 실제로 있는 날짜면 값, 아니면 빈 값
  function valid(text, month) {
    const m = (month ? /^(\d{4})-(\d\d)$/ : /^(\d{4})-(\d\d)-(\d\d)$/).exec(text); if (!m) return '';
    const y = +m[1], mo = +m[2], d = month ? 1 : +m[3];
    return y >= 1900 && mo >= 1 && mo <= 12 && d >= 1 && d <= new Date(y, mo, 0).getDate() ? text : '';
  }

  function enhance(orig) {
    if (done.has(orig)) return; done.add(orig);
    const month = orig.type === 'month', full = month ? 7 : 10;
    const wrap = document.createElement('span'), box = document.createElement('input'), btn = document.createElement('button'), err = document.createElement('span');
    wrap.className = 'dt-wrap'; err.className = 'dt-err'; err.setAttribute('role', 'alert'); err.hidden = true;
    box.type = 'text'; box.inputMode = 'numeric'; box.autocomplete = 'off'; box.placeholder = month ? '예) 202612' : '예) 20261231';
    box.className = orig.className + ' dt-box'; box.style.cssText = orig.style.cssText; box.disabled = orig.disabled;
    const name = () => { const l = orig.closest('label') || (orig.labels && orig.labels[0]); box.setAttribute('aria-label', orig.getAttribute('aria-label') || (l && l.firstChild && l.firstChild.textContent.trim()) || '날짜'); };
    btn.type = 'button'; btn.className = 'dt-btn'; btn.setAttribute('aria-label', '달력에서 고르기'); btn.title = '달력에서 고르기';
    btn.innerHTML = '<svg viewBox="0 0 20 20" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true"><rect x="2.5" y="4" width="15" height="13" rx="2"/><path d="M2.5 8h15M6.5 2v4M13.5 2v4"/></svg>';
    name(); orig.before(wrap); wrap.append(box, btn, orig, err);
    orig.classList.add('dt-orig'); orig.tabIndex = -1;

    const fail = t => { err.textContent = t; err.hidden = !t; box.setAttribute('aria-invalid', t ? 'true' : 'false'); };
    const sync = () => { box.value = native.get.call(orig); fail(''); };
    const push = v => { if (native.get.call(orig) === v) return; native.set.call(orig, v); ['input', 'change'].forEach(t => orig.dispatchEvent(new Event(t, { bubbles: true }))); };
    // 도구 코드가 값을 넣을 때(저장한 내용 불러오기, 모두 지우기)도 글자 칸에 보이게 함
    Object.defineProperty(orig, 'value', { configurable: true, get() { return native.get.call(this); }, set(v) { native.set.call(this, v); sync(); } });

    box.addEventListener('input', e => {
      e.stopPropagation();
      const end = box.selectionStart === box.value.length, n = box.value.slice(0, box.selectionStart).replace(/\D/g, '').length;
      const t = box.value = format(box.value, month);
      if (!end) { let p = 0, k = 0; while (p < t.length && k < n) { if (/\d/.test(t[p])) k++; p++; } box.setSelectionRange(p, p); }
      const v = valid(t, month);
      fail(t.length === full && !v ? '없는 날짜예요. 다시 확인해 주세요.' : '');
      if (v || !t || t.length === full) push(v);                             // 치는 도중에는 빈 값을 보내지 않음(칸을 떠날 때 확인)
    });
    box.addEventListener('change', e => e.stopPropagation());
    box.addEventListener('focus', () => { name(); orig.dispatchEvent(new Event('focus')); if (box.value.length === full) box.select(); });
    box.addEventListener('blur', () => {
      const m = /^(\d{4}-)(\d\d-)?(\d)$/.exec(box.value);                     // 마지막 한 자리(2026-12-5)는 0을 붙여 줌
      if (m && +m[3] && !!m[2] !== month) box.value = m[1] + (m[2] || '') + '0' + m[3];
      const v = valid(box.value, month);
      fail(box.value && !v ? (month ? '연월을 숫자 6자리로 적어 주세요. 예) 202612' : '날짜를 숫자 8자리로 적어 주세요. 예) 20261231') : ''); push(v); orig.dispatchEvent(new Event('blur'));
    });
    orig.addEventListener('input', e => { if (native.get.call(orig) !== valid(box.value, month)) sync(); });   // 달력에서 골랐을 때
    orig.addEventListener('focus', () => box.focus());
    btn.addEventListener('click', e => { e.preventDefault(); try { orig.showPicker(); } catch (_) { box.focus(); } });
    if (native.get.call(orig)) sync();
  }

  const css = document.createElement('style');
  css.textContent = `.dt-wrap{position:relative;display:inline-block;width:100%;max-width:100%}.when .dt-wrap{width:11.5em}
    .dt-wrap input.dt-box{width:100%;max-width:none;padding-right:42px;font-variant-numeric:tabular-nums}.dt-wrap input.dt-box[aria-invalid=true]{border-color:#c0392b}
    .dt-btn{position:absolute;right:2px;top:2px;width:40px;height:40px;display:grid;place-items:center;border:0;background:transparent;color:inherit;opacity:.7;cursor:pointer;border-radius:8px;padding:0}.dt-btn:hover{opacity:1}
    .dt-wrap input.dt-orig{position:absolute;right:0;top:0;width:40px;min-width:0;height:40px;min-height:0;padding:0;border:0;opacity:0;pointer-events:none}
    .dt-err{display:block;font-size:13px;font-weight:400;color:#c0392b;line-height:1.4;margin-top:2px}.dt-err[hidden]{display:none}
    @media (prefers-color-scheme:dark){:root:not([data-theme=light]) .dt-err{color:#ff9c8f}}`;
  document.head.appendChild(css);
  document.querySelectorAll(SEL).forEach(enhance);
  new MutationObserver(list => list.forEach(m => m.addedNodes.forEach(n => { if (n.nodeType !== 1) return; if (n.matches(SEL)) enhance(n); n.querySelectorAll(SEL).forEach(enhance); })))
    .observe(document.body, { childList: true, subtree: true });
})();
