// 급여 일할계산 엔진 — 「급여일할계산기.xlsx」의 세 시트(중도입퇴사·중도발령자·결근등공제)를 옮기고 보완
// 보완: 원 단위 처리(지급 올림·공제 버림), 날짜 검증, 최저임금 확인, 209시간·주휴 공제 방식, 항목 이름 없이도 합계
(function (root) {
  const MIN_WAGE = { 2026: 10320, 2027: 10700 };   // 최저임금 시간급 (2027: 2026.8.5 고시)
  const DAY = 86400000;
  const ymd = (y, m, d) => new Date(Date.UTC(y, m - 1, d));          // 월 넘침은 Date가 알아서 처리
  const parse = s => { const [y, m, d] = String(s).split('-').map(Number); const t = ymd(y, m, d);
    return (t.getUTCFullYear() === y && t.getUTCMonth() === m - 1 && t.getUTCDate() === d) ? t : null; };
  const days = (a, b) => Math.round((b - a) / DAY) + 1;                // a~b 양끝 포함 일수
  const fmt = t => `${t.getUTCMonth() + 1}/${t.getUTCDate()}`;
  const up = x => Math.ceil(x - 1e-9), down = x => Math.floor(x + 1e-9);

  // 급여 계산기간: 시작일(startDay)이 1이면 1일~말일, 예를 들어 21이면 21일~다음 달 20일
  function period(date, startDay) {
    const y = date.getUTCFullYear(), m = date.getUTCMonth() + 1, d = date.getUTCDate();
    const s = d >= startDay ? ymd(y, m, startDay) : ymd(y, m - 1, startDay);
    const e = new Date(ymd(s.getUTCFullYear(), s.getUTCMonth() + 2, startDay) - DAY);
    return { start: s, end: e, len: days(s, e) };
  }
  // 월 최저임금 (주 소정근로시간 h, 주 15시간 이상이면 주휴 포함). 주 40시간이면 209시간
  function monthHours(h) {
    if (h >= 40) return 209;
    const week = h >= 15 ? h * 1.2 : h;            // 주휴 = 주 소정근로시간 / 5 (1일 평균)
    return Math.round(week * 365 / 7 / 12 * 10) / 10;
  }
  function minWageCheck(year, weekH, fixedMonthly, ratio) {
    const w = MIN_WAGE[year] || MIN_WAGE[2027], hrs = monthHours(weekH);
    const need = up(w * hrs * ratio);
    return { wage: w, hours: hrs, need, paid: fixedMonthly, ok: fixedMonthly + 0.5 >= need };
  }

  // ① 중도 입사·퇴사
  // o: { kind:'in'|'out', date:'YYYY-MM-DD'(입사일 또는 마지막 근무일), startDay, method:'cal'|'30', items:[{name, amt, variable}], weekH }
  function joinLeave(o) {
    const dt = parse(o.date); if (!dt) return { error: '날짜를 확인해 주세요.' };
    const p = period(dt, o.startDay || 1);
    const worked = o.kind === 'in' ? days(dt, p.end) : days(p.start, dt);
    const base = o.method === '30' ? 30 : p.len;
    const full = worked === p.len;
    const rows = (o.items || []).map(it => {
      const amt = +it.amt || 0;
      if (it.variable) return { ...it, pay: amt, note: '실제 금액' };
      const raw = amt * worked / base;
      const pay = (full || raw >= amt) ? amt : up(raw);                 // 엑셀과 같음: 다 채웠거나 넘치면 월급 그대로
      return { ...it, pay, raw };
    });
    const fixed = rows.filter(r => !r.variable).reduce((a, r) => a + (+r.amt || 0), 0);
    const fixedPay = rows.filter(r => !r.variable).reduce((a, r) => a + r.pay, 0);
    const mw = minWageCheck(dt.getUTCFullYear(), o.weekH || 40, fixedPay, full ? 1 : worked / p.len);
    const warn = [];
    if (o.method === '30' && !full && p.len !== 30)
      warn.push(p.len < 30 ? `이 달은 ${p.len}일이라 30일로 나누면 달력 비율보다 적게 지급돼요. 최저임금 미달이 없는지 꼭 확인하세요.`
                            : `이 달은 31일이라 30일로 나누면 하루치가 조금 많게 계산돼요.`);
    return { period: p, worked, base, full, rows, total: rows.reduce((a, r) => a + r.pay, 0), fixed, minWage: mw, warn,
             label: `${fmt(o.kind === 'in' ? dt : p.start)} ~ ${fmt(o.kind === 'in' ? p.end : dt)}` };
  }

  // ② 급여 변경(승진·강등·인상·삭감 등) — 엑셀처럼 항상 그 기간의 달력 일수로 나눔
  // o: { date:'변경 적용일', startDay, items:[{name, before, after, variable}] }
  function change(o) {
    const dt = parse(o.date); if (!dt) return { error: '날짜를 확인해 주세요.' };
    const p = period(dt, o.startDay || 1);
    const d1 = days(p.start, dt) - 1, d2 = days(dt, p.end);
    const rows = (o.items || []).map(it => {
      const b = +it.before || 0, a = +it.after || 0;
      if (it.variable) return { ...it, p1: b, p2: a, pay: b + a };
      const p1 = b * d1 / p.len, p2 = a * d2 / p.len;
      return { ...it, p1, p2, pay: up(p1 + p2) };
    });
    return { period: p, d1, d2, rows, total: rows.reduce((s, r) => s + r.pay, 0),
             before: d1 ? `${fmt(p.start)} ~ ${fmt(new Date(dt - DAY))}` : '없음', after: `${fmt(dt)} ~ ${fmt(p.end)}` };
  }

  // ③ 결근 등 공제
  // o: { month:'YYYY-MM', startDay, absent(일), weeks(주휴 빠지는 주 수), dayH(1일 소정근로시간),
  //      method:'209'|'cal'|'30', items:[{name, amt, variable, deduct}] }
  function absence(o) {
    const [y, m] = String(o.month).split('-').map(Number);
    if (!y || !m) return { error: '공제할 달을 골라 주세요.' };
    const p = period(ymd(y, m, o.startDay || 1), o.startDay || 1);
    const n = Math.max(0, +o.absent || 0), wk = Math.min(Math.max(0, +o.weeks || 0), n), dh = +o.dayH || 8;
    const base = o.method === '30' ? 30 : p.len;
    const rows = (o.items || []).map(it => {
      const amt = +it.amt || 0;
      if (it.variable || it.deduct === false) return { ...it, cut: 0, pay: amt };
      const cut = o.method === '209' ? down(amt / 209 * dh * (n + wk)) : down(amt * n / base);
      return { ...it, cut: Math.min(cut, amt), pay: amt - Math.min(cut, amt) };
    });
    const warn = [];
    if (n >= 25) warn.push('공제일수가 25일 이상이면 일할 공제가 맞지 않아요. 실제 근무한 날만 일할로 지급하는 방식(① 중도 입·퇴사와 같은 방식)을 쓰세요.');
    if (o.method !== '209' && wk) warn.push('달력 일수 방식에는 주휴 공제가 들어가지 않아요. 주휴까지 반영하려면 209시간 방식을 고르세요.');
    return { period: p, base, rows, cut: rows.reduce((s, r) => s + r.cut, 0), total: rows.reduce((s, r) => s + r.pay, 0), warn,
             hourly: o.method === '209' ? (rows.filter(r => !r.variable && r.deduct !== false).reduce((s, r) => s + (+r.amt || 0), 0) / 209) : null };
  }

  const api = { MIN_WAGE, period, parse, joinLeave, change, absence, monthHours, minWageCheck };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Prorate = api;
})(typeof window !== 'undefined' ? window : globalThis);
