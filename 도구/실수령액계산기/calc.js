// 세후급여(실수령액) 계산 엔진 — 「_세후급여계산기_2026_역산추가.xlsx」의 수식을 그대로 옮김
// 브라우저(window.SalaryCalc)와 Node(module.exports) 양쪽에서 씀
(function (root) {
  // 연도별 요율 (확인일 2026-12-11)
  const RATES = {
    2026: {
      pension: 0.0475,        // 국민연금(본인) — 전체 9.5%
      pensionMin: 410000,     // 기준소득월액 하한 (2026.7~2027.6)
      pensionMax: 6590000,    // 기준소득월액 상한 (2026.7~2027.6)
      healthAll: 0.0719,      // 건강보험(전체)
      health: 0.0719 / 2,     // 건강보험(본인)
      ltc: 0.009448,          // 장기요양(소득 대비) = 건강보험료의 13.14%
      empl: 0.009,            // 고용보험 실업급여(본인)
      emplCo: 0.0025,         // 고용안정·직능개발(회사, 150인 미만)
      commute: 0.0006,        // 출퇴근재해 요율(산재에 더함)
      wage: 0.0009,           // 임금채권부담금(회사 전액, 보수총액의 1천분의 0.9)
      mealFree: 200000        // 식대 비과세 한도(월)
    },
    2027: {
      pension: 0.05,          // 국민연금(본인) — 전체 10% (국민연금법 개정, 확정)
      pensionMin: 410000,     // 2027.6까지 같은 상·하한, 2027.7부터 새로 고시
      pensionMax: 6590000,
      healthAll: 0.0719,      // 건강보험 동결 (2026.9.8 건정심)
      health: 0.0719 / 2,
      ltc: 0.009994,          // 장기요양(소득 대비) = 건강보험료의 13.90% (2026.10.30 장기요양위원회)
      empl: 0.010,            // 고용보험 실업급여 2.0% → 본인 1.0% (정부 발표안, 시행령 개정 전)
      emplCo: 0.0025,         // 변경 발표 없음
      commute: 0.0006,        // 산재: 2027년 고시 전이라 2026년 값
      wage: 0.0009,           // 임금채권부담금: 2027년 고시 전이라 2026년 값
      mealFree: 200000
    }
  };
  const RATE = RATES[2026];
  const rateOf = y => RATES[y] || RATES[2026];
  // 엑셀 ROUNDDOWN(x,-1): 0 쪽으로 10원 미만 절사
  const rd10 = x => (x < 0 ? -1 : 1) * Math.floor(Math.abs(x) / 10 + 1e-9) * 10;
  const rd1000 = x => Math.floor(x / 1000 + 1e-9) * 1000;

  function tableTax(T, taxable, fam) {
    // fam: 1~11
    if (taxable >= 10000000) {
      const b = T.top[fam - 1], x = taxable;
      let add;
      if (x <= 14000000) add = x > 10000000 ? (x - 10000000) * 0.98 * 0.35 + 25000 : 0;   // 정확히 1,000만원이면 표 금액 그대로
      else if (x <= 28000000) add = 1397000 + (x - 14000000) * 0.98 * 0.38;
      else if (x <= 30000000) add = 6610600 + (x - 28000000) * 0.98 * 0.4;
      else if (x <= 45000000) add = 7394600 + (x - 30000000) * 0.4;
      else if (x <= 87000000) add = 13394600 + (x - 45000000) * 0.42;
      else add = 31034600 + (x - 87000000) * 0.45;
      return b + add;
    }
    const k = Math.floor(taxable / 1000);
    const rows = T.rows;
    if (k < rows[0][0]) return 0;
    // MATCH(…,1): k 이하인 마지막 하한
    let lo = 0, hi = rows.length - 1;
    while (lo < hi) { const m = (lo + hi + 1) >> 1; if (rows[m][0] <= k) lo = m; else hi = m - 1; }
    return rows[lo][fam] || 0;
  }
  function simpleTax(T, taxable, fam) {
    if (fam > 11) {
      const t10 = tableTax(T, taxable, 10), t11 = tableTax(T, taxable, 11);
      return t11 - (t10 - t11) * (fam - 11);
    }
    return tableTax(T, taxable, Math.max(1, fam));
  }
  function childCut(n) {
    if (n <= 0) return 0;
    if (n === 1) return 20830;
    if (n === 2) return 45830;
    return 45830 + (n - 2) * 33330;
  }

  // 세전 → 세후
  // o: { base, meal, fam, kids, sanjae(업종 요율), duru(0~1), ratio(0.8/1/1.2) }
  function forward(T, o) {
    const base = +o.base || 0, meal = +o.meal || 0;
    const RATE = rateOf(o.year);
    const taxable = base + Math.max(0, meal - RATE.mealFree);
    const duru = +o.duru || 0;
    const pen0 = rd10(Math.min(Math.max(rd1000(taxable), RATE.pensionMin), RATE.pensionMax) * RATE.pension);
    const penCut = rd10(pen0 * duru);
    const health = rd10(taxable * RATE.health);
    const ltc = rd10(health * RATE.ltc / RATE.healthAll);
    const emp0 = rd10(taxable * RATE.empl);
    const empCut = rd10(emp0 * duru);
    const empCo = rd10(taxable * RATE.emplCo);
    const empCoCut = rd10(empCo * duru);                 // 두루누리: 회사 몫 고용안정·직능개발분도 지원
    const wage = rd10(taxable * RATE.wage);
    const sanjae = rd10(taxable * ((+o.sanjae || 0) + RATE.commute));
    const fam = Math.max(1, Math.round(+o.fam || 1));
    const kids = Math.max(0, Math.round(+o.kids || 0));
    const ratio = o.ratio == null ? 1 : +o.ratio;
    const incomeTax = rd10(Math.max(0, simpleTax(T, taxable, fam) - childCut(kids)) * ratio);
    const localTax = rd10(incomeTax * 0.1);
    const me = {
      pension: pen0 - penCut, health, ltc, empl: emp0 - empCut, sanjae: 0,
      incomeTax, localTax
    };
    const co = {
      pension: pen0 - penCut, health, ltc, empl: emp0 - empCut + empCo - empCoCut, sanjae, wage
    };
    me.insurance = me.pension + me.health + me.ltc + me.empl;
    co.insurance = co.pension + co.health + co.ltc + co.empl + co.sanjae + co.wage;
    me.total = me.insurance + incomeTax + localTax;
    const gross = base + meal;
    return {
      base, meal, gross, taxable, me, co,
      duruCut: { pension: penCut, empl: empCut, emplCo: empCut + empCoCut },
      net: gross - me.total,
      companyCost: gross + co.insurance
    };
  }

  // 세후 → 세전 (엑셀 '역산계산' 시트와 같은 방식)
  function reverse(T, o) {
    const target = +o.target || 0, meal = +o.meal || 0, unit = +o.unit || 10;
    const net = b => forward(T, Object.assign({}, o, { base: b })).net;
    // 1단계: 반복 근사 15회
    let a = Math.max(0, Math.round((target - meal) / 0.88 / 10) * 10);
    for (let i = 0; i < 15; i++) a = Math.max(0, Math.round((a + (target - net(a))) / 10) * 10);
    // 2단계: ±3,000원 구간 10원 단위 전수
    const start = Math.max(0, Math.floor(a / 10) * 10 - 3000);
    let min10 = null;
    for (let b = start; b <= start + 6000; b += 10) if (net(b) >= target) { min10 = b; break; }
    if (net(start) >= target && start > 0) return { status: '하한 확인 필요' };
    if (min10 == null) return { status: '범위 밖' };
    // 3단계: 단위 배수 중 최소
    const c0 = Math.ceil(min10 / unit) * unit;
    let base = null;
    for (let i = 0; i < 10; i++) { const b = c0 + i * unit; if (b > 0 && net(b) >= target) { base = b; break; } }
    if (base == null) return { status: '범위 밖' };
    const r = forward(T, Object.assign({}, o, { base }));
    // 같은 세후가 나오는 최소 기본급(10원)
    let sameMin = null;
    for (let b = start; b <= start + 6000; b += 10) if (net(b) === r.net) { sameMin = b; break; }
    return Object.assign(r, { status: '정상', target, diff: r.net - target, sameMin });
  }

  const api = { RATE, RATES, forward, reverse, simpleTax, childCut };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.SalaryCalc = api;
})(typeof window !== 'undefined' ? window : globalThis);
