// 빌드: 자료/·도구/·링크.json 을 읽어 세목별로 자동 분류하고 public/ 에 사이트를 만든다.
// Vercel이 push 때마다 실행 (vercel.json). 로컬 확인: node scripts/build.mjs
import fs from 'node:fs';
import path from 'node:path';

const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname), '..');
const OUT = path.join(ROOT, 'public');
const rules = JSON.parse(fs.readFileSync(path.join(ROOT, '분류규칙.json'), 'utf8'))['세목'];
const byName = Object.fromEntries(rules.map(r => [r['이름'], r.id]));
const norm = s => s.normalize('NFC').toLowerCase().replace(/\s+/g, '');

function classify(text, forced) {
  if (forced && byName[forced.normalize('NFC')]) return byName[forced.normalize('NFC')];
  const t = norm(text);
  let best = 'etc', score = 0;
  for (const r of rules) {
    const s = r['단어'].reduce((n, w) => n + (t.includes(norm(w)) ? 1 : 0), 0);
    if (s > score) { best = r.id; score = s; }
  }
  return best;
}

const items = [];

// 1) 자료/ — 내려받는 파일. 세목 이름 폴더(자료/법인세/…)에 있으면 그 세목으로 고정
const DATA = path.join(ROOT, '자료');
let notes = {};
try { notes = JSON.parse(fs.readFileSync(path.join(DATA, '설명.json'), 'utf8')); } catch {}
function walk(dir, rel = []) {
  if (!fs.existsSync(dir)) return;
  for (const e of fs.readdirSync(dir, { withFileTypes: true })) {
    if (e.name.startsWith('.') || e.name === '설명.json') continue;
    const p = path.join(dir, e.name);
    if (e.isDirectory()) { walk(p, rel.concat(e.name)); continue; }
    const name = e.name.normalize('NFC');
    const forced = rel.find(d => byName[d.normalize('NFC')]);
    const st = fs.statSync(p);
    items.push({
      kind: 'file',
      cat: classify(rel.join(' ') + ' ' + name, forced),
      title: (notes[name] && notes[name]['제목']) || name.replace(/\.[^.]+$/, '').replace(/^_+/, '').replace(/_/g, ' '),
      desc: (typeof notes[name] === 'string' ? notes[name] : notes[name] && notes[name]['설명']) || '',
      sort: [...rel, name].join('/'),
      href: ['자료', ...rel, e.name].map(encodeURIComponent).join('/'),
      ext: (name.match(/\.([^.]+)$/) || [, ''])[1].toLowerCase(),
      size: st.size
    });
  }
}
walk(DATA);

// 2) 도구/<이름>/index.html — 이 사이트 안의 웹 도구
const TOOLS = path.join(ROOT, '도구');
if (fs.existsSync(TOOLS)) {
  for (const d of fs.readdirSync(TOOLS, { withFileTypes: true })) {
    const f = path.join(TOOLS, d.name, 'index.html');
    if (!d.isDirectory() || !fs.existsSync(f)) continue;
    const h = fs.readFileSync(f, 'utf8');
    const meta = n => (h.match(new RegExp(`<meta[^>]+name=["']${n}["'][^>]+content=["']([^"']*)`, 'i')) || [])[1] || '';
    const title = (h.match(/<title>([^<]*)<\/title>/i) || [, d.name])[1].trim();
    const desc = meta('description');
    items.push({
      kind: 'tool', cat: classify(title + ' ' + desc, meta('tax-category')),
      title, desc, feats: meta('features').split('|').map(x => x.trim()).filter(Boolean),
      href: ['도구', d.name, ''].map(encodeURIComponent).join('/')
    });
  }
}

// 3) 링크.json — 따로 배포된 사이트
try {
  for (const l of JSON.parse(fs.readFileSync(path.join(ROOT, '링크.json'), 'utf8'))) {
    items.push({
      kind: 'link', cat: classify(l['제목'] + ' ' + (l['설명'] || ''), l['세목']),
      title: l['제목'], desc: l['설명'] || '', feats: l['특징'] || [], href: l['주소']
    });
  }
} catch (e) { console.warn('링크.json 읽기 실패:', e.message); }

// 묶음: 세목 안의 작은 분류 (분류규칙.json 의 '묶음')
for (const it of items) {
  const rule = rules.find(r => r.id === it.cat);
  const groups = (rule && rule['묶음']) || [];
  if (!groups.length) continue;
  const t = norm(it.title + ' ' + (it.href || ''));
  const g = groups.find(g => g['단어'].some(w => t.includes(norm(w))) && !(g['제외'] || []).some(w => t.includes(norm(w))));
  it.group = g ? g['이름'] : '그 밖의 자료';
}

// 출력
fs.rmSync(OUT, { recursive: true, force: true });
fs.mkdirSync(OUT, { recursive: true });
for (const d of ['자료', '도구', '안내문']) if (fs.existsSync(path.join(ROOT, d))) fs.cpSync(path.join(ROOT, d), path.join(OUT, d), { recursive: true });
// 모든 도구에 숫자 날짜 입력(도구/_lib/date.js)을 넣음. 이미 들어 있는 도구는 건너뜀
const OUT_TOOLS = path.join(OUT, '도구');
if (fs.existsSync(path.join(OUT_TOOLS, '_lib', 'date.js'))) {
  for (const d of fs.readdirSync(OUT_TOOLS)) {
    const f = path.join(OUT_TOOLS, d, 'index.html');
    if (!fs.existsSync(f)) continue;
    const h = fs.readFileSync(f, 'utf8'), at = h.lastIndexOf('</body>');
    if (at < 0 || h.includes('DateTyping')) continue;
    fs.writeFileSync(f, h.slice(0, at) + '<script src="../_lib/date.js"></script>\n' + h.slice(at));
  }
}
// 탭 맨 위 안내문(PDF·쪽 이미지) — 분류규칙.json 의 "안내문"
function noticeOf(n) {
  if (!n) return null;
  const url = f => [...n['폴더'].split('/'), f].map(encodeURIComponent).join('/');
  const size = f => { try { return fs.statSync(path.join(ROOT, n['폴더'], f)).size; } catch (e) { return 0; } };
  const pages = Array.from({ length: n['쪽수'] || 0 }, (_, i) => ({ img: url(n['쪽이미지'].replace('{n}', i + 1)), thumb: url(n['미리보기'].replace('{n}', i + 1)) }));
  return { title: n['제목'], sub: n['부제'] || '', desc: n['설명'] || '', pdf: url(n.pdf), pdfSize: size(n.pdf), zip: n.zip ? url(n.zip) : '', zipSize: n.zip ? size(n.zip) : 0, pdfName: n.pdf, zipName: n.zip || '', web: n['웹'] ? url(n['웹']) : '', toc: n['목차'] || [], summary: (n['요약'] || []).map(x => ({ t: x['제목'], d: x['내용'] })), guide: n['안내'] || '', group: n['묶음'] || '', listDesc: n['목록설명'] || '', pages };
}
const catalog = { cats: rules.map(r => ({ id: r.id, name: r['이름'], intro: r['소개'] || '', groups: (r['묶음'] || []).map(g => ({ name: g['이름'], desc: g['설명'] || '', guide: g['안내'] || null })), notice: noticeOf(r['안내문']) })), items, built: new Date().toISOString() };
const json = JSON.stringify(catalog).replace(/</g, '\\u003c');
const tpl = fs.readFileSync(path.join(ROOT, 'src', 'index.html'), 'utf8');
fs.writeFileSync(path.join(OUT, 'index.html'), tpl.replace('__CATALOG__', json));
fs.writeFileSync(path.join(OUT, 'catalog.json'), JSON.stringify(catalog, null, 2));

const count = Object.fromEntries(rules.map(r => [r['이름'], items.filter(i => i.cat === r.id).length]));
console.log('분류 결과:', count);
for (const i of items) console.log(' ', rules.find(r => r.id === i.cat)['이름'].padEnd(6), i.group ? '[' + i.group + ']' : '', '←', i.kind, i.title);
