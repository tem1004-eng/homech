// 홈페이지 게시판 글을 모아 네이버·구글이 읽을 수 있는 RSS(rss.xml)와 글마다 작은 페이지(p/글번호.html)를 만듭니다.
// GitHub Actions(.github/workflows/feed.yml)가 몇 시간마다 자동으로 실행합니다. 직접 실행: node scripts/build-feed.mjs
import { writeFileSync, mkdirSync, readdirSync, unlinkSync, existsSync, readFileSync } from 'node:fs';

const API = 'https://script.google.com/macros/s/AKfycbz7Gm8pYAk0qEbsIw1dfTOEptty2VNiifv4epvspwvFIEMZuCN6l4o1VnSCTLedsSDw/exec';
const SITE = 'https://gmgc.kr';
const CHURCH = '구미은혜로교회';
const FULL = '대한예수교장로회(합동) 구미은혜로교회';
// 누구나 볼 수 있는 게시판만 싣습니다 (선교소식은 로그인한 사람만 보므로 빼고, 회원 게시판도 뺍니다)
const BOARDS = {
  articles: { name: '좋은 글', route: 'articles' },
  music:    { name: '찬양',   route: 'music' },
  photo:    { name: '사진',   route: 'photo' },
  bulletin: { name: '주보',   route: 'bulletin' },
  wordcard: { name: '말씀카드', route: 'about' },
  service:  { name: '오늘의 예배', route: 'service' },
};
const RSS_MAX = 50;

const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const clean = s => String(s ?? '').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
const oneLine = (s, n) => { const t = clean(s).replace(/\s+/g, ' ').trim(); return t.length > n ? t.slice(0, n - 1) + '…' : t; };
const isImg = u => /^https:\/\/drive\.google\.com\/uc\?export=view&id=[\w-]+$/.test(u) || /^https:\/\/[^\s"'<>]+\.(jpe?g|png|gif|webp)(\?[^\s"'<>]*)?$/i.test(u);
const ytId = u => { const m = /(?:youtu\.be\/|youtube\.com\/(?:watch\?v=|embed\/|shorts\/|live\/))([\w-]{11})/.exec(u || ''); return m ? m[1] : ''; };

async function getBoard(board){
  const r = await fetch(`${API}?board=${board}`, { redirect: 'follow' });
  if(!r.ok) throw new Error(`${board}: HTTP ${r.status}`);
  const data = await r.json();
  if(!Array.isArray(data)) throw new Error(`${board}: ${JSON.stringify(data).slice(0, 200)}`);
  return data.filter(p => p && p.id && /^[\w-]+$/.test(String(p.id)) && Number(p.createdAt) > 0);
}

// 사진 게시판 등은 본문에 {"images":[…], "videos":[…], "desc":"…"} 형태로 저장되어 있어 풀어서 씁니다
function parts(p){
  let text = clean(p.body), images = [], videos = [];
  try{
    const d = JSON.parse(text);
    if(d && typeof d === 'object' && !Array.isArray(d)){
      text = String(d.desc || '');
      images = (Array.isArray(d.images) ? d.images : []).filter(u => typeof u === 'string' && isImg(u));
      videos = (Array.isArray(d.videos) ? d.videos : []).filter(u => typeof u === 'string');
    }
  }catch(_){}
  if(p.fileUrl && /^image\//.test(String(p.fileType || '')) && isImg(String(p.fileUrl))) images.unshift(String(p.fileUrl));
  return { text: clean(text), images, videos };
}
function postPage(p){
  const b = BOARDS[p.board];
  const title = oneLine(p.title, 120) || `${b.name} ${new Date(p.createdAt).toLocaleDateString('ko-KR', { timeZone: 'Asia/Seoul' })}`;
  const P = parts(p);
  const desc = oneLine(P.text, 150) || `${CHURCH} ${b.name}: ${title}`;
  const url = `${SITE}/p/${p.id}.html`;
  const date = new Date(p.createdAt).toLocaleDateString('ko-KR', { timeZone: 'Asia/Seoul', year: 'numeric', month: 'long', day: 'numeric' });
  const link = clean(p.link).trim();
  let media = P.images.slice(0, 30).map(u => `<p><img src="${esc(u)}" alt="${esc(title)}" loading="lazy"></p>`).join('\n');
  media += P.videos.map(u => ytId(u) ? `<p><a href="https://www.youtube.com/watch?v=${ytId(u)}" rel="noopener">▶ 영상 보기</a></p>` : '').join('');
  if(isImg(link)) media += `<p><img src="${esc(link)}" alt="${esc(title)}" loading="lazy"></p>`;
  else if(ytId(link)) media = `<p><a href="https://www.youtube.com/watch?v=${ytId(link)}" rel="noopener">▶ 유튜브에서 보기</a></p>`;
  else if(/^https?:\/\//.test(link)) media = `<p><a href="${esc(link)}" rel="noopener">관련 링크 열기</a></p>`;
  const body = esc(P.text.trim()).replace(/\n/g, '<br>\n');
  const ogImg = P.images[0] || (isImg(link) ? link : `${SITE}/icon-512.png`);
  return `<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>${esc(title)} | ${esc(b.name)} - ${CHURCH}</title>
<meta name="description" content="${esc(desc)}">
<link rel="canonical" href="${url}">
<link rel="alternate" type="application/rss+xml" title="${CHURCH} 새 글" href="${SITE}/rss.xml">
<meta property="og:type" content="article">
<meta property="og:site_name" content="${CHURCH}">
<meta property="og:title" content="${esc(title)}">
<meta property="og:description" content="${esc(desc)}">
<meta property="og:url" content="${url}">
<meta property="og:image" content="${esc(ogImg)}">
<style>body{margin:0;background:#faf7f0;color:#2b2418;font-family:'Noto Sans KR',system-ui,sans-serif;line-height:1.8}main{max-width:720px;margin:0 auto;padding:28px 18px 60px}.top{font-weight:800;color:#5a4426;text-decoration:none}.tag{display:inline-block;margin-top:18px;padding:3px 12px;border-radius:999px;background:#7a5c2e;color:#fff;font-size:.85rem}h1{font-size:1.6rem;line-height:1.4;margin:10px 0 4px}.date{color:#7a6a50;font-size:.9rem}article{margin-top:20px;font-size:1.05rem}img{max-width:100%;border-radius:12px}.go{display:inline-block;margin-top:28px;padding:12px 22px;border-radius:999px;background:#5a6b3a;color:#fff;text-decoration:none;font-weight:700}footer{margin-top:40px;color:#7a6a50;font-size:.85rem}</style>
</head>
<body>
<main>
<a class="top" href="${SITE}/">✝ ${CHURCH}</a>
<div class="tag">${esc(b.name)}</div>
<h1>${esc(title)}</h1>
<div class="date">${date}</div>
<article>
${media}
<p>${body}</p>
</article>
<a class="go" href="${SITE}/#${b.route}">${CHURCH} 홈페이지에서 ${esc(b.name)} 더 보기 →</a>
<footer>${FULL} · 경상북도 구미시</footer>
</main>
</body>
</html>
`;
}

const all = [];
for(const board of Object.keys(BOARDS)){
  try{ (await getBoard(board)).forEach(p => all.push(Object.assign(p, { board }))); }
  catch(err){ console.error('건너뜀', err.message); }
}
if(!all.length){ console.error('글을 하나도 불러오지 못해 파일을 바꾸지 않습니다.'); process.exit(0); }
all.sort((a, b) => Number(b.createdAt) - Number(a.createdAt));

// 글 페이지: 지금 있는 글만 남깁니다 (지운 글의 페이지는 지웁니다)
mkdirSync('p', { recursive: true });
const keep = new Set();
for(const p of all){ const f = `${p.id}.html`; keep.add(f); writeFileSync(`p/${f}`, postPage(p)); }
for(const f of readdirSync('p')) if(f.endsWith('.html') && !keep.has(f)) unlinkSync(`p/${f}`);

const items = all.slice(0, RSS_MAX).map(p => {
  const b = BOARDS[p.board];
  const title = oneLine(p.title, 120) || b.name;
  const desc = oneLine(parts(p).text, 300) || `${CHURCH} ${b.name}`;
  return `  <item>
    <title>${esc(`[${b.name}] ${title}`)}</title>
    <link>${SITE}/p/${p.id}.html</link>
    <guid isPermaLink="true">${SITE}/p/${p.id}.html</guid>
    <category>${esc(b.name)}</category>
    <description>${esc(desc)}</description>
    <pubDate>${new Date(Number(p.createdAt)).toUTCString()}</pubDate>
  </item>`;
}).join('\n');
writeFileSync('rss.xml', `<?xml version="1.0" encoding="UTF-8"?>
<rss version="2.0" xmlns:atom="http://www.w3.org/2005/Atom">
<channel>
  <title>${CHURCH}</title>
  <link>${SITE}/</link>
  <atom:link href="${SITE}/rss.xml" rel="self" type="application/rss+xml"/>
  <description>${FULL} 홈페이지의 새 글 (좋은 글 · 찬양 · 사진 · 주보 · 말씀카드)</description>
  <language>ko</language>
  <lastBuildDate>${new Date(Number(all[0].createdAt)).toUTCString()}</lastBuildDate>
${items}
</channel>
</rss>
`);

// ---------- 메뉴별 페이지 (gmgc.kr/about/ 등): 검색에서 메뉴마다 따로 나오도록 ----------
// 교회 정보는 홈페이지(index.html)에 적힌 내용을 그대로 읽어 씁니다. 홈페이지를 고치면 다음 실행 때 함께 바뀝니다.
const home = readFileSync('index.html', 'utf8');
const strip = h => String(h || '').replace(/<br\s*\/?>/gi, ' ').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ').trim();
const listPairs = id => { const m = new RegExp(`<ul id="${id}">([\\s\\S]*?)</ul>`).exec(home); if(!m) return [];
  return [...m[1].matchAll(/<li>([\s\S]*?)<\/li>/g)].map(x => { const sp = [...x[1].matchAll(/<span[^>]*>([\s\S]*?)<\/span>/g)].map(y => strip(y[1])).filter(t => t && t !== '✝'); return sp; }).filter(a => a.length >= 2); };
const intro = strip((/<div class="about-intro">([\s\S]*?)<\/div>/.exec(home) || [])[1]);
const welcome = strip((/환영합니다<\/div>([\s\S]*?)<\/div>/.exec(home) || [])[1]);
const times = (() => { const m = /<table class="times">([\s\S]*?)<\/table>/.exec(home); if(!m) return [];
  return [...m[1].matchAll(/<tr><td>([\s\S]*?)<\/td><td>([\s\S]*?)<\/td><td>([\s\S]*?)<\/td><\/tr>/g)].map(x => [strip(x[1]), strip(x[2]), strip(x[3])]); })();
const ld = (() => { try{ return JSON.parse((/<script type="application\/ld\+json">([\s\S]*?)<\/script>/.exec(home) || [])[1]); }catch(_){ return {}; } })();
const addr = ld.address ? `${ld.address.addressRegion} ${ld.address.addressLocality} ${ld.address.streetAddress}` : '경상북도 구미시 금오시장로8길 20';
const tel = ld.telephone || '070-7138-0691';
const parking = strip((/<h3>주차 안내<\/h3><p>([\s\S]*?)<\/p>/.exec(home) || [])[1]);
const mapQ = encodeURIComponent(addr.replace(/^경상북도 /, ''));
const tableHTML = rows => `<table>${rows.map(r => `<tr>${r.map(c => `<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</table>`;
const pairsHTML = rows => `<ul class="pairs">${rows.map(r => `<li><b>${esc(r[0])}</b> ${esc(r.slice(1).join(' '))}</li>`).join('')}</ul>`;
const postList = (board, n) => { const L = all.filter(p => p.board === board).slice(0, n); if(!L.length) return '<p>아직 올라온 글이 없습니다.</p>';
  return `<ul class="posts">${L.map(p => { const t = oneLine(p.title, 80) || oneLine(parts(p).text, 40) || BOARDS[board].name; return `<li><a href="/p/${p.id}.html">${esc(t)}</a> <span>${new Date(p.createdAt).toLocaleDateString('ko-KR', { timeZone: 'Asia/Seoul' })}</span></li>`; }).join('')}</ul>`; };
const SECTIONS = [
  { path: 'about', route: 'about', name: '교회소개', title: `교회소개 - ${CHURCH} (대한예수교장로회 합동)`,
    desc: intro || `${FULL} 소개입니다.`,
    html: () => `<p>${esc(intro)}</p><h2>우리의 비전</h2>${pairsHTML(listPairs('vision-list'))}<h2>섬기는 분들</h2>${pairsHTML(listPairs('staff-list'))}<h2>섬기는 사역</h2>${pairsHTML(listPairs('mission-list'))}${welcome ? `<h2>환영합니다</h2><p>${esc(welcome)}</p>` : ''}` },
  { path: 'worship', route: 'about', name: '예배안내', title: `예배시간 안내 - ${CHURCH} | 구미 교회 주일예배 · 수요예배 · 새벽기도`,
    desc: `${CHURCH} 예배 시간: ` + times.map(r => `${r[0]} ${r[1]}`).join(', '),
    html: () => `<h2>예배 시간</h2>${tableHTML([['예배', '시간', '장소'], ...times])}<p>모든 예배는 2층 본당에서 드립니다. 처음 오신 분은 1층 입구에서 안내받으실 수 있습니다.</p><p>주일 낮, 수요일 저녁, 새벽기도회 시간에는 홈페이지 첫 화면에서 실시간 예배를 볼 수 있습니다.</p>` },
  { path: 'visit', route: 'visit', name: '오시는 길', title: `오시는 길 - ${CHURCH} | ${addr}`,
    desc: `${CHURCH} 주소: ${addr}, 전화 ${tel}. ${parking}`,
    html: () => `<h2>주소</h2><p>${esc(addr)} (우편번호 ${esc((ld.address || {}).postalCode || '39229')})</p><h2>연락처</h2><p><a href="tel:${esc(tel.replace(/-/g, ''))}">${esc(tel)}</a></p>${parking ? `<h2>주차 안내</h2><p>${esc(parking)}</p>` : ''}<p><a href="https://map.naver.com/v5/search/${mapQ}" rel="noopener">네이버 지도로 보기</a> · <a href="https://map.kakao.com/link/search/${mapQ}" rel="noopener">카카오맵으로 보기</a></p>` },
  { path: 'bible', route: 'bible', name: '성경읽기', title: `성경읽기 · 성경통독 - ${CHURCH}`,
    desc: `${CHURCH} 홈페이지에서 성경을 읽고 소리로 듣고, 각장 통독표로 읽은 장을 기록하며 함께 성경통독을 합니다.`,
    html: () => `<p>${CHURCH} 홈페이지의 성경읽기에서는 성경 66권을 장별로 읽을 수 있습니다.</p><ul><li>🔊 읽기 시작: 성경을 소리로 읽어 줍니다 (속도 조절 가능)</li><li>✅ 각장 통독표: 읽은 장이 자동으로 기록됩니다</li><li>⏩ 이어읽기: 지난번에 멈춘 곳부터 이어서 읽습니다</li><li>🎤 음성명령: "읽기 시작", "다음", "정지"라고 말하면 그대로 움직입니다</li><li>👁 눈으로 성경읽기: 소리 없이 읽어도 기록됩니다</li></ul><p>성도들이 함께 성경 30독을 목표로 통독하고 있습니다.</p>` },
  { path: 'music', route: 'music', name: '찬양', title: `찬양 - ${CHURCH}`, desc: `${CHURCH} 찬양 게시판: 성도들이 함께 듣는 찬양 모음입니다.`, html: () => `<h2>최근 찬양</h2>${postList('music', 40)}` },
  { path: 'photo', route: 'photo', name: '사진', title: `교회 사진 - ${CHURCH}`, desc: `${CHURCH} 행사 사진과 말씀 이미지 모음입니다.`, html: () => `<h2>최근 사진</h2>${postList('photo', 40)}` },
  { path: 'articles', route: 'articles', name: '좋은 글', title: `좋은 글 - ${CHURCH}`, desc: `${CHURCH} 좋은 글 게시판: 함께 나누고 싶은 글을 모았습니다.`, html: () => `<h2>최근 글</h2>${postList('articles', 40)}` },
  { path: 'bulletin', route: 'bulletin', name: '주보', title: `주보 · 말씀카드 - ${CHURCH}`, desc: `${CHURCH} 주일 주보와 말씀카드입니다.`, html: () => `<h2>주보</h2>${postList('bulletin', 20)}<h2>말씀카드</h2>${postList('wordcard', 20)}` },
];
const navHTML = SECTIONS.map(x => `<a href="/${x.path}/">${esc(x.name)}</a>`).join('');
for(const sec of SECTIONS){
  const url = `${SITE}/${sec.path}/`;
  mkdirSync(sec.path, { recursive: true });
  writeFileSync(`${sec.path}/index.html`, `<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>${esc(sec.title)}</title>
<meta name="description" content="${esc(oneLine(sec.desc, 160))}">
<link rel="canonical" href="${url}">
<link rel="alternate" type="application/rss+xml" title="${CHURCH} 새 글" href="${SITE}/rss.xml">
<meta property="og:type" content="website">
<meta property="og:site_name" content="${CHURCH}">
<meta property="og:title" content="${esc(sec.title)}">
<meta property="og:description" content="${esc(oneLine(sec.desc, 160))}">
<meta property="og:url" content="${url}">
<meta property="og:image" content="${SITE}/icon-512.png">
<style>body{margin:0;background:#faf7f0;color:#2b2418;font-family:'Noto Sans KR',system-ui,sans-serif;line-height:1.8}main{max-width:760px;margin:0 auto;padding:24px 18px 60px}.top{font-weight:800;color:#5a4426;text-decoration:none;font-size:1.1rem}nav{margin:14px 0 6px;display:flex;flex-wrap:wrap;gap:6px}nav a{padding:4px 12px;border-radius:999px;background:#efe6d4;color:#5a4426;text-decoration:none;font-size:.9rem}h1{font-size:1.7rem;margin:18px 0 6px}h2{font-size:1.2rem;margin:26px 0 8px;color:#5a4426}table{border-collapse:collapse;width:100%}td{border-bottom:1px solid #e5dfd3;padding:8px 6px}.pairs{list-style:none;padding:0}.pairs li{padding:4px 0}.posts{padding-left:18px}.posts span{color:#8a7a60;font-size:.85rem}.go{display:inline-block;margin-top:28px;padding:12px 22px;border-radius:999px;background:#5a6b3a;color:#fff;text-decoration:none;font-weight:700}footer{margin-top:40px;color:#7a6a50;font-size:.85rem}</style>
</head>
<body>
<main>
<a class="top" href="${SITE}/">✝ ${CHURCH}</a>
<nav>${navHTML}</nav>
<h1>${esc(sec.name)}</h1>
${sec.html()}
<a class="go" href="${SITE}/#${sec.route}">${CHURCH} 홈페이지에서 ${esc(sec.name)} 열기 →</a>
<footer>${FULL} · ${esc(addr)} · ${esc(tel)}</footer>
</main>
</body>
</html>
`);
}

// 사이트맵: 첫 화면 + 메뉴 페이지 + 글 페이지
const day = t => new Date(Number(t)).toISOString().slice(0, 10);
writeFileSync('sitemap.xml', `<?xml version="1.0" encoding="UTF-8"?>
<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">
  <url>
    <loc>${SITE}/</loc>
    <lastmod>${day(all[0].createdAt)}</lastmod>
    <changefreq>weekly</changefreq>
    <priority>1.0</priority>
  </url>
${SECTIONS.map(x => `  <url>
    <loc>${SITE}/${x.path}/</loc>
    <priority>0.8</priority>
  </url>`).join('\n')}
${all.map(p => `  <url>
    <loc>${SITE}/p/${p.id}.html</loc>
    <lastmod>${day(p.createdAt)}</lastmod>
    <priority>0.6</priority>
  </url>`).join('\n')}
</urlset>
`);
console.log(`글 ${all.length}개 → p/*.html, rss.xml(${Math.min(all.length, RSS_MAX)}개), sitemap.xml`);
