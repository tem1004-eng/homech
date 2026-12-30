// 홈페이지 게시판 글을 모아 네이버·구글이 읽을 수 있는 RSS(rss.xml)와 글마다 작은 페이지(p/글번호.html)를 만듭니다.
// GitHub Actions(.github/workflows/feed.yml)가 몇 시간마다 자동으로 실행합니다. 직접 실행: node scripts/build-feed.mjs
import { writeFileSync, mkdirSync, readdirSync, unlinkSync, existsSync } from 'node:fs';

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

// 사이트맵: 첫 화면 + 글 페이지
const day = t => new Date(Number(t)).toISOString().slice(0, 10);
writeFileSync('sitemap.xml', `<?xml version="1.0" encoding="UTF-8"?>
<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">
  <url>
    <loc>${SITE}/</loc>
    <lastmod>${day(all[0].createdAt)}</lastmod>
    <changefreq>weekly</changefreq>
    <priority>1.0</priority>
  </url>
${all.map(p => `  <url>
    <loc>${SITE}/p/${p.id}.html</loc>
    <lastmod>${day(p.createdAt)}</lastmod>
    <priority>0.6</priority>
  </url>`).join('\n')}
</urlset>
`);
console.log(`글 ${all.length}개 → p/*.html, rss.xml(${Math.min(all.length, RSS_MAX)}개), sitemap.xml`);
