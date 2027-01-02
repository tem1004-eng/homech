/**
 * 구미은혜로교회 게시판 서버 (Google Apps Script)
 * - 누구나: 작성자 이름 + 비밀번호(4자 이상)로 글 등록, 같은 비밀번호로 수정·삭제
 * - 관리자(본인): 관리자 비밀번호로 로그인하면 모든 글을 비밀번호 없이 수정·삭제
 * - 좋아요(like)와 조회수(view): 비밀번호 없이 올라갑니다
 * 스크립트 속성: SHEET_ID, FOLDER_ID (setup 이 자동 저장), ADMIN_PASSWORD
 */
const POST_SHEET = 'posts';
const MEMBER_SHEET = 'members';
const MEMBER_HEADERS = ['pwHash','name','createdAt'];
const BIBLE_SHEET = 'bible';
const BIBLE_HEADERS = ['pwHash','data','updatedAt'];
const BACKUP_SHEET = 'bible_backup';          // 통독 기록의 이전 상태 (관리자가 복원할 때 씁니다)
const BACKUP_HEADERS = ['pwHash','at','data'];
const BACKUP_GAP_MS = 30 * 60 * 1000;         // 같은 회원의 백업은 최소 30분 간격으로 남깁니다
const BACKUP_KEEP = 40;                       // 회원별로 최근 40개만 남깁니다
const HEADERS = ['id','board','title','author','link','body','createdAt','fileId','fileName','fileType','fileUrl','pwHash','updatedAt','likes','views','parentId','downloads','category','images'];
// 목회달력 행사 구분 (교회 행사 / 연합회 행사)
const EVENT_CATEGORIES = ['교회', '연합회'];
// 행사 사진 한 행사당 최대 장수
const EVENT_MAX_IMAGES = 10;
// 답글을 달 수 있는 게시판 (답글은 같은 시트에 parentId 로 연결됩니다)
const REPLY_BOARDS = ['photo','music','articles','library'];
const ALLOWED_BOARDS = ['service','bulletin','wordcard','photo','music','articles','files','shops','news','calendar','staff','vision','mission','library'];
// 관리자 비밀번호로만 글을 쓰고 고칠 수 있는 게시판 (교회소개: 우리의 비전, 섬기는 사역, 섬기는 분들 이름)
const ADMIN_ONLY_BOARDS = ['vision','mission','service','bulletin','wordcard','news','library'];
// 담임목사(관리자)만 글을 올리고, 금지어 검사를 하지 않는 게시판
const CENSOR_EXEMPT_BOARDS = ['service','bulletin','wordcard','news','library'];
const MAX_FILE_BYTES = 10 * 1024 * 1024;       // 일반 게시판 파일 한도
const MAX_FILE_BYTES_FILES = 50 * 1024 * 1024; // 파일공유 게시판 한도
const LIMITS = { title: 120, author: 40, link: 500, body: 5000 };
// 사진 게시판: 한 글에 여러 장을 묶을 때 쓰는 구글 드라이브 주소 형식 (업로드 기능이 돌려주는 주소)
const PHOTO_URL_RE = /^https:\/\/drive\.google\.com\/uc\?export=view&id=[A-Za-z0-9_-]+$/;

// 새 글이 올라왔을 때 구글 캘린더 알림을 보낼 게시판과 이름
const NOTIFY_BOARDS = { bulletin: '주보', wordcard: '말씀카드', photo: '사진', music: '음악', articles: '좋은 글', files: '파일공유', shops: '좋은가게', news: '선교소식' };

/* ---------- 금지어 목록 (홈페이지와 같은 목록을 유지하세요) ---------- */
const CENSOR = [
  {cat:'성적·음란 표현', words:['야동','야설','포르노','porn','섹스','성관계','자위','음란','성인물','누드','노출사진','19금','성매매','조건만남']},
  {cat:'광고·홍보', words:['카톡문의','카카오톡문의','오픈채팅','텔레그램','수익보장','고수익','부업으로','재택알바','대출상담','할인코드','지금클릭','바로가기클릭','카지노','토토사이트','도박사이트','리딩방','코인리딩']},
  {cat:'이단성', words:['신천지','이만희','하나님의교회','안상홍','통일교','문선명','세계평화통일가정연합','구원파','여호와의증인','몰몬','모르몬','전능신교','영생교','오대양','이재록']},
  {cat:'폭력·선정적 내용', words:['살인','살해','폭행','칼부림','고문','잔인','피범벅','시체','자살방법','자해방법','마약','필로폰']},
  {cat:'타종교', words:['불교','부처님','석가모니','불상','법당','스님','조계종','원불교','천도교','증산교','대종교','이슬람','무함마드','코란','힌두교','점집','사주팔자','타로','무당','부적','굿판','신내림','관세음보살','미륵불']},
  {cat:'비방·비판적 내용', words:['사기꾼','도둑놈','거짓말쟁이','위선자','협잡꾼','배신자','개새끼','씨발','병신','지랄','꺼져','미친놈','미친년','나쁜놈','나쁜년','나쁜목사','돈만밝히','교회를망','목사를욕','비리목사','횡령목사','사이비목사']},
  {cat:'정치적 내용', words:['더불어민주당','민주당','국민의힘','국힘','정의당','조국혁신당','개혁신당','진보당','민주노총','한국노총','총선','대선','지방선거','보궐선거','후보자','출마','공천','탄핵','정치인','국회의원','좌파','우파','좌익','우익','종북','빨갱이','친일파','보수진영','진보진영','여당','야당','정치','정권','정권교체','시위','집회','촛불','태극기','광화문집회','좌경','우경','이념']}
];

/* ---------- 초기 설정 (한 번만 실행) ---------- */
function setup() {
  const p = props_();
  if (!p.getProperty('SHEET_ID')) {
    const ss = SpreadsheetApp.create('구미은혜로교회 게시판 데이터');
    p.setProperty('SHEET_ID', ss.getId());
  }
  if (!p.getProperty('FOLDER_ID')) {
    const f = DriveApp.createFolder('구미은혜로교회 게시판 파일');
    p.setProperty('FOLDER_ID', f.getId());
  }
  ensureSheet_(POST_SHEET, HEADERS);
  Logger.log('SHEET_ID=' + p.getProperty('SHEET_ID'));
}

/* ---------- 웹 요청 처리 ---------- */
// 뷰어창에 올리지 않을 게시물 (관리자가 체크한 것). 시트 이름 viewerHidden.
const VIEWER_SHEET = 'viewerHidden';
const VIEWER_HEADERS = ['id', 'hidden', 'updatedAt', 'pick'];   // pick: 관리자가 고른 추천찬양
function viewerHiddenSet_() {
  const set = {};
  readRows_(ensureSheet_(VIEWER_SHEET, VIEWER_HEADERS)).forEach(r => {
    if (String(r.hidden) === '1') set[String(r.id)] = true;
  });
  return set;
}
function viewerPickSet_() {
  const set = {};
  readRows_(ensureSheet_(VIEWER_SHEET, VIEWER_HEADERS)).forEach(r => {
    if (String(r.pick) === '1') set[String(r.id)] = true;
  });
  return set;
}
/* 뷰어창 숨기기(hide) 또는 추천찬양(pick)을 저장합니다. 보낸 것만 바꾸고 나머지는 그대로 둡니다. */
function viewerHide_(b, admin) {
  const id = String(b.id || '');
  findPost_(id);
  const sh = ensureSheet_(VIEWER_SHEET, VIEWER_HEADERS);
  const hit = readRows_(sh).find(r => String(r.id) === id);
  const obj = { id: id, updatedAt: Date.now() };
  if (b.pick !== undefined) obj.pick = b.pick ? '1' : ''; else obj.hidden = b.hide ? '1' : '';
  if (hit) setRow_(sh, hit._row, obj); else appendRow_(sh, obj);
  return { ok: true };
}

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    // 선교소식은 로그인한 사람만 볼 수 있습니다 (목록 읽기는 doPost 의 list 로만 합니다)
    if (p.board === 'news') return json_({ error: 'login required' });
    if (!ALLOWED_BOARDS.includes(p.board)) return json_({ error: 'unknown board' });
    const hidden = viewerHiddenSet_();
    const forViewer = String(p.viewer || '') === '1';
    const rows = readRows_(postSheet_())
      .filter(r => String(r.board) === p.board)
      .sort((a, b) => Number(b.createdAt) - Number(a.createdAt))
      .filter(r => !(forViewer && hidden[String(r.id)]));
    const pick = viewerPickSet_();
    return json_(rows.map(r => Object.assign(toPost_(r), { viewerHidden: !!hidden[String(r.id)], praisePick: !!pick[String(r.id)] })));
  } catch (err) {
    return json_({ error: err.message });
  }
}

function doPost(e) {
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const admin = isAdmin_(b.adminPassword || b.adminKey);
    if (b.action === 'check') return json_({ ok: true, admin: admin });
    if (b.action === 'list') {
      // 선교소식 목록: 관리자 또는 등록된 회원만 볼 수 있습니다
      if (String(b.board) === 'news' && !admin) requireMember_(String(b.password || ''));
      if (!ALLOWED_BOARDS.includes(String(b.board))) return json_({ error: 'unknown board' });
      const hidden = viewerHiddenSet_();
      const rows = readRows_(postSheet_())
        .filter(r => String(r.board) === String(b.board))
        .sort((x, y) => Number(y.createdAt) - Number(x.createdAt));
      const pick = viewerPickSet_();
      return json_(rows.map(r => Object.assign(toPost_(r), { viewerHidden: !!hidden[String(r.id)], praisePick: !!pick[String(r.id)] })));
    }
    if (b.action === 'viewerHide') {
      if (!admin) return json_({ ok: false, error: 'wrong password' });
      return json_(viewerHide_(b, admin));
    }
    if (ADMIN_ONLY_BOARDS.includes(b.board) && ['create','update','delete','upload'].includes(b.action) && !admin) {
      return json_({ ok: false, error: 'wrong password' });
    }
    if (b.action === 'create') return json_(createPost_(b, admin));
    if (b.action === 'update') return json_(updatePost_(b, admin));
    if (b.action === 'delete') return json_(deletePost_(b, admin));
    if (b.action === 'like') return json_({ ok: true, likes: bumpCount_(b, 'likes', b.on === false ? -1 : 1) });
    if (b.action === 'view') return json_({ ok: true, views: bumpCount_(b, 'views', 1) });
    if (b.action === 'download') return json_({ ok: true, downloads: bumpCount_(b, 'downloads', 1) });
    if (b.action === 'login') return json_(memberLogin_(b));
    if (b.action === 'upload') return json_(uploadFile_(b, admin));
    if (b.action === 'eventPhotos') return json_(eventPhotos_(admin, b));
    if (b.action === 'bibleGet') return json_(bibleGet_(b));
    if (b.action === 'bibleSave') return json_(bibleSave_(b));
    if (b.action === 'adminStats') return json_(adminStats_(admin));
    if (b.action === 'visit') return json_(visit_(b));
    if (b.action === 'adminMembers') return json_(adminMembers_(admin));
    if (b.action === 'bibleStats') return json_(bibleStats_(admin));
    if (b.action === 'bibleBackups') return json_(bibleBackups_(admin, b));
    if (b.action === 'bibleBackupGet') return json_(bibleBackupGet_(admin, b));
    if (b.action === 'bibleRestore') return json_(bibleRestore_(admin, b));
    if (b.action === 'bibleCopy') return json_(bibleCopy_(admin, b));
    if (b.action === 'bibleMemberGet') return json_(bibleMemberGet_(admin, b));
    if (b.action === 'bibleMemberEdit') return json_(bibleMemberEdit_(admin, b));
    if (b.action === 'memberDelete') return json_(memberDelete_(admin, b));
    if (b.action === 'memberHide') return json_(memberHide_(admin, b));
    if (b.action === 'msgSend') return json_(msgSend_(admin, b));
    if (b.action === 'msgInbox') return json_(msgInbox_(admin));
    if (b.action === 'wcGet') return json_(wcGet_(admin));
    if (b.action === 'wcSet') return json_(wcSet_(admin, b));
    if (b.action === 'msgThread') return json_(msgThread_(admin, b));
    if (b.action === 'msgCount') return json_(msgMember_(b, false));
    if (b.action === 'msgMine') return json_(msgMember_(b, true));
    if (b.action === 'msgReply') return json_(msgReply_(b));
    if (b.action === 'nameChange') return json_(nameChange_(b));
    if (b.action === 'memberActivity') return json_(memberActivity_(admin, b));
    if (b.action === 'notice') return json_(notice_(b, admin));
    if (b.action === 'capStatus') return json_(capStatus_(admin));
    if (b.action === 'capPick') return json_(capPick_(admin, b));
    if (b.action === 'capCardAdd') return json_(capCardAdd_(admin, b));
    if (b.action === 'capCardSet') return json_(capCardSet_(admin, b));
    if (b.action === 'capCardDel') return json_(capCardDel_(admin, b));
    if (b.action === 'capPut') return json_(capPut_(admin, b));
    if (b.action === 'capRemove') return json_(capRemove_(admin, b));
    if (b.action === 'capOpen') return json_(capOpen_(admin, b));
    if (b.action === 'capMine') return json_(capMine_(b));
    if (b.action === 'capPutMine') return json_(capPutMine_(b));
    throw new Error('unknown action');
  } catch (err) {
    return json_({ ok: false, error: err.message });
  }
}

/* ---------- 글 ---------- */
function toPost_(r) {
  // 시트가 날짜로 바꾼 값(예: 2026-11-22)을 다시 YYYY-MM-DD 문자로 되돌립니다. 목회달력 날짜에 필요합니다.
  const link = r.link instanceof Date
    ? Utilities.formatDate(r.link, 'Asia/Seoul', 'yyyy-MM-dd')
    : String(r.link || '');
  return {
    id: String(r.id),
    board: String(r.board),
    title: String(r.title || ''),
    author: String(r.author || ''),
    link: link,
    body: String(r.body || ''),
    createdAt: Number(r.createdAt) || 0,
    fileName: String(r.fileName || ''),
    fileType: String(r.fileType || ''),
    fileUrl: String(r.fileUrl || ''),
    likes: Number(r.likes) || 0,
    views: Number(r.views) || 0,
    downloads: Number(r.downloads) || 0,
    parentId: String(r.parentId || ''),
    category: EVENT_CATEGORIES.includes(String(r.category)) ? String(r.category) : '교회',
    images: parseImages_(r.images)
  };
}

// 행사 사진 목록: 구글 드라이브 주소만 받아들입니다
function validImages_(list) {
  return (Array.isArray(list) ? list : []).slice(0, EVENT_MAX_IMAGES).map(String).filter(u => PHOTO_URL_RE.test(u));
}
function parseImages_(v) {
  try { return validImages_(JSON.parse(String(v || '[]'))); } catch (_) { return []; }
}

function createPost_(b, admin) {
  if (!ALLOWED_BOARDS.includes(b.board)) throw new Error('unknown board');
  // 목회달력 행사는 관리자만 올릴 수 있습니다
  if (b.board === 'calendar' && !admin) throw new Error('관리자만 행사를 올릴 수 있습니다.');
  const parentId = String(b.parentId || '');
  if (parentId) {
    // 답글: 답글을 허용한 게시판의 글에만 달 수 있고, 파일은 붙일 수 없습니다.
    if (!REPLY_BOARDS.includes(b.board)) throw new Error('reply not allowed');
    const parent = findPost_(parentId);
    if (String(parent.board) !== String(b.board)) throw new Error('not found');
    if (b.fileData) throw new Error('reply cannot have a file');
  }
  const title = clip_(b.title, LIMITS.title);
  if (!title) throw new Error('title required');
  const pw = String(b.password || '');
  if (!admin && pw.length < 4) throw new Error('password required');
  // 금지어 검사: 제목, 작성자, 링크, 내용, 파일 이름 (파일을 저장하기 전에 확인합니다)
  assertClean_([title, b.author, b.link, b.body, b.fileName], b.board);
  // 성경각권 자료실 답글은 회원이 쓰므로 금지어 검사를 합니다
  if (parentId && b.board === 'library') {
    const badWord = censorCheck_([title, b.author, b.body]);
    if (badWord) throw new Error('등록할 수 없는 내용이 포함되어 있습니다 (' + badWord + '). 내용을 고쳐 주세요.');
  }
  // 같은 글이 짧은 시간 안에 다시 들어오면(등록 버튼 연타 등) 새로 만들지 않고 처음 글을 돌려줍니다
  const dup = findDuplicatePost_(b, title, parentId);
  if (dup) return { ok: true, id: dup.id, duplicate: true };
  const now = Date.now();
  const row = {
    id: Utilities.getUuid(),
    board: b.board,
    title: title,
    author: clip_(b.author, LIMITS.author) || (admin ? '관리자' : ''),
    link: clip_(b.link, LIMITS.link),
    body: clip_(b.body, LIMITS.body),
    createdAt: now,
    updatedAt: now,
    pwHash: pw ? hash_(pw) : '',
    likes: 0,
    views: 0,
    parentId: parentId
  };
  if (b.fileData) {
    const f = saveFile_(b);
    row.fileId = f.id;
    row.fileName = f.name;
    row.fileType = f.type;
    row.fileUrl = f.url;
  }
  if (b.board === 'photo' && ((Array.isArray(b.images) && b.images.length) || (Array.isArray(b.videos) && b.videos.length))) {
    // 사진 여러 장과 구글 드라이브 동영상 링크를 한 글로 묶습니다. 첫 장은 메인 뷰어용으로 fileUrl 에도 둡니다.
    const imgs = (Array.isArray(b.images) ? b.images : []).slice(0, 10).map(String).filter(u => PHOTO_URL_RE.test(u));
    const vids = driveVideoUrls_(b.videos);
    if (!imgs.length && !vids.length) throw new Error('no image');
    row.fileUrl = imgs[0] || '';
    row.fileType = imgs.length ? 'image/jpeg' : '';
    row.fileName = '';
    row.body = JSON.stringify({ images: imgs, videos: vids });
  }
  if (b.board === 'library' && Array.isArray(b.libFiles) && b.libFiles.length) {
    // 성경각권 자료실: 여러 자료를 한 글로 묶습니다. 첫 번째 사진은 목록의 그림으로 씁니다.
    const files = b.libFiles.slice(0, 20)
      .map(f => ({ name: clip_(f && f.name, 200), type: String((f && f.type) || '').slice(0, 100), url: String((f && f.url) || '') }))
      .filter(f => PHOTO_URL_RE.test(f.url));
    if (!files.length) throw new Error('no file');
    // 목록 그림: 앞에서 보낸 그림(첫 자료의 첫 페이지)을 쓰고, 없으면 첫 번째 사진을 씁니다
    const thumb = String(b.libThumb || '');
    const firstImg = files.find(f => f.type.indexOf('image/') === 0);
    row.fileUrl = PHOTO_URL_RE.test(thumb) ? thumb : (firstImg ? firstImg.url : '');
    row.body = JSON.stringify({ text: row.body, files: files });
  }
  if (b.board === 'calendar') {
    // 목회달력: 교회 행사 / 연합회 행사 구분과 사진 여러 장
    row.category = EVENT_CATEGORIES.includes(String(b.category)) ? String(b.category) : '교회';
    row.images = JSON.stringify(validImages_(b.images));
  }
  appendRow_(postSheet_(), row);
  if (!parentId) notifyNewPost_(row, b);   // 새 글만 텔레그램으로 알립니다 (답글은 제외)
  if (!parentId) notifyCalendar_(b, title, row.fileUrl);
  return { ok: true, id: row.id };
}

// 같은 게시판·같은 부모 글에서 제목, 내용, 첨부 파일 이름이 같고 최근 10분 안에 올라온 글을 찾습니다
const DUP_WINDOW_MS = 10 * 60 * 1000;
function findDuplicatePost_(b, title, parentId) {
  const since = Date.now() - DUP_WINDOW_MS;
  const body = clip_(b.body, LIMITS.body);
  const fileName = b.fileData ? clip_(b.fileName, 255) : '';
  const rows = readRows_(postSheet_());
  return rows.find(r =>
    String(r.board) === String(b.board) &&
    String(r.parentId || '') === parentId &&
    String(r.title || '') === title &&
    String(r.body || '') === body &&
    String(r.fileName || '') === fileName &&
    Number(r.createdAt) >= since
  ) || null;
}

function updatePost_(b, admin) {
  const row = findPost_(b.id);
  // 목회달력 행사는 관리자만 고칠 수 있습니다 (행사 페이지에서 수정)
  if (String(row.board) === 'calendar' && !admin) throw new Error('관리자만 수정할 수 있습니다.');
  checkPassword_(row, b, admin);
  const title = clip_(b.title, LIMITS.title);
  if (!title) throw new Error('title required');
  // 수정한 내용도 같은 기준으로 검사합니다
  assertClean_([title, b.link, b.body], row.board);
  if (['shops','news'].includes(String(row.board))) trashRemovedShopFiles_(row.body, b.body);
  const changes = {
    title: title,
    link: clip_(b.link, LIMITS.link),
    body: String(row.board) === 'photo' ? row.body : clip_(b.body, LIMITS.body),
    updatedAt: Date.now()
  };
  if (String(row.board) === 'calendar') {
    changes.category = EVENT_CATEGORIES.includes(String(b.category)) ? String(b.category) : (String(row.category || '교회'));
    if (Array.isArray(b.images)) changes.images = JSON.stringify(validImages_(b.images));
  }
  setRow_(postSheet_(), row._row, changes);
  return { ok: true };
}

function deletePost_(b, admin) {
  const row = findPost_(b.id);
  if (String(row.board) === 'calendar' && !admin) throw new Error('관리자만 삭제할 수 있습니다.');
  checkPassword_(row, b, admin);
  if (row.fileId) {
    try { DriveApp.getFileById(String(row.fileId)).setTrashed(true); } catch (_) {}
  }
  if (['shops','news','photo','library'].includes(String(row.board))) trashShopFiles_(row.body);
  const sh = postSheet_();
  const all = readRows_(sh);
  // 이 글과, 이 글에 달린 답글·답글의 답글까지 모두 찾아서 지웁니다 (아래에서 위로 지워야 줄 번호가 밀리지 않습니다)
  const gone = new Set([String(row.id)]);
  let grew = true;
  while (grew) {
    grew = false;
    all.forEach(r => { if (r.parentId && gone.has(String(r.parentId)) && !gone.has(String(r.id))) { gone.add(String(r.id)); grew = true; } });
  }
  all.filter(r => gone.has(String(r.id))).map(r => r._row).sort((a, b) => b - a).forEach(n => sh.deleteRow(n));
  return { ok: true };
}

/* 좋아요 · 조회수 한 칸을 올리거나 내립니다. 여러 사람이 동시에 눌러도 숫자가 빠지지 않도록 잠금을 씁니다. */
function bumpCount_(b, field, delta) {
  if (!ALLOWED_BOARDS.includes(b.board)) throw new Error('unknown board');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = postSheet_();
    const row = findPost_(b.id);
    if (String(row.board) !== String(b.board)) throw new Error('not found');
    const next = Math.max(0, (Number(row[field]) || 0) + delta);
    setRow_(sh, row._row, { [field]: next });
    return next;
  } finally {
    lock.releaseLock();
  }
}

function checkPassword_(row, b, admin) {
  // 관리자 전용 게시판의 글은 관리자 비밀번호가 맞아야만 고치거나 지울 수 있습니다.
  if (ADMIN_ONLY_BOARDS.includes(String(row.board)) && !admin) throw new Error('wrong password');
  if (admin) return;
  if (!row.pwHash || hash_(String(b.password || '')) !== String(row.pwHash)) {
    throw new Error('wrong password');
  }
}

function findPost_(id) {
  const row = readRows_(postSheet_()).find(r => String(r.id) === String(id || ''));
  if (!row) throw new Error('not found');
  return row;
}

/* 좋은 가게 소개: 사진 한 장을 올리고 주소(URL)를 돌려줍니다. 글은 따로 create 로 등록합니다. */
function uploadFile_(b, admin) {
  if (!['shops','news','photo','library','calendar'].includes(b.board)) throw new Error('unknown board');
  if (String(b.password || '').length < 4) throw new Error('password required');
  // 행사 사진은 관리자와 등록된 회원 모두 올릴 수 있습니다
  if (b.board === 'calendar' && !admin) requireMember_(String(b.password || ''));
  if (!b.fileData) throw new Error('no file');
  if ((b.board === 'shops' || b.board === 'photo' || b.board === 'calendar') && !String(b.fileType || '').startsWith('image/')) throw new Error('image only');
  assertClean_([b.fileName], b.board);
  const f = saveFile_(b);
  return { ok: true, url: f.url, id: f.id };
}

/* 행사 사진 추가: 관리자와 등록된 회원 모두 할 수 있습니다. 기존 사진 뒤에 붙이고 최대 10장까지 둡니다. */
function eventPhotos_(admin, b) {
  if (!admin) requireMember_(String(b.password || ''));
  const row = findPost_(b.id);
  if (String(row.board) !== 'calendar') throw new Error('not found');
  const have = parseImages_(row.images);
  const add = validImages_(b.images).filter(u => !have.includes(u));
  const all = have.concat(add).slice(0, EVENT_MAX_IMAGES);
  setRow_(postSheet_(), row._row, { images: JSON.stringify(all), updatedAt: Date.now() });
  return { ok: true, images: all };
}

/* 가게 수정으로 빠진 사진·지도를 휴지통으로 보냅니다. 새 내용을 읽지 못하면 아무 것도 지우지 않습니다. */
function trashRemovedShopFiles_(oldBody, newBody) {
  let n;
  try { n = JSON.parse(String(newBody || '{}')); } catch (_) { return; }
  const keep = (n.images || []).concat((n.files || []).map(f => f && f.url), n.mapUrl ? [n.mapUrl] : []).map(String);
  let o = {};
  try { o = JSON.parse(String(oldBody || '{}')); } catch (_) { return; }
  (o.images || []).concat((o.files || []).map(f => f && f.url), o.mapUrl ? [o.mapUrl] : []).forEach(u => {
    if (keep.includes(String(u))) return;
    const m = String(u).match(/[?&]id=([^&]+)/);
    if (m) { try { DriveApp.getFileById(m[1]).setTrashed(true); } catch (_) {} }
  });
}

/* 가게를 지울 때 함께 올라간 사진과 지도도 휴지통으로 보냅니다. */
function trashShopFiles_(body) {
  try {
    const d = JSON.parse(String(body || '{}'));
    const urls = (d.images || []).concat((d.files || []).map(f => f && f.url), d.mapUrl ? [d.mapUrl] : []);
    urls.forEach(u => {
      const m = String(u).match(/[?&]id=([^&]+)/);
      if (m) { try { DriveApp.getFileById(m[1]).setTrashed(true); } catch (_) {} }
    });
  } catch (_) {}
}

function saveFile_(b) {
  const bytes = Utilities.base64Decode(String(b.fileData));
  // 파일공유 게시판은 50MB, 나머지 게시판은 10MB까지 올릴 수 있습니다.
  // 성경각권 자료실은 파일 크기 한도를 두지 않습니다.
  const limit = b.board === 'library' ? Infinity : (b.board === 'files' ? MAX_FILE_BYTES_FILES : MAX_FILE_BYTES);
  if (bytes.length > limit) throw new Error('file too large');
  const type = String(b.fileType || 'application/octet-stream');
  const name = String(b.fileName || 'file').slice(0, 200);
  const blob = Utilities.newBlob(bytes, type, name);
  const folder = DriveApp.getFolderById(props_().getProperty('FOLDER_ID'));
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return {
    id: file.getId(),
    name: name,
    type: type,
    url: 'https://drive.google.com/uc?export=view&id=' + file.getId()
  };
}

/* ---------- 구글 캘린더 알림 ---------- */
// 새 글이 올라오면 내 구글 캘린더에 팝업 알림 일정을 만듭니다. 캘린더 오류가 나도 글 등록은 됩니다.
function notifyCalendar_(b, title, fileUrl) {
  const label = NOTIFY_BOARDS[b.board];
  if (!label) return;
  try {
    const cal = CalendarApp.getDefaultCalendar();
    const now = new Date();
    const end = new Date(now.getTime() + 30 * 60 * 1000);
    const lines = ['[' + label + '] 새 글이 올라왔습니다.'];
    if (b.author) lines.push('올린 사람: ' + b.author);
    if (fileUrl) lines.push('파일: ' + fileUrl);
    const ev = cal.createEvent('[' + label + '] ' + title, now, end, { description: lines.join('\n') });
    ev.addPopupReminder(0);
  } catch (err) {
    Logger.log('calendar notify failed: ' + err.message);
  }
}

/* ---------- 금지어 검사 도우미 ---------- */
// 띄어쓰기와 문장부호를 없애고 비교해서 "씨 발"처럼 띄워 쓴 말도 찾습니다.
function normText_(s) {
  return String(s || '').toLowerCase().replace(/[\s\-_.,!?~`'"()\[\]{}<>|\/\\:;*#@&^%$+=·…]/g, '');
}

/* 걸린 분류 이름을 돌려주고, 없으면 빈 문자열을 돌려줍니다. */
function censorCheck_(texts) {
  const joined = texts.map(normText_).join('\n');
  for (const group of CENSOR) {
    if (group.words.some(w => joined.includes(normText_(w)))) return group.cat;
  }
  return '';
}

function assertClean_(texts, board) {
  if (CENSOR_EXEMPT_BOARDS.includes(String(board || ''))) return;
  const bad = censorCheck_(texts);
  if (bad) throw new Error('등록할 수 없는 내용이 포함되어 있습니다 (' + bad + '). 내용을 고쳐 주세요.');
}

/* ---------- 관리자 확인 ---------- */
/* 로그인: 처음 쓰는 비밀번호면 이름을 등록하고, 다음부터는 이름이 맞는지 확인합니다. */
function memberLogin_(b) {
  const pw = String(b.password || '');
  if (pw.length < 4) return { ok: false, error: '비밀번호는 4자 이상 입력해 주세요.' };
  const sh = ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS);
  const ph = hash_(pw);
  const found = readRows_(sh).find(r => String(r.pwHash) === ph);
  const name = clip_(b.name, LIMITS.author);
  if (!name) return { ok: true, status: found ? 'exists' : 'new' };
  if (found) {
    if (String(found.name).trim() !== name) return { ok: false, error: '이미 다른 사용자가 사용하는 비밀번호입니다. 다른 비밀번호를 사용해 주세요.' };
    return { ok: true, status: 'exists', name: name };
  }
  appendRow_(sh, { pwHash: ph, name: name, createdAt: Date.now() });
  return { ok: true, status: 'new', name: name };
}

/* 관리자 전용: 회원 수, 게시판별 글 수, 성경통독 현황 */
/* ---------- 로그인 안내: 내가 쓴 글과 그 글에 달린 답글 ----------
   같은 비밀번호면 어느 기기에서든 같은 사람으로 보고, 마지막으로 확인한 답글 번호를 서버에 기억합니다. */
const NOTICE_BOARDS_ = ['service', 'bulletin', 'photo', 'music', 'articles', 'news'];
const NOTICE_KEEP_ = 400;

function notice_(b, admin) {
  const name = String(b.name || '').slice(0, 40);
  const pw = String(b.password || '');
  if (!name || !pw) return { ok: false, error: 'login required' };
  const ph = hash_(pw);
  const isMember = readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS)).some(r => String(r.pwHash) === ph);
  if (!admin && !isMember) return { ok: false, error: 'login required' };

  const rows = readRows_(postSheet_()).filter(r => NOTICE_BOARDS_.includes(String(r.board)));
  const mine = rows.filter(r => !r.parentId && String(r.author) === name);
  const myBoard = {};
  mine.forEach(r => { myBoard[String(r.id)] = String(r.board); });
  const replies = rows.filter(r => r.parentId && myBoard[String(r.parentId)] && String(r.author) !== name);

  const boards = {};
  mine.forEach(r => {
    const k = String(r.board);
    boards[k] = boards[k] || { posts: 0, replies: 0, newReplies: 0 };
    boards[k].posts++;
  });

  // 마지막으로 확인한 답글 번호 목록 (처음이면 기록이 없습니다)
  let seen = null;
  try { seen = JSON.parse(props_().getProperty('seen_' + ph) || 'null'); } catch (err) { seen = null; }
  const first = !Array.isArray(seen);
  const seenSet = new Set(first ? [] : seen.map(String));

  let newReplies = 0;
  replies.forEach(r => {
    const k = myBoard[String(r.parentId)];
    boards[k].replies++;
    if (!first && !seenSet.has(String(r.id))) { boards[k].newReplies++; newReplies++; }
  });

  // 지금 본 답글 번호를 저장합니다 (너무 많아지지 않도록 최근 것만 남깁니다)
  props_().setProperty('seen_' + ph, JSON.stringify(replies.map(r => String(r.id)).slice(-NOTICE_KEEP_)));

  return { ok: true, first: first, name: name, totalPosts: mine.length, totalReplies: replies.length, newReplies: newReplies, boards: boards };
}

/* 관리자 전용: 성경통독 상황 (이름별 진도, 일간·주간·월간·년간 독서량) */
function bibleStats_(admin) {
  if (!admin) return { ok: false, error: '관리자만 볼 수 있습니다.' };
  const names = {};
  readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS)).forEach(r => { names[String(r.pwHash)] = String(r.name || ''); });
  const today = kstDay_(Date.now());
  const thisMon = mondayOf_(today);
  const thisMonth = today.slice(0, 7), thisYear = today.slice(0, 4);
  const days = [], weeks = [], months = [];
  for (let i = 29; i >= 0; i--) days.push(addDays_(today, -i));
  for (let i = 11; i >= 0; i--) weeks.push(addDays_(thisMon, -7 * i));
  for (let i = 11; i >= 0; i--) months.push(addMonths_(thisMonth, -i));
  const parsed = readRows_(ensureSheet_(BIBLE_SHEET, BIBLE_HEADERS)).map(r => {
    let d = null;
    try { d = JSON.parse(String(r.data || '{}')); } catch (_) {}
    return { pwHash: String(r.pwHash), read: (d && d.read) || {} };
  });
  // 년간 칸: 가장 이른 독서 해부터 올해까지
  let minYear = Number(thisYear);
  parsed.forEach(p => Object.keys(p.read).forEach(k => {
    const v = Number(p.read[k]);
    if (v > 1e11) minYear = Math.min(minYear, Number(kstDay_(v).slice(0, 4)));
  }));
  const years = [];
  for (let y = minYear; y <= Number(thisYear); y++) years.push(String(y));
  const cnt = { day: {}, week: {}, month: {}, year: {} };
  let undated = 0;
  const people = parsed.map(p => {
    const per = { total: 0, last: 0, day: 0, week: 0, month: 0, year: 0 };
    Object.keys(p.read).forEach(k => {
      per.total += 1;
      const v = Number(p.read[k]);
      if (!(v > 1e11)) { undated += 1; return; }   // 날짜 기록 이전에 읽은 장
      const d = kstDay_(v);
      const b = { day: d, week: mondayOf_(d), month: d.slice(0, 7), year: d.slice(0, 4) };
      per.last = Math.max(per.last, v);
      ['day', 'week', 'month', 'year'].forEach(t => { cnt[t][b[t]] = (cnt[t][b[t]] || 0) + 1; });
      if (b.day === today) per.day += 1;
      if (b.week === thisMon) per.week += 1;
      if (b.month === thisMonth) per.month += 1;
      if (b.year === thisYear) per.year += 1;
    });
    return { key: p.pwHash, name: names[p.pwHash] || '이름 없음', total: per.total, last: per.last, day: per.day, week: per.week, month: per.month, year: per.year };
  }).filter(p => p.total > 0).sort((a, b) => b.total - a.total);
  const pick = (keys, t) => keys.map(k => ({ k: k, n: cnt[t][k] || 0 }));
  return {
    ok: true,
    generatedAt: Date.now(),
    series: { day: pick(days, 'day'), week: pick(weeks, 'week'), month: pick(months, 'month'), year: pick(years, 'year') },
    people: people,
    undated: undated
  };
}

/* 날짜 도우미 (한국 시간 기준, 'YYYY-MM-DD' 문자로 다룹니다) */
function kstDay_(ts) { return Utilities.formatDate(new Date(Number(ts)), 'Asia/Seoul', 'yyyy-MM-dd'); }
function addDays_(ymd, n) { const d = new Date(ymd + 'T00:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
function mondayOf_(ymd) { const dow = new Date(ymd + 'T00:00:00Z').getUTCDay(); return addDays_(ymd, -((dow + 6) % 7)); }
function addMonths_(ym, n) { const y = Number(ym.slice(0, 4)), m = Number(ym.slice(5, 7)) - 1 + n; return new Date(Date.UTC(y, m, 1)).toISOString().slice(0, 7); }

function adminStats_(admin) {
  if (!admin) return { ok: false, error: '관리자만 볼 수 있습니다.' };
  const members = readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS)).filter(r => String(r.pwHash || '').length > 0).length;
  const counts = {};
  ALLOWED_BOARDS.forEach(b => { counts[b] = { board: b, posts: 0, replies: 0 }; });
  readRows_(postSheet_()).forEach(r => {
    const b = String(r.board || '');
    if (!counts[b]) counts[b] = { board: b, posts: 0, replies: 0 };
    if (String(r.parentId || '')) counts[b].replies += 1; else counts[b].posts += 1;
  });
  const weekAgo = Date.now() - 7 * 24 * 60 * 60 * 1000;
  let readers = 0, activeWeek = 0, chapters = 0;
  readRows_(ensureSheet_(BIBLE_SHEET, BIBLE_HEADERS)).forEach(r => {
    let d = null;
    try { d = JSON.parse(String(r.data || '{}')); } catch (_) {}
    const n = d && d.read ? Object.keys(d.read).length : 0;
    if (n > 0) readers += 1;
    if (n > 0 && Number(r.updatedAt) >= weekAgo) activeWeek += 1;
    chapters += n;
  });
  return { ok: true, members: members, boards: Object.values(counts), bible: { readers: readers, activeWeek: activeWeek, chapters: chapters }, generatedAt: Date.now() };
}

/* ---------- 방문 기록: 탭을 연 날짜·시각과 로그인한 회원 (오늘 방문 횟수, 회원별 마지막 방문) ---------- */
const VISIT_SHEET = 'visits';
const VISIT_HEADERS = ['day', 'at', 'pwHash'];
// 날짜 칸이 Sheets에서 날짜로 바뀌지 않도록 앞에 d를 붙여 저장합니다
function visit_(b) {
  const sh = ensureSheet_(VISIT_SHEET, VISIT_HEADERS);
  const now = Date.now();
  const day = 'd' + Utilities.formatDate(new Date(now), 'Asia/Seoul', 'yyyy-MM-dd');
  const pw = String(b.password || '');
  if (b.record) appendRow_(sh, { day: day, at: now, pwHash: pw.length >= 4 ? hash_(pw) : '' });
  const today = readRows_(sh).filter(r => String(r.day) === day).length;
  return { ok: true, today: today };
}

/* 관리자 목록에서 숨긴 회원 (로그인과 기록은 그대로, 회원 목록에서만 안 보입니다). 스크립트 속성에 저장합니다. */
function hiddenMembers_() {
  try { return JSON.parse(props_().getProperty('HIDDEN_MEMBERS') || '{}') || {}; } catch (e) { return {}; }
}

function memberHide_(admin, b) {
  if (!admin) return { ok: false, error: '관리자만 할 수 있습니다.' };
  const key = String(b.key || '');
  if (!key) return { ok: false, error: '회원을 찾지 못했습니다.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const m = readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS)).find(r => String(r.pwHash) === key);
    if (!m) return { ok: false, error: '회원을 찾지 못했습니다.' };
    const h = hiddenMembers_();
    if (b.hide === false) delete h[key]; else h[key] = 1;
    props_().setProperty('HIDDEN_MEMBERS', JSON.stringify(h));
    return { ok: true, hidden: !!h[key] };
  } finally {
    lock.releaseLock();
  }
}

/* 관리자 전용: 전체 회원 이름, 가입 시각, 마지막 방문 시각 */
function adminMembers_(admin) {
  if (!admin) return { ok: false, error: '관리자만 볼 수 있습니다.' };
  const last = {};
  const visits = {};   // 회원별 방문 횟수 (페이지를 열 때마다 한 번씩 기록됩니다)
  readRows_(ensureSheet_(VISIT_SHEET, VISIT_HEADERS)).forEach(r => {
    const k = String(r.pwHash || '');
    if (!k) return;
    const t = Number(r.at) || 0;
    visits[k] = (visits[k] || 0) + 1;
    if (t > (last[k] || 0)) last[k] = t;
  });
  const hiddenSet = hiddenMembers_();
  const members = readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS))
    .filter(r => String(r.pwHash || '').length > 0)
    .map(r => ({ key: String(r.pwHash), name: String(r.name || ''), joinedAt: Number(r.createdAt) || 0, lastVisit: last[String(r.pwHash)] || 0, visits: visits[String(r.pwHash)] || 0, hidden: !!hiddenSet[String(r.pwHash)] }))
    .sort((a, b) => (b.lastVisit - a.lastVisit) || (b.joinedAt - a.joinedAt));
  return { ok: true, members: members };
}

/* 성경통독 기록: 등록된 번호(비밀번호)별로 서버에 저장해서 여러 기기에서 같이 봅니다. */
function requireMember_(pw) {
  if (pw.length < 4) throw new Error('password required');
  const ph = hash_(pw);
  const found = readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS)).some(r => String(r.pwHash) === ph);
  if (!found) throw new Error('not registered');
  return ph;
}

function bibleGet_(b) {
  const ph = requireMember_(String(b.password || ''));
  const row = readRows_(ensureSheet_(BIBLE_SHEET, BIBLE_HEADERS)).find(r => String(r.pwHash) === ph);
  let data = { read: {}, resume: null };
  if (row && row.data) {
    try { data = JSON.parse(String(row.data)); } catch (_) {}
  }
  return { ok: true, data: data };
}

function bibleSave_(b) {
  const ph = requireMember_(String(b.password || ''));
  const d = (b.data && typeof b.data === 'object') ? b.data : {};
  const text = JSON.stringify({ read: d.read || {}, resume: d.resume || null, off: d.off || {}, pos: d.pos || {}, v: Number(d.v) || 0, rv: Number(d.rv) || 0, done: Array.isArray(d.done) ? d.done.slice(0, 500).map(Number) : [] });
  if (text.length > 45000) throw new Error('too large');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = ensureSheet_(BIBLE_SHEET, BIBLE_HEADERS);
    const row = readRows_(sh).find(r => String(r.pwHash) === ph);
    if (row && row.data) keepBackup_(ph, row, false);
    const obj = { pwHash: ph, data: text, updatedAt: Date.now() };
    if (row) setRow_(sh, row._row, obj); else appendRow_(sh, obj);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/* 이전 기록을 백업합니다. 같은 회원은 30분 간격으로만 남기고, 복원 직전에는 무조건 남깁니다. (잠금 안에서 호출) */
function keepBackup_(ph, row, force) {
  const bk = ensureSheet_(BACKUP_SHEET, BACKUP_HEADERS);
  const mine = readRows_(bk).filter(r => String(r.pwHash) === ph);
  const latest = mine.reduce((m, r) => Math.max(m, Number(r.at) || 0), 0);
  const at = Number(row.updatedAt) || Date.now();
  if (!force && latest && at - latest < BACKUP_GAP_MS) return;
  appendRow_(bk, { pwHash: ph, at: at, data: String(row.data) });
  const all = mine.concat([{ _row: bk.getLastRow(), at: at }]);
  if (all.length > BACKUP_KEEP) {
    const old = all.slice().sort((x, y) => (Number(x.at) || 0) - (Number(y.at) || 0)).slice(0, all.length - BACKUP_KEEP);
    old.map(r => r._row).sort((x, y) => y - x).forEach(n => bk.deleteRow(n));
  }
}

function countRead_(data) {
  try { const d = JSON.parse(String(data || '{}')); return Object.keys((d && d.read) || {}).length; } catch (_) { return 0; }
}

/* 관리자 전용: 회원 한 명의 저장된 이전 기록 목록 (최신순) */
function bibleBackups_(admin, b) {
  if (!admin) return { ok: false, error: '관리자만 할 수 있습니다.' };
  const key = String(b.key || '');
  if (!key) return { ok: false, error: '회원을 찾지 못했습니다.' };
  const items = readRows_(ensureSheet_(BACKUP_SHEET, BACKUP_HEADERS))
    .filter(r => String(r.pwHash) === key)
    .map(r => ({ at: Number(r.at) || 0, count: countRead_(r.data) }))
    .sort((x, y) => y.at - x.at);
  return { ok: true, items: items };
}

/* 관리자 전용: 저장된 이전 기록 한 개의 읽음 기록 */
function bibleBackupGet_(admin, b) {
  if (!admin) return { ok: false, error: '관리자만 볼 수 있습니다.' };
  const key = String(b.key || ''), at = Number(b.at) || 0;
  const r = readRows_(ensureSheet_(BACKUP_SHEET, BACKUP_HEADERS)).find(x => String(x.pwHash) === key && (Number(x.at) || 0) === at);
  if (!r) return { ok: false, error: '저장된 기록을 찾지 못했습니다.' };
  let data = { read: {} };
  try { data = JSON.parse(String(r.data || '{}')); } catch (_) {}
  return { ok: true, read: (data && data.read) || {} };
}

/* 관리자 전용: 저장된 이전 기록으로 되돌리기 (되돌리기 전의 현재 기록도 먼저 백업합니다) */
function bibleRestore_(admin, b) {
  if (!admin) return { ok: false, error: '관리자만 할 수 있습니다.' };
  const key = String(b.key || ''), at = Number(b.at) || 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const bk = ensureSheet_(BACKUP_SHEET, BACKUP_HEADERS);
    const src = readRows_(bk).find(x => String(x.pwHash) === key && (Number(x.at) || 0) === at);
    if (!src) return { ok: false, error: '저장된 기록을 찾지 못했습니다.' };
    const sh = ensureSheet_(BIBLE_SHEET, BIBLE_HEADERS);
    const cur = readRows_(sh).find(r => String(r.pwHash) === key);
    if (cur && cur.data) keepBackup_(key, cur, true);
    // 되돌린 시각(rv)을 함께 저장합니다. 회원 기기는 이 값이 새로워지면 자기 기록을 버리고 이 기록을 따릅니다.
    let restored = {};
    try { restored = JSON.parse(String(src.data || '{}')) || {}; } catch (_) {}
    const now = Date.now();
    restored.rv = now;
    const obj = { pwHash: key, data: JSON.stringify(restored), updatedAt: now };
    if (cur) setRow_(sh, cur._row, obj); else appendRow_(sh, obj);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/* 관리자 전용: 같은 사람이 새 이름으로 다시 들어온 경우, 다른 회원(from)의 통독 기록을 이 회원(key)에게 복사합니다.
   복사 전 이 회원의 현재 기록은 먼저 백업합니다. */
function bibleCopy_(admin, b) {
  if (!admin) return { ok: false, error: '관리자만 할 수 있습니다.' };
  const key = String(b.key || ''), from = String(b.from || '');
  if (!key || !from || key === from) return { ok: false, error: '복사할 회원을 골라 주세요.' };
  const members = readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS));
  if (!members.some(r => String(r.pwHash) === key) || !members.some(r => String(r.pwHash) === from)) {
    return { ok: false, error: '회원을 찾지 못했습니다.' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = ensureSheet_(BIBLE_SHEET, BIBLE_HEADERS);
    const src = readRows_(sh).find(r => String(r.pwHash) === from);
    if (!src || !src.data) return { ok: false, error: '복사할 통독 기록이 없습니다.' };
    const cur = readRows_(sh).find(r => String(r.pwHash) === key);
    if (cur && cur.data) keepBackup_(key, cur, true);
    let copied = {};
    try { copied = JSON.parse(String(src.data || '{}')) || {}; } catch (_) {}
    const now = Date.now();
    copied.rv = now;
    const obj = { pwHash: key, data: JSON.stringify(copied), updatedAt: now };
    if (cur) setRow_(sh, cur._row, obj); else appendRow_(sh, obj);
    return { ok: true, chapters: Object.keys(copied.read || {}).length };
  } finally {
    lock.releaseLock();
  }
}

/* 관리자 전용: 회원 한 명의 성경통독 읽음 기록 (통독표 보기용) */
function bibleMemberGet_(admin, b) {
  if (!admin) return { ok: false, error: '관리자만 볼 수 있습니다.' };
  const key = String(b.key || '');
  const m = key ? readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS)).find(r => String(r.pwHash) === key) : null;
  if (!m) return { ok: false, error: '회원을 찾지 못했습니다.' };
  const row = readRows_(ensureSheet_(BIBLE_SHEET, BIBLE_HEADERS)).find(r => String(r.pwHash) === key);
  let data = { read: {} };
  if (row && row.data) { try { data = JSON.parse(String(row.data)); } catch (_) {} }
  return { ok: true, name: String(m.name || ''), data: { read: data.read || {} } };
}

/* 관리자 전용: 회원 통독표 고치기. add에 있는 장은 읽음으로, remove에 있는 장은 안 읽음으로 바꿉니다 ('책번호-장' 형식).
   고치기 전 현재 기록은 먼저 백업하고, 고친 시각(rv)을 저장해 회원 기기가 이 기록을 따르게 합니다. */
function bibleMemberEdit_(admin, b) {
  if (!admin) return { ok: false, error: '관리자만 할 수 있습니다.' };
  const key = String(b.key || '');
  if (!key || !readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS)).some(r => String(r.pwHash) === key)) {
    return { ok: false, error: '회원을 찾지 못했습니다.' };
  }
  const ok = k => /^\d{1,2}-\d{1,3}$/.test(k);
  const add = (Array.isArray(b.add) ? b.add : []).map(String).filter(ok).slice(0, 1200);
  const remove = (Array.isArray(b.remove) ? b.remove : []).map(String).filter(ok).slice(0, 1200);
  if (!add.length && !remove.length) return { ok: false, error: '바뀐 장이 없습니다.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = ensureSheet_(BIBLE_SHEET, BIBLE_HEADERS);
    const cur = readRows_(sh).find(r => String(r.pwHash) === key);
    let data = {};
    if (cur && cur.data) { keepBackup_(key, cur, true); try { data = JSON.parse(String(cur.data)) || {}; } catch (_) {} }
    data.read = data.read || {};
    const now = Date.now();
    add.forEach(k => { if (!data.read[k]) data.read[k] = now; });
    remove.forEach(k => { delete data.read[k]; });
    data.rv = now;
    const text = JSON.stringify(data);
    if (text.length > 45000) return { ok: false, error: '기록이 너무 큽니다.' };
    const obj = { pwHash: key, data: text, updatedAt: now };
    if (cur) setRow_(sh, cur._row, obj); else appendRow_(sh, obj);
    return { ok: true, chapters: Object.keys(data.read).length };
  } finally {
    lock.releaseLock();
  }
}

/* 관리자 전용: 회원 삭제 (로그인 정보와 성경통독 기록을 지웁니다. 작성한 글은 남깁니다) */
function memberDelete_(admin, b) {
  if (!admin) return { ok: false, error: '관리자만 할 수 있습니다.' };
  const key = String(b.key || '');
  if (!key) return { ok: false, error: '회원을 찾지 못했습니다.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const msh = ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS);
    const m = readRows_(msh).find(r => String(r.pwHash) === key);
    if (!m) return { ok: false, error: '회원을 찾지 못했습니다.' };
    msh.deleteRow(m._row);
    const bsh = ensureSheet_(BIBLE_SHEET, BIBLE_HEADERS);
    readRows_(bsh).filter(r => String(r.pwHash) === key)
      .sort((x, y) => y._row - x._row)
      .forEach(r => bsh.deleteRow(r._row));
    const msh2 = msgSheet_();
    readRows_(msh2).filter(r => String(r.memberKey) === key)
      .sort((x, y) => y._row - x._row)
      .forEach(r => msh2.deleteRow(r._row));
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 관리자 ↔ 회원 메세지 ----------
   관리자가 먼저 보내고, 회원은 관리자 메세지에 한 번씩만 답장할 수 있습니다. 회원이 먼저 보낼 수는 없습니다. */
const MSG_SHEET = 'messages';
const MSG_HEADERS = ['id', 'memberKey', 'sender', 'text', 'at', 'memberRead', 'adminRead'];
const MSG_MAX = 1000;

function msgSheet_() { return ensureSheet_(MSG_SHEET, MSG_HEADERS); }

function msgSend_(admin, b) {
  if (!admin) return { ok: false, error: '관리자만 보낼 수 있습니다.' };
  const text = clip_(b.text, MSG_MAX);
  if (!text) return { ok: false, error: '메세지 내용을 넣어 주세요.' };
  const members = readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS)).filter(r => String(r.pwHash || '').length > 0);
  let targets;
  if (String(b.key) === '*') {
    targets = members.map(r => String(r.pwHash));
  } else {
    const key = String(b.key || '');
    if (!members.some(r => String(r.pwHash) === key)) return { ok: false, error: '회원을 찾지 못했습니다.' };
    targets = [key];
  }
  if (!targets.length) return { ok: false, error: '보낼 회원이 없습니다.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = msgSheet_();
    const now = Date.now();
    targets.forEach(k => appendRow_(sh, { id: Utilities.getUuid(), memberKey: k, sender: 'adm', text: text, at: now, memberRead: '', adminRead: 'y' }));
    return { ok: true, sent: targets.length };
  } finally {
    lock.releaseLock();
  }
}

/* 관리자: 회원별 대화 목록 (최근 대화 순) */
function msgInbox_(admin) {
  if (!admin) return { ok: false, error: '관리자만 볼 수 있습니다.' };
  const names = {};
  readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS)).forEach(r => { names[String(r.pwHash)] = String(r.name || ''); });
  const by = {};
  readRows_(msgSheet_()).forEach(r => {
    const k = String(r.memberKey || '');
    if (!k) return;
    const t = { sender: String(r.sender), text: String(r.text || ''), at: Number(r.at) || 0, adminRead: String(r.adminRead || ''), readAt: String(r.sender) === 'adm' ? msgReadAt_(r) : null };
    const th = by[k] = by[k] || { key: k, name: names[k] || '(삭제된 회원)', last: null, unread: 0, count: 0 };
    th.count += 1;
    if (!th.last || t.at >= th.last.at) th.last = t;
    if (t.sender === 'mem' && t.adminRead !== 'y') th.unread += 1;
  });
  const threads = Object.keys(by).map(k => by[k]).map(th => ({
    key: th.key, name: th.name, unread: th.unread, count: th.count,
    last: { sender: th.last.sender, text: th.last.text.slice(0, 60), at: th.last.at, readAt: th.last.readAt }
  })).sort((a, b) => b.last.at - a.last.at);
  return { ok: true, threads: threads };
}

/* 관리자: 한 회원과의 대화 전체 (회원이 보낸 메세지는 읽음 처리) */
/* 보낸 메세지가 회원에게 읽혔는지: 읽은 시각(없으면 null). 예전 기록('y')은 시각을 모르므로 보낸 시각으로 봅니다 */
function msgReadAt_(r) {
  const v = String(r.memberRead || '');
  if (!v) return null;
  const n = Number(v);
  return n > 0 ? n : (Number(r.at) || 0);
}

function msgThread_(admin, b) {
  if (!admin) return { ok: false, error: '관리자만 볼 수 있습니다.' };
  const key = String(b.key || '');
  const sh = msgSheet_();
  const all = readRows_(sh).filter(r => String(r.memberKey) === key).sort((x, y) => (Number(x.at) || 0) - (Number(y.at) || 0));
  all.forEach(r => { if (String(r.sender) === 'mem' && String(r.adminRead) !== 'y') setRow_(sh, r._row, { adminRead: 'y' }); });
  const m = readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS)).find(r => String(r.pwHash) === key);
  return {
    ok: true,
    name: m ? String(m.name || '') : '(삭제된 회원)',
    messages: all.map(r => ({ sender: String(r.sender), text: String(r.text || ''), at: Number(r.at) || 0, readAt: String(r.sender) === 'adm' ? msgReadAt_(r) : null }))
  };
}

/* 회원: 내 대화 (count만 필요하면 mark=false, 대화를 여는 순간이면 mark=true로 읽음 처리) */
function msgMember_(b, mark) {
  const ph = requireMember_(String(b.password || ''));
  const sh = msgSheet_();
  const mine = readRows_(sh).filter(r => String(r.memberKey) === ph).sort((x, y) => (Number(x.at) || 0) - (Number(y.at) || 0));
  const unread = mine.filter(r => String(r.sender) === 'adm' && String(r.memberRead) === '').length;
  if (mark) mine.forEach(r => { if (String(r.sender) === 'adm' && String(r.memberRead) === '') setRow_(sh, r._row, { memberRead: String(Date.now()) }); });
  const last = mine[mine.length - 1];
  return {
    ok: true,
    unread: unread,
    canReply: !!last && String(last.sender) === 'adm',
    messages: mine.map(r => ({ sender: String(r.sender), text: String(r.text || ''), at: Number(r.at) || 0 }))
  };
}

/* 회원: 관리자에게 메세지 보내기 (회원이 먼저 보낼 수 있습니다) */
function msgReply_(b) {
  const ph = requireMember_(String(b.password || ''));
  const text = clip_(b.text, MSG_MAX);
  if (!text) return { ok: false, error: '내용을 넣어 주세요.' };
  const bad = censorCheck_([text]);
  if (bad) return { ok: false, error: '등록할 수 없는 내용이 포함되어 있습니다 (' + bad + '). 내용을 고쳐 주세요.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = msgSheet_();
    const mine = readRows_(sh).filter(r => String(r.memberKey) === ph).sort((x, y) => (Number(x.at) || 0) - (Number(y.at) || 0));
    appendRow_(sh, { id: Utilities.getUuid(), memberKey: ph, sender: 'mem', text: text, at: Date.now(), memberRead: 'y', adminRead: '' });
    const mem = readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS)).find(r => String(r.pwHash) === ph);
    msgNotifyCalendar_(mem ? String(mem.name || '') : '', text);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/* 회원이 메세지를 보내면 내 구글 캘린더에 팝업 알림을 남깁니다. 캘린더 오류가 나도 메세지는 저장됩니다. */
function msgNotifyCalendar_(name, text) {
  try {
    const cal = CalendarApp.getDefaultCalendar();
    const now = new Date();
    const end = new Date(now.getTime() + 30 * 60 * 1000);
    const who = name || '회원';
    const ev = cal.createEvent('[메세지] ' + who + '님이 메세지를 보냈습니다', now, end, { description: who + '님의 메세지:\n' + String(text).slice(0, 300) });
    ev.addPopupReminder(0);
  } catch (err) {
    Logger.log('calendar message notify failed: ' + err.message);
  }
}

/* ---------- 말씀카드 추첨 (관리자 전용) ----------
   출석과 뽑은 카드를 한 줄에 하나씩 저장해서 휴대폰과 컴퓨터가 같은 내용을 봅니다. */
const WC_SHEET = 'wordcard';
const WC_HEADERS = ['key', 'json', 'at'];

function wcGet_(admin) {
  if (!admin) return { ok: false, error: 'admin only' };
  const docs = {};
  readRows_(ensureSheet_(WC_SHEET, WC_HEADERS)).forEach(r => { if (r.key) docs[String(r.key)] = String(r.json || ''); });
  return { ok: true, docs: docs };
}

/* ops: [{ k: 'att/2026-12-31_…', v: '{…}' }] — v 가 비어 있으면 지웁니다 */
function wcSet_(admin, b) {
  if (!admin) return { ok: false, error: 'admin only' };
  const ops = Array.isArray(b.ops) ? b.ops.slice(0, 200) : [];
  if (!ops.length || ops.some(o => !/^(people|att|cards|conf)\/[\w-]{1,200}$/.test(String(o.k)) || String(o.v || '').length > 45000)) return { ok: false, error: 'bad request' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(WC_SHEET, WC_HEADERS), rowOf = {}, now = Date.now(), del = [];
    readRows_(sh).forEach(r => { rowOf[String(r.key)] = r._row; });
    const last = {};
    ops.forEach(o => { last[String(o.k)] = String(o.v || ''); });
    Object.keys(last).forEach(k => {
      if (!last[k]) { if (rowOf[k]) del.push(rowOf[k]); }
      else if (rowOf[k]) setRow_(sh, rowOf[k], { json: last[k], at: now });
      else appendRow_(sh, { key: k, json: last[k], at: now });
    });
    del.sort((x, y) => y - x).forEach(n => sh.deleteRow(n));
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 기도의 타임캡슐: 우림 · 둠밈 ----------
   관리자가 성도의 기도제목을 받아 말씀카드에 적어 넣습니다. 캡슐마다 15명까지 담고, 다 차면 잠깁니다.
   개봉 시각 전에는 관리자에게도 기도제목 내용을 보내지 않습니다.
   개봉 시각을 바꾸려면 CAP_OPEN_AT 만 고치세요. (한국 시간) */
const CAP_SHEET = 'capsule';
const CAP_HEADERS = ['id', 'side', 'json', 'at', 'card'];   // json: {name, text}, card: capcard 시트의 id
// 캡슐(모임): 우림·둠밈 15명씩, 교역자 4명, 다음세대 3명
const CAP_SIDES = { staff: '교역자', urim: '야긴', thummim: '보아스', next: '다음세대' };
const CAP_MAXES = { staff: 4, urim: 15, thummim: 15, next: 3 };
const CAP_MAX = 15;
const CAP_TEXT_MAX = 100;
const CAP_OPEN_AT = Date.parse('2027-12-31T22:00:00+09:00');
/* 말씀카드 그림. deck: 이름 없는 전체 카드 30장, named: 성도가 이미 뽑은 (이름 있는) 카드 */
const CAPCARD_SHEET = 'capcard';
const CAPCARD_HEADERS = ['id', 'kind', 'json', 'file', 'at'];   // json: {name, ref, drawn}
const CAPCARD_MAX = { deck: 30, named: 100 };

function capParse_(r) { try { return JSON.parse(String(r.json)) || {}; } catch (e) { return {}; } }
function capKey_(name) { return String(name || '').replace(/\s+/g, ''); }
function capRows_() {
  return readRows_(ensureSheet_(CAP_SHEET, CAP_HEADERS)).filter(r => r.id && CAP_SIDES[String(r.side)]);
}
function capCount_(rows, side) { return rows.filter(r => String(r.side) === side).length; }
function capCardRows_() {
  return readRows_(ensureSheet_(CAPCARD_SHEET, CAPCARD_HEADERS)).filter(r => r.id);
}
function capLocked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const out = fn();
    SpreadsheetApp.flush();
    return out;
  } finally {
    lock.releaseLock();
  }
}
function capAdminOnly_(admin) { if (!admin) throw new Error('관리자만 할 수 있습니다.'); }
function capNotOpened_() { if (Date.now() >= CAP_OPEN_AT) throw new Error('이미 개봉한 타임캡슐입니다.'); }

/* 몇 명이 찼는지 알려 줍니다. 기도제목 내용은 보내지 않고, 관리자에게만 넣은 분의 이름과 카드를 보냅니다. */
function capStatus_(admin) {
  const rows = capRows_(), now = Date.now();
  const counts = {};
  Object.keys(CAP_SIDES).forEach(s => { counts[s] = capCount_(rows, s); });
  const out = { ok: true, now: now, openAt: CAP_OPEN_AT, opened: now >= CAP_OPEN_AT, max: CAP_MAX, maxes: CAP_MAXES, counts: counts };
  if (admin) {
    out.names = rows.map(r => ({ id: String(r.id), side: String(r.side), name: String(capParse_(r).name || ''), card: String(r.card || '') }));
    out.cards = capCardRows_().map(r => {
      const d = capParse_(r);
      return { id: String(r.id), kind: String(r.kind), file: String(r.file), name: String(d.name || ''), ref: String(d.ref || ''), drawn: !!d.drawn };
    });
  }
  return out;
}

/* 카드가 있고, 다른 분의 기도제목이 적혀 있지 않은지 확인합니다 */
function capCheckCard_(rows, card, selfId) {
  if (!card) return;
  if (!capCardRows_().some(c => String(c.id) === card)) throw new Error('말씀카드를 찾지 못했습니다.');
  if (rows.some(r => String(r.card) === card && String(r.id) !== selfId)) throw new Error('이미 다른 분의 기도제목이 적힌 말씀카드입니다.');
}

function capPut_(admin, b) {
  capAdminOnly_(admin);
  const side = String(b.side || '');
  if (!Object.prototype.hasOwnProperty.call(CAP_SIDES, side)) throw new Error('캡슐을 찾을 수 없습니다.');
  const name = clip_(String(b.name || '').replace(/\s+/g, ' '), LIMITS.author);
  const text = String(b.text == null ? '' : b.text).replace(/\s+/g, ' ').trim();
  const card = String(b.card || '');
  if (!name) throw new Error('이름을 골라 주세요.');
  if (!text) throw new Error('기도제목을 적어 주세요.');
  if (text.length > CAP_TEXT_MAX) throw new Error('기도제목은 ' + CAP_TEXT_MAX + '자까지 쓸 수 있습니다.');
  capLocked_(() => {
    capNotOpened_();
    const rows = capRows_();
    const dup = rows.find(r => capCore_(capParse_(r).name) === capCore_(name));
    if (dup) throw new Error(name + ' 님의 기도제목은 이미 ' + CAP_SIDES[String(dup.side)] + ' 캡슐에 들어 있습니다.');
    if (capCount_(rows, side) >= CAP_MAXES[side]) throw new Error(CAP_SIDES[side] + '은(는) 이미 ' + CAP_MAXES[side] + '명이 다 찼습니다.');
    capCheckCard_(rows, card, '');
    appendRow_(ensureSheet_(CAP_SHEET, CAP_HEADERS), { id: Utilities.getUuid(), side: side, json: JSON.stringify({ name: name, text: text }), at: Date.now(), card: card });
  });
  return capStatus_(admin);
}

/* 넣은 기도제목의 말씀카드를 고르거나 바꿉니다 */
function capPick_(admin, b) {
  capAdminOnly_(admin);
  capLocked_(() => {
    capNotOpened_();
    const rows = capRows_(), row = rows.find(r => String(r.id) === String(b.id || ''));
    if (!row) throw new Error('기도제목을 찾지 못했습니다.');
    capCheckCard_(rows, String(b.card || ''), String(row.id));
    setRow_(ensureSheet_(CAP_SHEET, CAP_HEADERS), row._row, { card: String(b.card || '') });
  });
  return capStatus_(admin);
}

/* 잘못 넣은 기도제목을 뺍니다 (개봉 전까지). 잠긴 캡슐이면 다시 열려 한 자리가 생깁니다. */
function capRemove_(admin, b) {
  capAdminOnly_(admin);
  capLocked_(() => {
    capNotOpened_();
    const row = capRows_().find(r => String(r.id) === String(b.id || ''));
    if (!row) throw new Error('기도제목을 찾지 못했습니다.');
    ensureSheet_(CAP_SHEET, CAP_HEADERS).deleteRow(row._row);
  });
  return capStatus_(admin);
}

/* 말씀카드 그림 올리기 · 이름 고치기 · 지우기 */
function capCardAdd_(admin, b) {
  capAdminOnly_(admin);
  const kind = String(b.kind || '');
  if (!Object.prototype.hasOwnProperty.call(CAPCARD_MAX, kind)) throw new Error('카드 종류를 알 수 없습니다.');
  if (!b.fileData || !/^image\//.test(String(b.fileType || ''))) throw new Error('그림 파일만 올릴 수 있습니다.');
  const full = () => { if (capCardRows_().filter(r => String(r.kind) === kind).length >= CAPCARD_MAX[kind]) throw new Error('말씀카드는 ' + CAPCARD_MAX[kind] + '장까지 올릴 수 있습니다.'); };
  full();
  const f = saveFile_({ fileData: b.fileData, fileType: b.fileType, fileName: 'capcard.jpg' });
  capLocked_(() => {
    full();
    appendRow_(ensureSheet_(CAPCARD_SHEET, CAPCARD_HEADERS), { id: Utilities.getUuid(), kind: kind, file: f.id, at: Date.now(),
      json: JSON.stringify({ name: clip_(b.name, LIMITS.author), ref: clip_(b.ref, 40), drawn: false }) });
  });
  return capStatus_(admin);
}

function capCardSet_(admin, b) {
  capAdminOnly_(admin);
  capLocked_(() => {
    const row = capCardRows_().find(r => String(r.id) === String(b.id || ''));
    if (!row) throw new Error('말씀카드를 찾지 못했습니다.');
    const d = capParse_(row);
    if (b.name !== undefined) d.name = clip_(b.name, LIMITS.author);
    if (b.drawn !== undefined) d.drawn = !!b.drawn;
    setRow_(ensureSheet_(CAPCARD_SHEET, CAPCARD_HEADERS), row._row, { json: JSON.stringify(d) });
  });
  return capStatus_(admin);
}

function capCardDel_(admin, b) {
  capAdminOnly_(admin);
  const file = capLocked_(() => {
    const row = capCardRows_().find(r => String(r.id) === String(b.id || ''));
    if (!row) throw new Error('말씀카드를 찾지 못했습니다.');
    if (capRows_().some(r => String(r.card) === String(row.id))) throw new Error('기도제목이 적힌 말씀카드는 지울 수 없습니다.');
    ensureSheet_(CAPCARD_SHEET, CAPCARD_HEADERS).deleteRow(row._row);
    return String(row.file);
  });
  try { DriveApp.getFileById(file).setTrashed(true); } catch (_) {}
  return capStatus_(admin);
}

/* ---------- 회원이 자기 기도카드를 직접 쓰기 ----------
   로그인한 회원의 이름(직분 뺀 이름)으로 자기 기도카드를 찾고, 받은 말씀카드나 아직 뽑히지 않은 카드를 보여 줍니다.
   다른 분의 이름과 기도제목은 보내지 않습니다. */
function capCore_(name) { return capKey_(name).replace(/(원로목사|목사|사모|전도사|장로|권사|집사|성도|형제|자매|학생|어린이|청년|님)+$/, ''); }
function capMember_(b) {
  const ph = requireMember_(String(b.password || ''));
  const m = readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS)).find(r => String(r.pwHash) === ph);
  const name = String(m && m.name || '').trim();
  if (!capCore_(name)) throw new Error('회원 이름이 없습니다. 관리자에게 이름을 등록해 달라고 해 주세요.');
  return name;
}
function capRefKey_(t) { const m = String(t || '').normalize('NFC').match(/([가-힣]+)\s*(\d+)\s*[:_]\s*(\d+)/); return m ? m[1] + ' ' + m[2] + ':' + m[3] : ''; }
function capDrawnRecs_() {
  const out = [];
  readRows_(ensureSheet_(WC_SHEET, WC_HEADERS)).forEach(r => {
    if (String(r.key).indexOf('cards/') !== 0) return;
    try { const v = JSON.parse(String(r.json)); if (v && v.name) out.push({ name: String(v.name), ref: String(v.ref || '') }); } catch (e) {}
  });
  return out;
}
/* 이 회원이 쓸 수 있는 말씀카드: 자기 카드(이름 있는 카드나 추첨 기록과 같은 구절) 또는 아직 아무도 뽑지 않은 카드 */
function capMineCards_(name, rows, selfId) {
  const core = capCore_(name), cards = capCardRows_().map(r => { const d = capParse_(r); return { id: String(r.id), kind: String(r.kind), file: String(r.file), name: String(d.name || ''), ref: String(d.ref || ''), drawn: !!d.drawn }; });
  const used = {}; rows.forEach(r => { if (r.card && String(r.id) !== selfId) used[String(r.card)] = 1; });
  const recs = capDrawnRecs_();
  const takenRef = {};
  recs.forEach(x => { const k = capRefKey_(x.ref); if (k) takenRef[k] = capCore_(x.name); });
  cards.forEach(c => { if (c.kind === 'named') { const k = capRefKey_(c.ref); if (k) takenRef[k] = capCore_(c.name); } });
  let own = cards.find(c => c.kind === 'named' && !used[c.id] && capCore_(c.name) === core);
  if (!own) {
    const rec = recs.find(x => capCore_(x.name) === core), k = rec && capRefKey_(rec.ref);
    own = k ? cards.find(c => c.kind === 'deck' && !used[c.id] && capRefKey_(c.ref) === k) : null;
  }
  const free = cards.filter(c => c.kind === 'deck' && !used[c.id] && !c.drawn && !takenRef[capRefKey_(c.ref)]);
  const pub = c => ({ id: c.id, file: c.file, ref: c.ref });
  return { own: own ? pub(own) : null, free: free.map(pub) };
}
function capMine_(b) {
  const name = capMember_(b), core = capCore_(name), rows = capRows_();
  const row = rows.find(r => capCore_(capParse_(r).name) === core);
  const st = capStatus_(false), c = capMineCards_(name, rows, row ? String(row.id) : '');
  st.name = name;
  st.mine = row ? { side: String(row.side), name: String(capParse_(row).name || ''), text: String(capParse_(row).text || ''), card: String(row.card || '') } : null;
  if (row && row.card && !(c.own && c.own.id === String(row.card))) {
    const cur = capCardRows_().find(r => String(r.id) === String(row.card));
    if (cur) c.cur = { id: String(cur.id), file: String(cur.file), ref: String(capParse_(cur).ref || '') };
  }
  st.own = c.own; st.free = c.free; st.cur = c.cur || null;
  return st;
}
function capPutMine_(b) {
  const who = capMember_(b), core = capCore_(who);
  const text = String(b.text == null ? '' : b.text).replace(/\s+/g, ' ').trim();
  const card = String(b.card || '');
  if (!text) throw new Error('기도제목을 적어 주세요.');
  if (text.length > CAP_TEXT_MAX) throw new Error('기도제목은 ' + CAP_TEXT_MAX + '자까지 쓸 수 있습니다.');
  // 명단의 이름(직분 포함)이 같은 사람이면 그 이름으로 적습니다
  let name = clip_(String(b.name || '').replace(/\s+/g, ' ').trim(), LIMITS.author);
  if (capCore_(name) !== core) name = who;
  capLocked_(() => {
    capNotOpened_();
    const rows = capRows_(), sh = ensureSheet_(CAP_SHEET, CAP_HEADERS);
    const row = rows.find(r => capCore_(capParse_(r).name) === core);
    if (card) {
      const c = capMineCards_(who, rows, row ? String(row.id) : '');
      const ok = (c.own && c.own.id === card) || c.free.some(x => x.id === card) || (row && String(row.card) === card);
      if (!ok) throw new Error('이미 다른 분이 고른 말씀카드입니다. 다른 카드를 골라 주세요.');
    }
    if (row) {
      setRow_(sh, row._row, { json: JSON.stringify({ name: capParse_(row).name || name, text: text }), card: card || String(row.card || '') });
      return;
    }
    const side = String(b.side || '');
    if (!Object.prototype.hasOwnProperty.call(CAP_SIDES, side)) throw new Error('모임(조)을 골라 주세요.');
    if (capCount_(rows, side) >= CAP_MAXES[side]) throw new Error(CAP_SIDES[side] + '은(는) 이미 ' + CAP_MAXES[side] + '명이 다 찼습니다.');
    appendRow_(sh, { id: Utilities.getUuid(), side: side, json: JSON.stringify({ name: name, text: text }), at: Date.now(), card: card });
  });
  return capMine_(b);
}

/* 개봉: 송구영신예배 시각이 지나야, 로그인한 사람에게만 내용을 보냅니다. */
function capOpen_(admin, b) {
  if (Date.now() < CAP_OPEN_AT) throw new Error('아직 개봉할 수 없습니다.');
  if (!admin) requireMember_(String(b.password || ''));
  const cards = capCardRows_();
  const list = capRows_().sort((x, y) => Number(x.at) - Number(y.at)).map(r => {
    const d = capParse_(r);
    // 카드를 고르지 않았으면 같은 이름의 말씀카드를 찾아 씁니다
    const c = cards.find(c => String(c.id) === String(r.card)) ||
      (r.card ? null : cards.find(c => String(c.kind) === 'named' && capKey_(capParse_(c).name) === capKey_(d.name)));
    return { side: String(r.side), name: String(d.name || ''), text: String(d.text || ''), file: c ? String(c.file) : '' };
  });
  return { ok: true, list: list };
}

/* 관리자 전용: 회원 한 명이 홈페이지에서 한 활동 (방문, 글, 답글, 성경읽기, 메세지) */
function memberActivity_(admin, b) {
  if (!admin) return { ok: false, error: '관리자만 볼 수 있습니다.' };
  const key = String(b.key || '');
  const m = readRows_(ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS)).find(r => String(r.pwHash) === key);
  if (!m) return { ok: false, error: '회원을 찾지 못했습니다.' };
  const name = String(m.name || '');

  const visitRows = readRows_(ensureSheet_(VISIT_SHEET, VISIT_HEADERS)).filter(r => String(r.pwHash || '') === key);
  const lastVisit = visitRows.reduce((mx, r) => Math.max(mx, Number(r.at) || 0), 0);

  const allPosts = readRows_(postSheet_());
  const titleById = {};
  allPosts.forEach(r => { titleById[String(r.id)] = String(r.title || ''); });
  const mine = allPosts.filter(r => String(r.pwHash || '') === key || (!r.pwHash && String(r.author) === name));
  const parents = mine.filter(r => !r.parentId).sort((x, y) => (Number(y.createdAt) || 0) - (Number(x.createdAt) || 0));
  const replies = mine.filter(r => r.parentId).sort((x, y) => (Number(y.createdAt) || 0) - (Number(x.createdAt) || 0));
  const byBoard = {};
  parents.forEach(r => { const k = String(r.board); byBoard[k] = (byBoard[k] || 0) + 1; });

  const brow = readRows_(ensureSheet_(BIBLE_SHEET, BIBLE_HEADERS)).find(r => String(r.pwHash) === key);
  let read = {};
  if (brow && brow.data) { try { read = (JSON.parse(String(brow.data)).read) || {}; } catch (_) {} }
  const readKeys = Object.keys(read);
  const lastRead = readKeys.reduce((mx, k) => Math.max(mx, Number(read[k]) || 0), 0);

  const msgs = readRows_(msgSheet_()).filter(r => String(r.memberKey) === key);
  const lastMsg = msgs.reduce((mx, r) => Math.max(mx, Number(r.at) || 0), 0);

  return {
    ok: true,
    name: name,
    joinedAt: Number(m.createdAt) || 0,
    visits: visitRows.length,
    lastVisit: lastVisit,
    posts: {
      count: parents.length,
      byBoard: byBoard,
      recent: parents.slice(0, 30).map(r => ({ board: String(r.board), title: String(r.title || ''), at: Number(r.createdAt) || 0 }))
    },
    replies: {
      count: replies.length,
      recent: replies.slice(0, 20).map(r => ({ board: String(r.board), parentTitle: titleById[String(r.parentId)] || '(삭제된 글)', text: String(r.body || '').slice(0, 80), at: Number(r.createdAt) || 0 }))
    },
    bible: { readCount: readKeys.length, lastRead: lastRead },
    messages: {
      sent: msgs.filter(r => String(r.sender) === 'mem').length,
      received: msgs.filter(r => String(r.sender) === 'adm').length,
      lastAt: lastMsg
    }
  };
}

/* 회원: 이름 수정 (비밀번호로 확인합니다) */
/* 구글 드라이브 동영상 링크를 미리보기 주소로 바꿉니다 (파일 ID만 남기고 최대 10개) */
function driveVideoUrls_(list) {
  return (Array.isArray(list) ? list : []).slice(0, 10).map(u => {
    const m = String(u || '').match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?id=)([A-Za-z0-9_-]{10,})/);
    return m ? 'https://drive.google.com/file/d/' + m[1] + '/preview' : '';
  }).filter(Boolean);
}

function nameChange_(b) {
  const ph = requireMember_(String(b.password || ''));
  const name = clip_(b.name, 40);
  if (!name) return { ok: false, error: '이름을 넣어 주세요.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const msh = ensureSheet_(MEMBER_SHEET, MEMBER_HEADERS);
    const m = readRows_(msh).find(r => String(r.pwHash) === ph);
    if (!m) return { ok: false, error: '회원을 찾지 못했습니다.' };
    setRow_(msh, m._row, { name: name });
    return { ok: true, name: name };
  } finally {
    lock.releaseLock();
  }
}

function isAdmin_(key) {
  const pw = String(props_().getProperty('ADMIN_PASSWORD') || '');
  return pw.length > 0 && String(key || '') === pw;
}

/* ---------- 도우미 ---------- */
function props_() { return PropertiesService.getScriptProperties(); }

function hash_(s) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s));
  return d.map(x => ('0' + (x & 0xff).toString(16)).slice(-2)).join('');
}

function ss_() { return SpreadsheetApp.openById(props_().getProperty('SHEET_ID')); }

function postSheet_() { return ensureSheet_(POST_SHEET, HEADERS); }

function ensureSheet_(name, headers) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  const first = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0]
    .map(String).filter(String);
  const missing = headers.filter(h => first.indexOf(h) < 0);
  if (missing.length) {
    sh.getRange(1, first.length + 1, 1, missing.length).setValues([missing]);
  }
  return sh;
}

function headerOf_(sh) {
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
}

function readRows_(sh) {
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const head = values[0].map(String);
  return values.slice(1).map((row, i) => {
    const o = { _row: i + 2 };
    head.forEach((h, j) => { if (h) o[h] = row[j]; });
    return o;
  });
}

function appendRow_(sh, obj) {
  const head = headerOf_(sh);
  sh.appendRow(head.map(h => (obj[h] !== undefined ? obj[h] : '')));
}

function setRow_(sh, rowNum, obj) {
  const head = headerOf_(sh);
  Object.keys(obj).forEach(k => {
    const c = head.indexOf(k);
    if (c >= 0) sh.getRange(rowNum, c + 1).setValue(obj[k]);
  });
}

/* 텔레그램 알림: 스크립트 속성 TELEGRAM_TOKEN(봇 토큰)과 TELEGRAM_CHAT_ID(받을 채팅 번호)가 있을 때만 보냅니다. */
const BOARD_LABELS_ = { service:'주일예배', bulletin:'주보', wordcard:'말씀카드', photo:'사진', music:'찬양', articles:'좋은 글', files:'파일공유', shops:'가게', news:'선교소식', calendar:'목회달력', staff:'교역자', vision:'비전', mission:'사역', library:'자료실' };

function telegramSend_(text) {
  const token = props_().getProperty('TELEGRAM_TOKEN');
  const chat = props_().getProperty('TELEGRAM_CHAT_ID');
  if (!token || !chat) return;
  UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ chat_id: chat, text: text, disable_web_page_preview: true })
  });
}

function notifyNewPost_(row, b) {
  try {
    const board = String(row.board);
    const label = BOARD_LABELS_[board] || board;
    const when = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
    let extra = '';
    if (board === 'photo') {
      const n = Array.isArray(b.images) ? b.images.length : 0;
      const v = Array.isArray(b.videos) ? b.videos.length : 0;
      extra = (n ? '\n사진: ' + n + '장' : '') + (v ? '\n동영상: ' + v + '개' : '');
    } else {
      const preview = clip_(String(row.body || '').replace(/\s+/g, ' '), 80);
      if (preview) extra = '\n내용: ' + preview;
    }
    const text = '[구미은혜로교회 새 글]\n게시판: ' + label +
      '\n제목: ' + (clip_(row.title, 100) || '(제목 없음)') +
      '\n작성자: ' + (clip_(row.author, 40) || '(이름 없음)') +
      '\n시간: ' + when + ' (한국 시간)' + extra +
      '\n주소: https://gmgc.kr/#' + board;
    telegramSend_(text);
  } catch (e) {
    // 알림이 실패해도 글 등록에는 영향이 없도록 합니다
  }
}

function clip_(v, n) {
  return String(v == null ? '' : v).trim().slice(0, n);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
/* ================= 서버 코드 자동 업데이트 =================
   GitHub(tem1004-eng/homech)의 apps-script/Code.gs 가 바뀌면 10분 안에 이 프로젝트 코드를 그 내용으로 바꾸고,
   새 버전을 만들어 지금 쓰는 웹 앱 배포를 그 버전으로 올립니다. (배포 주소는 바뀌지 않습니다)
   처음 한 번만: ① script.google.com/home/usersettings 에서 'Google Apps Script API' 사용 설정
                 ② appsscript.json 에 oauthScopes 추가  ③ 편집기에서 자동업데이트_켜기 를 실행하고 권한 허용 */
const SELF_UPDATE_URL = 'https://raw.githubusercontent.com/tem1004-eng/homech/main/apps-script/Code.gs';

function 자동업데이트_켜기() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'selfUpdate').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('selfUpdate').timeBased().everyMinutes(10).create();
  const r = selfUpdate();
  Logger.log('자동 업데이트를 켰습니다. 지금 확인 결과: ' + r);
  return r;
}

function 자동업데이트_끄기() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'selfUpdate').forEach(t => ScriptApp.deleteTrigger(t));
  Logger.log('자동 업데이트를 껐습니다.');
}

function selfUpdate() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return 'busy';
  try {
    const res = UrlFetchApp.fetch(SELF_UPDATE_URL + '?t=' + Date.now(), { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return 'github ' + res.getResponseCode();
    const src = res.getContentText();
    // 잘린 파일이나 엉뚱한 파일로 바꾸지 않도록 꼭 있어야 할 부분을 확인합니다
    if (src.length < 20000 || src.indexOf('function doPost(') < 0 || src.indexOf('function selfUpdate(') < 0) return 'skip: invalid source';
    const sha = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, src, Utilities.Charset.UTF_8));
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('SELF_UPDATE_SHA') === sha) return 'same';
    const id = ScriptApp.getScriptId(), api = 'https://script.googleapis.com/v1/projects/' + id;
    const call = (method, path, body) => {
      const r = UrlFetchApp.fetch(api + path, {
        method: method, contentType: 'application/json', muteHttpExceptions: true,
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
        payload: body ? JSON.stringify(body) : undefined
      });
      if (r.getResponseCode() >= 300) throw new Error(method + ' ' + path + ' ' + r.getResponseCode() + ' ' + r.getContentText().slice(0, 300));
      return JSON.parse(r.getContentText() || '{}');
    };
    const content = call('get', '/content');
    const files = content.files || [];
    const main = files.find(f => f.type === 'SERVER_JS' && String(f.source || '').indexOf('function doPost(') >= 0);
    if (!main) return 'skip: no main file';
    if (main.source === src) { props.setProperty('SELF_UPDATE_SHA', sha); return 'same code'; }
    main.source = src;
    call('put', '/content', { files: files.map(f => ({ name: f.name, type: f.type, source: f.source })) });
    const ver = call('post', '/versions', { description: 'GitHub 자동 업데이트 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') });
    const deps = (call('get', '/deployments').deployments || []).filter(d =>
      d.deploymentConfig && d.deploymentConfig.versionNumber && (d.entryPoints || []).some(e => e.entryPointType === 'WEB_APP'));
    deps.forEach(d => call('put', '/deployments/' + d.deploymentId, { deploymentConfig: {
      scriptId: id, versionNumber: ver.versionNumber, manifestFileName: 'appsscript', description: ver.description } }));
    props.setProperty('SELF_UPDATE_SHA', sha);
    return 'updated to version ' + ver.versionNumber + ' (' + deps.length + ' deployment)';
  } finally {
    lock.releaseLock();
  }
}
