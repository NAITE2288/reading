/**
 * NAITE독서노트 — 구글 시트 저장 서버 (앱스 스크립트, 개인 구글 계정)
 *
 * 하는 일
 *  - 내 구글 드라이브 「NAITE독서노트」 폴더(없으면 만듦)에 「NAITE독서노트」 시트를 만들어요.
 *  - 시트 탭: 책 / 노트 / 독서기록 / 설정. 사람이 읽기 쉬운 한글 제목 줄이 붙어요.
 *  - 앱은 바뀐 것만 보내고(sync), 서버는 더 최근에 고친 쪽을 남긴 뒤 전체를 돌려줘요.
 *    그래서 폰·PC 어디서 써도 기록이 합쳐져요. 지운 항목은 '삭제' 칸에 표시만 해요.
 *  - 연결 키가 맞아야만 읽고 쓸 수 있어요.
 *
 * 처음 한 번
 *  1) 함수 목록에서 setup 고르고 ▶실행 → 권한 허용
 *  2) 실행 로그의 「연결 키」 복사
 *  3) 배포 → 새 배포 → 유형: 웹 앱 / 실행 계정: 나 / 액세스: 모든 사용자 → 배포
 *  4) 웹 앱 주소(…/exec)와 연결 키를 앱 「내 정보」 → 구글 시트 연결에 붙여 넣기
 */

const FOLDER_NAME = 'NAITE독서노트';
const FILE_NAME = 'NAITE독서노트';
const TABS = {
  books: { name: '책', cols: [
    ['id','ID'],['title','제목'],['author','저자'],['publisher','출판사'],['status','상태'],['pages','전체쪽'],['page','현재쪽'],
    ['start','시작일'],['end','완독일'],['due','목표일'],['rating','별점'],['format','형태'],['own','구매'],
    ['rentFrom','대여처'],['rentDue','반납일'],['rentReturned','반납함'],['collection','컬렉션'],['series','시리즈'],['seriesNo','시리즈순번'],
    ['isbn','ISBN'],['review','감상'],['cover','표지'],['created','만든시각'],['updated','고친시각'],['deleted','삭제'],
    ['intro','책소개'],['tags','태그']] },
  notes: { name: '노트', cols: [
    ['id','ID'],['bookId','책ID'],['bookTitle','책제목'],['type','종류'],['pageNo','쪽'],['text','내용'],['liked','좋아요'],
    ['created','만든시각'],['updated','고친시각'],['deleted','삭제'],['photo','사진ID']] },
  logs: { name: '독서기록', cols: [
    ['id','ID'],['bookId','책ID'],['bookTitle','책제목'],['date','날짜'],['from','시작쪽'],['to','끝쪽'],['pages','읽은쪽수'],['seconds','읽은시간(초)'],
    ['created','만든시각'],['updated','고친시각'],['deleted','삭제']] }
};
const NUM = { pages:1, page:1, rating:1, seriesNo:1, from:1, to:1, seconds:1, created:1, updated:1 };
const BOOL = { deleted:1, liked:1, rentReturned:1 };

function setup() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('KEY');
  if (!key) { key = Utilities.getUuid().replace(/-/g, '').slice(0, 20); props.setProperty('KEY', key); }
  const ss = book_();
  Logger.log('준비 끝! 드라이브 「' + FOLDER_NAME + '」 폴더: ' + folder_().getUrl());
  Logger.log('독서노트 시트: ' + ss.getUrl());
  Logger.log('연결 키: ' + key);
}

function doGet() { return out_({ ok: true, app: 'reading', msg: 'NAITE독서노트 서버가 켜져 있어요.' }); }

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key || req.key !== key) return out_({ ok: false, error: 'key' });
    if (req.op === 'ping') return out_({ ok: true, sheet: book_().getUrl() });
    if (req.op === 'search') return out_({ ok: true, items: searchAladin_(String(req.q || '')) });
    if (req.op === 'photoPut') return out_(photoPut_(req));
    if (req.op === 'photoGet') return out_(photoGet_(req));
    if (req.op !== 'sync') return out_({ ok: false, error: 'op' });
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const ss = book_();
      const res = { ok: true, at: Date.now() };
      Object.keys(TABS).forEach(kind => {
        const sh = ss.getSheetByName(TABS[kind].name);
        const changes = (req.changes && req.changes[kind]) || [];
        res[kind] = upsert_(sh, TABS[kind].cols, changes);
      });
      const st = ss.getSheetByName('설정');
      if (req.settings && (Number(req.settings.updated) || 0) > (Number(readSettings_(st).updated) || 0)) writeSettings_(st, req.settings);
      res.settings = readSettings_(st);
      return out_(res);
    } finally { lock.releaseLock(); }
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}

/* 바뀐 항목을 ID로 찾아 더 최근 것이면 덮어쓰고, 없으면 새 줄로. 전체 목록을 돌려줌 */
function upsert_(sh, cols, changes) {
  const n = cols.length;
  const last = sh.getLastRow();
  const values = last > 1 ? sh.getRange(2, 1, last - 1, n).getValues() : [];
  const idx = {};
  values.forEach((r, i) => { if (r[0]) idx[String(r[0])] = i; });
  const appends = [];
  changes.forEach(rec => {
    if (!rec || !rec.id) return;
    const row = cols.map(([k]) => toCell_(k, rec[k]));
    const i = idx[String(rec.id)];
    if (i === undefined) { idx[String(rec.id)] = values.length + appends.length; appends.push(row); }
    else {
      const curUpd = Number(values[i][cols.findIndex(c => c[0] === 'updated')]) || 0;
      if ((Number(rec.updated) || 0) >= curUpd) values[i] = row;
    }
  });
  if (values.length) sh.getRange(2, 1, values.length, n).setValues(values);
  if (appends.length) sh.getRange(values.length + 2, 1, appends.length, n).setValues(appends);
  return values.concat(appends).filter(r => r[0]).map(r => {
    const o = {};
    cols.forEach(([k], j) => { o[k] = fromCell_(k, r[j]); });
    return o;
  });
}
function toCell_(k, v) {
  if (v === undefined || v === null) return '';
  if (BOOL[k]) return v ? 'Y' : '';
  if (typeof v === 'string' && v.length > 49000) return '';   // 셀 한도(5만 자) 넘는 표지 사진은 빼고 저장
  if (typeof v === 'string' && /^[=+\-@]/.test(v) && !NUM[k]) return "'" + v;   // 수식으로 바뀌지 않게
  return v;
}
function fromCell_(k, v) {
  if (BOOL[k]) return v === 'Y' || v === true;
  if (NUM[k]) return v === '' ? '' : Number(v);
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
  return String(v);
}
function readSettings_(st) {
  const v = st.getRange('B1').getValue();
  try { return v ? JSON.parse(v) : {}; } catch (e) { return {}; }
}
function writeSettings_(st, s) {
  st.getRange('A1:B1').setValues([['앱 설정(JSON, 고치지 마세요)', JSON.stringify(s)]]);
}

/* ---------- 책 찾기 (알라딘 검색 화면을 읽어서 제목·저자·출판사·표지를 돌려줌) ---------- */
function searchAladin_(q) {
  q = q.trim(); if (!q) return [];
  const url = 'https://www.aladin.co.kr/search/wsearchresult.aspx?SearchTarget=Book&SearchWord=' + encodeURIComponent(q);
  const html = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true, headers: {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0 Safari/537.36' } }).getContentText('UTF-8');
  const text = s => String(s || '').replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/\s+/g, ' ').trim();
  const items = [];
  html.split('class="ss_book_box"').slice(1, 13).forEach(box => {
    const t = box.match(/class="bo3"[^>]*>\s*(?:<b>)?([\s\S]*?)<\/a>/);
    if (!t) return;
    // 「한강 (지은이) | 창비 | 2022년 3월」 같은 줄에서 저자·출판사를 읽음
    const lis = (box.match(/<li[^>]*>[\s\S]*?<\/li>/g) || []).map(text);
    const info = lis.find(x => / \| /.test(x) && /\((지은이|글|저자|엮은이|옮긴이|그림)/.test(x)) || lis.find(x => / \| .*\d{4}년/.test(x)) || '';
    const parts = info.split(' | ');
    let authors = (parts[0] || '').split(/,\s*/).filter(x => !/(옮긴이|그림|감수|해설)\)/.test(x)).map(x => x.replace(/\s*\([^)]*\)\s*/g, '').trim()).filter(Boolean);
    if (!authors.length) authors = (parts[0] || '').replace(/\s*\([^)]*\)/g, '').split(/,\s*/).filter(Boolean);
    const pub = parts.length >= 3 ? parts[parts.length - 2] : (parts[1] || '');
    const img = box.match(/<img[^>]+src="(https:\/\/image\.aladin\.co\.kr\/product\/[^"]+)"/);
    const i10 = box.match(/ISBN=([0-9]{9}[0-9X])\b/i), i13 = box.match(/ISBN=(97[89]\d{10})/i);
    items.push({ title: text(t[1]), author: authors.join(', '), publisher: text(pub),
      cover: img ? img[1].replace(/\/cover(?:sum|150)?\//, '/cover200/') : '', isbn: i13 ? i13[1] : (i10 ? isbn13_(i10[1]) : ''), pages: '' });
  });
  return items;
}

function isbn13_(i10) {
  const core = '978' + i10.slice(0, 9);
  let sum = 0; for (let i = 0; i < 12; i++) sum += Number(core[i]) * (i % 2 ? 3 : 1);
  return core + ((10 - sum % 10) % 10);
}

/* 예전 앱(북모리) 기록 넣기: 「NAITE독서노트」 폴더의 북모리_옮기기_NAITE독서노트.json 을 시트에 넣음. 한 번만 실행. */
function importJson() {
  const it = folder_().getFilesByName('북모리_옮기기_NAITE독서노트.json');
  if (!it.hasNext()) throw new Error('폴더에 북모리_옮기기_NAITE독서노트.json 이 없어요');
  const d = JSON.parse(it.next().getBlob().getDataAsString('UTF-8'));
  const ss = book_();
  Object.keys(TABS).forEach(kind => {
    const n = upsert_(ss.getSheetByName(TABS[kind].name), TABS[kind].cols, d[kind] || []).length;
    Logger.log(TABS[kind].name + ': ' + n + '줄');
  });
}

/* 책 찾기 시험: 실행하면 로그에 결과 3개 */
function testSearch() { Logger.log(JSON.stringify(searchAladin_('채식주의자').slice(0, 3))); }

/* ---------- 폴더·시트 준비 ---------- */
function folder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}
function book_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  let ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create(FILE_NAME);
    DriveApp.getFileById(ss.getId()).moveTo(folder_());
    props.setProperty('SHEET_ID', ss.getId());
  }
  Object.keys(TABS).forEach((kind, i) => {
    const t = TABS[kind];
    let sh = ss.getSheetByName(t.name);
    if (!sh) {
      sh = (i === 0 && ss.getSheets().length === 1 && ss.getSheets()[0].getLastRow() === 0) ? ss.getSheets()[0].setName(t.name) : ss.insertSheet(t.name);
    }
    if (sh.getRange(1, 1).getValue() !== 'ID' || sh.getRange(1, t.cols.length).getValue() !== t.cols[t.cols.length - 1][1]) {   // 새 칸이 생기면 제목 줄 다시 씀
      sh.getRange(1, 1, 1, t.cols.length).setValues([t.cols.map(c => c[1])]).setFontWeight('bold').setBackground('#1C4533').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
  });
  if (!ss.getSheetByName('설정')) ss.insertSheet('설정');
  return ss;
}
/* ---------- 사진: 드라이브 「NAITE독서노트/사진」 폴더 ---------- */
function photoFolder_() {
  const f = folder_(), it = f.getFoldersByName('사진');
  return it.hasNext() ? it.next() : f.createFolder('사진');
}
function photoPut_(req) {
  const id = String(req.id || '').replace(/[^\w-]/g, ''), mime = /^image\/(jpeg|png|webp)$/.test(req.mime) ? req.mime : 'image/jpeg';
  if (!id || !req.data) return { ok: false, error: 'data' };
  const dir = photoFolder_(), name = id + (mime === 'image/png' ? '.png' : '.jpg');
  const old = dir.getFilesByName(name); while (old.hasNext()) old.next().setTrashed(true);
  const file = dir.createFile(Utilities.newBlob(Utilities.base64Decode(req.data), mime, name));
  return { ok: true, fileId: file.getId() };
}
function photoGet_(req) {
  const file = DriveApp.getFileById(String(req.fileId || ''));
  const ps = file.getParents(); let inDir = false; const dirId = photoFolder_().getId();
  while (ps.hasNext()) if (ps.next().getId() === dirId) inDir = true;
  if (!inDir) return { ok: false, error: 'not photo' };
  const blob = file.getBlob();
  return { ok: true, mime: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
