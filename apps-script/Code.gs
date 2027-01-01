/**
 * 구미중부교회 홈페이지: 구글 시트 연결
 *
 * 1. 앱스크립트 편집기의 내용을 모두 지우고 이 파일 전체를 붙여 넣은 뒤 저장합니다.
 * 2. 위쪽 함수 목록에서 setup 을 고르고 [실행]을 누릅니다. (처음 한 번 권한 허용)
 *    실행 로그에 나오는 주소가 내용을 고치는 구글 시트입니다.
 * 3. [배포] > [배포 관리] > 연필 > 버전: 새 버전 > [배포]. 웹앱 주소는 그대로입니다.
 *    실행: 나,  액세스: 모든 사용자
 */
const TABS = {
  기본정보: ['항목', '값'],
  예배: ['이름', '시간', '장소'],
  섬기는분: ['직분', '이름', '소개(줄마다 한 가지)', '사진 주소'],
  부서: ['부서 이름', '모이는 시간', '모이는 곳', '담당', '소개', '사진 주소'],
  소식: ['구분', '내용'],
  지난무대: ['때', '내용', '영상 주소'],
  공연: ['공개', '제목', '종류', '날짜', '시간', '관람 연령', '소개', '포스터 주소', '번호(자동)', '입장료', '공연 길이', '만든 사람들'],
  전시: ['공개', '전시 제목', '작가', '시작일', '끝나는 날', '소개', '포스터 주소'],
  작품: ['공개', '작품 제목', '작가', '제작 연도', '재료', '크기', '사진 주소', '설명'],
  예약: ['접수 시각', '공연', '일시', '좌석', '이름', '연락처', '상태', '공연 번호'],
  회원: ['가입 시각', '이름', '확인값(자동)']
};
const NEWS_KINDS = ['교회', '소극장', '갤러리'];
const ADMINS = ['admin', '김상복'];               // 관리자 아이디. 비밀번호는 시트 '기본정보'에 적습니다
const MAX_SEATS = 6;
const ROW_NAMES = '가나다라마바사아자차카타파하';

function setup() {
  const props = PropertiesService.getScriptProperties();
  let ss = props.getProperty('SHEET_ID') ? SpreadsheetApp.openById(props.getProperty('SHEET_ID')) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) ss = SpreadsheetApp.create('구미중부교회 홈페이지 내용');
  props.setProperty('SHEET_ID', ss.getId());

  const seed = {
    기본정보: [['전화', '054-455-6124'], ['주소', '경북 구미시 형곡로12길 6-22'], ['소극장 전화', '0507-1366-6124'], ['유튜브 채널 주소', 'https://www.youtube.com/channel/UCISPlCAn4xBfXwFIUp2KXJQ'], ['갤러리 전시 안내', ''], ['객석 줄 수', '8'], ['한 줄 좌석 수', '8'], ['통로 위치(몇 번 좌석 뒤)', '4'], ['좌석 배치 확정', '아니오']],
    예배: [['주일 낮 예배', '오전 11시', ''], ['주일 말씀 예배', '오후 2시', ''], ['수요 저녁 예배', '오후 7시 30분', ''], ['금요 기도회', '오후 9시', ''], ['새벽 기도회', '매일 오전 5시', '']],
    섬기는분: [['담임목사', '김상복', '대신대학교 교수\n총신대학교 신학박사(Th.D.)\n대구가톨릭대학교 교육학석사\n총신대학교 신학대학원\n대구가톨릭대학교 경영학', 'https://tem1004-eng.github.io/jungbu/img/pastor.webp'], ['장로', '최철웅', '', '']],
    부서: [['주일학교', '', '', '', '어린이들이 말씀을 배우는 부서입니다.', ''], ['중고등부', '', '', '', '중고등학생들이 함께 예배하는 부서입니다.', ''], ['청년부', '', '', '', '청년들이 말씀과 삶을 나누는 부서입니다.', '']],
    소식: [],
    지난무대: [['2026년 10월 15~16일', '연극 〈그녀들만 아는 공소시효〉', 'https://www.youtube.com/watch?v=bl9VJiDke4E'], ['2025년', '음악회 〈12월의 밤〉', ''], ['2025년 9월 20일', '소극장 중부, 갤러리 중부 개관', '']],
    공연: [['아니오', '공연 제목', '연극', '2027-02-20', '19:00', '누구나', '공연 소개 한두 문장. 공개 칸을 예로 바꾸면 홈페이지에 나옵니다.', '', '', '무료', '90분', '극단, 연출, 출연']],
    전시: [['아니오', '전시 제목', '작가 이름', '2027-02-01', '2027-02-28', '전시 소개 두세 문장. 공개 칸을 예로 바꾸면 홈페이지에 나옵니다.', '']],
    작품: [['아니오', '작품 제목', '작가 이름', '2026', '캔버스에 유채', '72.7 x 60.6cm', '', '작품 설명 한두 문장']],
    예약: [],
    회원: []
  };
  Object.keys(TABS).forEach(function (name) {
    const old = ss.getSheetByName(name);
    if (old) {                                        // 이미 있는 탭은 내용을 건드리지 않고, 새로 생긴 칸 이름만 뒤에 붙입니다
      const had = old.getLastColumn();
      if (had < TABS[name].length) {
        old.getRange(1, had + 1, old.getMaxRows(), TABS[name].length - had).setNumberFormat('@');
        old.getRange(1, had + 1, 1, TABS[name].length - had).setValues([TABS[name].slice(had)]).setFontWeight('bold');
      }
      return;
    }
    const sh = ss.insertSheet(name), head = TABS[name], rows = [head].concat(seed[name]);
    sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
    sh.getRange(1, 1, rows.length, head.length).setValues(rows);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  // 관리자마다 비밀번호 칸을 하나씩 만듭니다. 여섯 자 이상 적으면 켜지고, 비워 두면 그 관리자는 로그인할 수 없습니다.
  const base = ss.getSheetByName('기본정보');
  ADMINS.forEach(function (name) {
    const key = adminKey_(name);
    if (rows_(ss, '기본정보').some(function (r) { return r[0].trim() === key; })) return;
    base.getRange(base.getLastRow() + 1, 1, 1, 2).setNumberFormat('@').setValues([[key, '']]);
    SpreadsheetApp.flush();
  });
  if (!props.getProperty('PIN_KEY')) props.setProperty('PIN_KEY', Utilities.getUuid() + Utilities.getUuid());
  Logger.log('유튜브에서 찾은 설교: ' + sermons_(info_(ss)).length + '개');
  Logger.log('내용을 고치는 시트: ' + ss.getUrl());
}

function book_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('setup 을 먼저 실행해 주세요.');
  return SpreadsheetApp.openById(id);
}
function rows_(ss, name) {
  return ss.getSheetByName(name).getDataRange().getDisplayValues().slice(1);
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function two_(n) { return ('0' + n).slice(-2); }
function yes_(v) { return /^(예|네|o|y|yes|true)$/i.test(String(v).trim()); }

function date_(v) {
  const m = String(v).match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  return m && +m[2] >= 1 && +m[2] <= 12 && +m[3] >= 1 && +m[3] <= 31 ? m[1] + '-' + two_(m[2]) + '-' + two_(m[3]) : '';
}
function time_(v) {
  const m = String(v).match(/(\d{1,2})(?:\s*[:시]\s*(\d{1,2})?)?/);
  if (!m) return '';
  let h = +m[1];
  if (/오후|pm/i.test(v) && h < 12) h += 12;
  if (/오전|am/i.test(v) && h === 12) h = 0;
  return h < 24 && +(m[2] || 0) < 60 ? two_(h) + ':' + two_(m[2] || 0) : '';
}

function info_(ss) {
  const o = {};
  rows_(ss, '기본정보').forEach(function (r) { o[r[0].trim()] = r[1].trim(); });
  const num = function (key, def, max) { const n = parseInt(o[key], 10); return n >= 1 && n <= max ? n : def; };
  const cols = num('한 줄 좌석 수', 8, 14);
  return {
    phone: o['전화'] || '', address: o['주소'] || '', youtube: o['유튜브 채널 주소'] || '', theaterPhone: o['소극장 전화'] || '', gallery: o['갤러리 전시 안내'] || '',
    rows: num('객석 줄 수', 8, ROW_NAMES.length), cols: cols,
    aisle: Math.min(num('통로 위치(몇 번 좌석 뒤)', Math.ceil(cols / 2), 14), cols),
    seatsAreExample: !yes_(o['좌석 배치 확정'])
  };
}

// 유튜브 채널의 최근 주일 설교 3개 (한 시간 동안 저장해 두고 씀)
function sermons_(info) {
  const ch = (info.youtube.match(/channel\/(UC[\w-]{22})/) || [])[1];
  if (!ch) return [];
  const cache = CacheService.getScriptCache(), key = 'sermons-' + ch, hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  let out = [];
  try {
    const xml = UrlFetchApp.fetch('https://www.youtube.com/feeds/videos.xml?channel_id=' + ch).getContentText();
    const atom = XmlService.getNamespace('http://www.w3.org/2005/Atom'), yt = XmlService.getNamespace('http://www.youtube.com/xml/schemas/2015');
    out = XmlService.parse(xml).getRootElement().getChildren('entry', atom).map(function (e) { return sermon_(e.getChildText('videoId', yt), e.getChildText('title', atom)); })
      .filter(Boolean).sort(function (a, b) { return a.date < b.date ? 1 : -1; });
    out = playable_(out).slice(0, 3);
  } catch (e) { console.error(e); }
  cache.put(key, JSON.stringify(out), out.length ? 3600 : 600);
  return out;
}
// 유튜브에서 '퍼가기 허용'이 꺼진 영상은 홈페이지 안에서 재생되지 않으므로 뺍니다.
function playable_(list) {
  if (!list.length) return list;
  const res = UrlFetchApp.fetchAll(list.map(function (v) {
    return { url: 'https://www.youtube.com/oembed?format=json&url=' + encodeURIComponent('https://www.youtube.com/watch?v=' + v.id), muteHttpExceptions: true };
  }));
  return list.filter(function (v, i) { const c = res[i].getResponseCode(); return c !== 401 && c !== 403; });
}
// '[주일 오전예배] 제목 2026-11-15 [구미중부교회 ...]' 에서 제목과 날짜만. 쇼츠는 이 모양이어도 # 이 붙어 있어 빠집니다.
function sermon_(id, title) {
  const m = String(title).match(/^\s*\[[^\]]*예배\]\s*(.+?)\s*(\d{4}-\d{2}-\d{2})/);
  return m && title.indexOf('#') < 0 ? { id: id, title: m[1], date: m[2] } : null;
}

// 첫 화면 소식. 구분은 교회, 소극장, 갤러리. 위에 적은 것부터 칸마다 다섯 개까지.
function news_(ss) {
  if (!ss.getSheetByName('소식')) return [];
  return rows_(ss, '소식').map(function (r) { return [r[0].trim(), r[1].trim().slice(0, 80)]; }).filter(function (r) { return r[0] && r[1]; });
}

function link_(v) { v = String(v).trim(); return /^https:\/\//.test(v) ? v : ''; }

// 갤러리: 공개 칸이 예인 전시와 작품. 작품은 사진 주소가 있어야 나옵니다.
// 이름이 적힌 줄만 내보냅니다. at: 꼭 있어야 하는 칸
function list_(ss, name, at) {
  if (!ss.getSheetByName(name)) return [];
  return rows_(ss, name).filter(function (r) { return r[at].trim(); }).map(function (r) { return r.slice(0, TABS[name].length).map(function (v) { return v.trim(); }); });
}
function people_(ss) { return list_(ss, '섬기는분', 1).map(function (r) { r[3] = link_(r[3]); return r; }); }
function exhibits_(ss) {
  if (!ss.getSheetByName('전시')) return [];
  return rows_(ss, '전시').filter(function (r) { return yes_(r[0]) && r[1].trim(); }).map(function (r) {
    return { title: r[1].trim(), artist: r[2].trim(), from: date_(r[3]), to: date_(r[4]), text: r[5].trim(), poster: link_(r[6]) };
  });
}
function works_(ss) {
  if (!ss.getSheetByName('작품')) return [];
  return rows_(ss, '작품').filter(function (r) { return yes_(r[0]) && r[1].trim() && link_(r[6]); }).slice(0, 40).map(function (r) {
    return { title: r[1].trim(), artist: r[2].trim(), year: r[3].trim(), medium: r[4].trim(), size: r[5].trim(), image: link_(r[6]), text: r[7].trim() };
  });
}

// 공개한 공연만. 번호가 없는 공연에는 번호를 만들어 적어 둡니다.
function shows_(ss) {
  const sh = ss.getSheetByName('공연'), out = [];
  rows_(ss, '공연').forEach(function (r, i) {
    const date = date_(r[3]), time = time_(r[4]);
    if (!yes_(r[0]) || !r[1].trim() || !date || !time) return;
    let id = r[8].trim();
    if (!id) {
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        const cell = sh.getRange(i + 2, 9);
        id = String(cell.getDisplayValue()).trim();
        if (!id) { id = Utilities.getUuid().slice(0, 8); cell.setNumberFormat('@').setValue('s' + id); id = 's' + id; SpreadsheetApp.flush(); }
      } finally { lock.releaseLock(); }
    }
    out.push({ id: id, title: r[1].trim(), kind: r[2].trim(), date: date, time: time, age: r[5].trim(), text: r[6].trim(), poster: link_(r[7]), price: (r[9] || '').trim(), length: (r[10] || '').trim(), cast: (r[11] || '').trim() });
  });
  return out;
}

// 상태가 '취소'가 아닌 예약의 좌석
function taken_(ss, showId) {
  return rows_(ss, '예약').filter(function (r) { return r[7] === showId && r[6].trim() !== '취소'; });
}
function seatList_(r) { return r[3].split(',').map(function (s) { return s.trim(); }).filter(String); }

// 홈페이지가 읽는 내용. 예약자 이름과 연락처는 절대 내보내지 않습니다.
function doGet() {
  try {
    const ss = book_(), info = info_(ss), shows = shows_(ss);
    shows.forEach(function (s) { s.taken = [].concat.apply([], taken_(ss, s.id).map(seatList_)); });
    const worship = rows_(ss, '예배').filter(function (r) { return r[0].trim(); }).map(function (r) { return r.slice(0, 3); });
    return json_({ ok: true, info: info, worship: worship, shows: shows, history: rows_(ss, '지난무대').filter(function (r) { return r[1].trim(); }).map(function (r) { return r.slice(0, 3); }), sermons: sermons_(info), news: news_(ss), people: people_(ss), depts: list_(ss, '부서', 0).map(function (r) { r[5] = link_(r[5]); return r; }), exhibits: exhibits_(ss), works: works_(ss), login: !!ss.getSheetByName('회원') });
  } catch (e) { console.error(e); return json_({ ok: false, error: '내용을 불러오지 못했습니다.' }); }
}

/* ---------- 로그인 ---------- */
function clean_(v, max) { return String(v == null ? '' : v).replace(/[\x00-\x1f]/g, ' ').replace(/^[\s=+\-@']+/, '').trim().slice(0, max); }

function action_(p) {
  const ss = book_();
  if (p.action === 'login') return member_(ss, p);
  if (p.action === 'admin') return admin_(ss, p);
  if (p.action === 'logout') { if (p.token) CacheService.getScriptCache().remove('admin-' + p.token); return { ok: true }; }
  if (p.action !== 'newsAdd' && p.action !== 'newsDel') return { ok: false, error: '알 수 없는 요청입니다.' };

  if (!/^[\w-]{30,80}$/.test(String(p.token)) || !CacheService.getScriptCache().get('admin-' + p.token)) return { ok: false, expired: true, error: '관리자로 다시 로그인해 주세요.' };
  const kind = String(p.kind), text = clean_(p.text, 80), sh = ss.getSheetByName('소식');
  if (NEWS_KINDS.indexOf(kind) < 0 || !text) return { ok: false, error: '소식 내용을 적어 주세요.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (p.action === 'newsAdd') {
      sh.insertRowAfter(1);                           // 새 소식이 맨 위
      sh.getRange(2, 1, 1, 2).setNumberFormat('@').setFontWeight('normal').setValues([[kind, text]]);
    } else {
      const i = rows_(ss, '소식').findIndex(function (r) { return r[0].trim() === kind && clean_(r[1], 80) === text; });
      if (i >= 0) sh.getRange(i + 2, 1, 1, 2).setValues([['', '']]);
    }
    SpreadsheetApp.flush();
    return { ok: true, news: news_(ss) };
  } finally { lock.releaseLock(); }
}

// 휴대폰 뒷자리 네 자리와 이름. 처음이면 등록합니다. 번호는 그대로 적지 않고 확인값으로만 남깁니다.
function member_(ss, p) {
  const pin = String(p.pin), name = clean_(p.name, 20).replace(/\s+/g, '');
  if (!/^\d{4}$/.test(pin)) return { ok: false, error: '휴대폰 뒷자리 네 자리를 넣어 주세요.' };
  if (!name) return { ok: false, error: '이름을 넣어 주세요.' };
  const key = PropertiesService.getScriptProperties().getProperty('PIN_KEY');
  if (!key || !ss.getSheetByName('회원')) return { ok: false, error: '로그인을 준비하고 있습니다.' };
  const mark = Utilities.base64Encode(Utilities.computeHmacSha256Signature(name + '/' + pin, key, Utilities.Charset.UTF_8));
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (rows_(ss, '회원').some(function (r) { return r[2] === mark; })) return { ok: true, name: name };
    const cache = CacheService.getScriptCache(), n = +cache.get('joins') || 0;
    if (n >= 60) return { ok: false, error: '지금은 등록하는 분이 많습니다. 잠시 뒤에 다시 해 주세요.' };
    cache.put('joins', String(n + 1), 600);
    const sh = ss.getSheetByName('회원');
    sh.getRange(sh.getLastRow() + 1, 1, 1, 3).setNumberFormat('@').setValues([[Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'), name, mark]]);
    SpreadsheetApp.flush();
    return { ok: true, name: name, joined: true };
  } finally { lock.releaseLock(); }
}

function adminKey_(name) { return '관리자 비밀번호 (' + name + ')'; }

// 관리자: 아이디와 시트 '기본정보'의 비밀번호. 다섯 번 틀리면 그 아이디를 10분 동안 막습니다.
function admin_(ss, p) {
  const want = String(p.name || '').replace(/\s+/g, '').toLowerCase();
  const name = ADMINS.filter(function (n) { return n.toLowerCase() === want; })[0];
  const wrong = { ok: false, error: '아이디나 비밀번호가 맞지 않습니다.' };
  if (!name) return wrong;
  const row = rows_(ss, '기본정보').filter(function (r) { return r[0].trim() === adminKey_(name); })[0], real = row ? row[1].trim() : '';
  if (real.length < 6) return { ok: false, error: '이 관리자의 비밀번호가 아직 없습니다. 구글 시트 기본정보에 여섯 자 이상으로 적어 주세요.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const cache = CacheService.getScriptCache(), key = 'admin-miss-' + ADMINS.indexOf(name), miss = +cache.get(key) || 0;
    if (miss >= 5) return { ok: false, error: '여러 번 틀려서 잠시 막혔습니다. 10분 뒤에 다시 해 주세요.' };
    if (String(p.password || '').trim() !== real) { cache.put(key, String(miss + 1), 600); return wrong; }
    cache.remove(key);
    const token = Utilities.getUuid() + Utilities.getUuid();
    cache.put('admin-' + token, name, 21600);
    return { ok: true, token: token, name: name };
  } finally { lock.releaseLock(); }
}

function doPost(e) {
  let lock;
  try {
    const p = JSON.parse(e.postData.contents);
    if (p.action) return json_(action_(p));
    const name = String(p.name || '').replace(/[\x00-\x1f]/g, ' ').replace(/^[\s=+\-@']+/, '').trim().slice(0, 30);
    const digits = String(p.phone || '').replace(/\D/g, '');
    if (!name) return json_({ ok: false, error: '이름을 적어 주세요.' });
    if (!/^0\d{8,10}$/.test(digits)) return json_({ ok: false, error: '연락처를 확인해 주세요.' });
    const phone = digits.replace(/^(02|\d{3})(\d{3,4})(\d{4})$/, '$1-$2-$3');

    const ss = book_(), info = info_(ss);
    const show = shows_(ss).filter(function (s) { return s.id === p.show; })[0];
    if (!show || new Date(show.date + 'T' + show.time + ':00+09:00') < new Date()) return json_({ ok: false, error: '예약할 수 없는 공연입니다.' });
    const seats = (Array.isArray(p.seats) ? p.seats : []).map(String).filter(function (s, i, a) { return a.indexOf(s) === i; });
    const valid = seats.every(function (s) {
      const m = s.match(/^(.)열 (\d{1,2})번$/), r = m ? ROW_NAMES.indexOf(m[1]) : -1;
      return r >= 0 && r < info.rows && +m[2] >= 1 && +m[2] <= info.cols;
    });
    if (!seats.length || seats.length > MAX_SEATS || !valid) return json_({ ok: false, error: '좌석을 다시 골라 주세요.' });

    lock = LockService.getScriptLock();               // 같은 자리가 두 번 예약되지 않게 한 건씩 처리
    lock.waitLock(15000);
    const old = taken_(ss, show.id), used = [].concat.apply([], old.map(seatList_));
    const clash = seats.filter(function (s) { return used.indexOf(s) >= 0; });
    if (clash.length) return json_({ ok: false, error: clash.join(', ') + ' 자리는 방금 예약되었습니다.', taken: used });
    const mine = old.filter(function (r) { return r[5].replace(/\D/g, '') === digits; }).reduce(function (n, r) { return n + seatList_(r).length; }, 0);
    if (mine + seats.length > MAX_SEATS) return json_({ ok: false, error: '한 연락처로 ' + MAX_SEATS + '석까지 예약할 수 있습니다.' });

    const sh = ss.getSheetByName('예약');
    sh.getRange(sh.getLastRow() + 1, 1, 1, 8).setNumberFormat('@').setValues([[
      Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'), show.title, show.date + ' ' + show.time, seats.join(', '), name, phone, '접수', show.id
    ]]);
    SpreadsheetApp.flush();
    return json_({ ok: true, taken: used.concat(seats) });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: '저장하지 못했습니다. 전화로 문의해 주세요.' });
  } finally { if (lock) lock.releaseLock(); }
}
