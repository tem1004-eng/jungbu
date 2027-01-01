/**
 * 구미중부교회 홈페이지: 구글 시트 연결
 *
 * 1. 앱스크립트 편집기의 내용을 모두 지우고 이 파일 전체를 붙여 넣은 뒤 저장합니다.
 * 2. [배포] > [배포 관리] > 연필 > 버전: 새 버전 > [배포]. 웹앱 주소는 그대로입니다. 권한을 물으면 허용합니다.
 *    실행: 나,  액세스: 모든 사용자
 * 3. 홈페이지를 한 번 열면 시트에 없는 탭이 저절로 생깁니다.
 * (맨 처음 만들 때만 setup 을 한 번 실행합니다)
 */
const TABS = {
  기본정보: ['항목', '값'],
  예배: ['이름', '시간', '장소'],
  섬기는분: ['직분', '이름', '소개(줄마다 한 가지)', '사진 주소'],
  부서: ['부서 이름', '모이는 시간', '모이는 곳', '담당', '소개', '사진 주소'],
  사진: ['올린 날', '부서', '설명', '사진 주소', '번호(자동)', '올린 사람'],
  소식: ['구분', '내용'],
  지난무대: ['때', '내용', '영상 주소'],
  공연: ['공개', '제목', '종류', '날짜', '시간', '관람 연령', '소개', '포스터 주소', '번호(자동)', '입장료', '공연 길이', '만든 사람들'],
  전시: ['공개', '전시 제목', '작가', '시작일', '끝나는 날', '소개', '포스터 주소'],
  작품: ['공개', '작품 제목', '작가', '제작 연도', '재료', '크기', '사진 주소', '설명'],
  예약: ['접수 시각', '공연', '일시', '좌석', '이름', '연락처', '상태', '공연 번호', '예약 번호(자동)', '관리 메모', '처리 기록'],
  대관: ['접수 시각', '구분', '신청 번호(자동)', '상태', '이름', '연락처', '단체', '행사 이름', '쓰임', '시작일', '끝나는 날', '시간', '규모', '내용', '관리 메모', '처리 기록'],
  회원: ['가입 시각', '이름', '확인값(자동)']
};
const NEWS_KINDS = ['교회', '소극장', '갤러리'];
// 관리자: [스크립트 속성 앞 글자, 기본 아이디]. 왼쪽 톱니바퀴(프로젝트 설정) > 스크립트 속성에 SUPER_NAME, SUPER_PASSWORD, ADMIN2_NAME, ADMIN2_PASSWORD 를 적습니다
const ADMINS = [['SUPER', 'admin'], ['ADMIN2', '김상복']];
const MAIL_KEY = '알림 받을 이메일';               // 새 예약과 대관 신청을 알릴 곳. 여러 곳이면 쉼표로 나눕니다
const SEAT_STATES = ['접수', '확인', '취소'];
const RENT_STATES = ['접수', '상담 중', '확정', '거절', '취소'];
const PLACES = ['소극장', '갤러리'];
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
    사진: [],
    소식: [],
    지난무대: [['2026년 10월 15~16일', '연극 〈그녀들만 아는 공소시효〉', 'https://www.youtube.com/watch?v=bl9VJiDke4E'], ['2025년', '음악회 〈12월의 밤〉', ''], ['2025년 9월 20일', '소극장 중부, 갤러리 중부 개관', '']],
    공연: [['아니오', '공연 제목', '연극', '2027-02-20', '19:00', '누구나', '공연 소개 한두 문장. 공개 칸을 예로 바꾸면 홈페이지에 나옵니다.', '', '', '무료', '90분', '극단, 연출, 출연']],
    전시: [['아니오', '전시 제목', '작가 이름', '2027-02-01', '2027-02-28', '전시 소개 두세 문장. 공개 칸을 예로 바꾸면 홈페이지에 나옵니다.', '']],
    작품: [['아니오', '작품 제목', '작가 이름', '2026', '캔버스에 유채', '72.7 x 60.6cm', '', '작품 설명 한두 문장']],
    예약: [],
    대관: [],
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
  const base = ss.getSheetByName('기본정보');
  // 새 예약을 알릴 이메일. 처음에는 이 앱스크립트를 만든 계정으로 적어 둡니다.
  if (!rows_(ss, '기본정보').some(function (r) { return r[0].trim() === MAIL_KEY; })) {
    let mail = '';
    try { mail = Session.getEffectiveUser().getEmail(); } catch (e) { console.error(e); }
    base.getRange(base.getLastRow() + 1, 1, 1, 2).setNumberFormat('@').setValues([[MAIL_KEY, mail]]);
    SpreadsheetApp.flush();
  }
  try { Logger.log('오늘 더 보낼 수 있는 알림 메일: ' + MailApp.getRemainingDailyQuota() + '통'); } catch (e) { console.error(e); }
  try { folder_(); } catch (e) { console.error(e); }   // 부서 사진을 담을 드라이브 폴더
  if (!props.getProperty('PIN_KEY')) props.setProperty('PIN_KEY', Utilities.getUuid() + Utilities.getUuid());
  Logger.log('유튜브에서 찾은 설교: ' + sermons_(info_(ss)).length + '개');
  Logger.log('내용을 고치는 시트: ' + ss.getUrl());
}

// 코드를 새로 바꾼 뒤 없는 탭이 있으면 홈페이지가 처음 열릴 때 저절로 만듭니다
function ready_() {
  const ss = book_(), lack = function () { return Object.keys(TABS).some(function (n) { return !ss.getSheetByName(n); }); };
  if (lack()) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { if (lack()) setup(); } catch (e) { console.error(e); } finally { lock.releaseLock(); }
  }
  return ss;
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

// 관리자가 홈페이지에서 직접 고친 칸. 이 칸은 시트 '소식'에 적힌 글만 나옵니다
function boards_() { return String(PropertiesService.getScriptProperties().getProperty('NEWS_OWN') || '').split(',').filter(String); }
function newsSet_(ss, p) {
  const kind = String(p.kind), sh = ss.getSheetByName('소식');
  if (NEWS_KINDS.indexOf(kind) < 0 || !Array.isArray(p.items)) return { ok: false, error: '고칠 칸을 찾지 못했습니다.' };
  const items = p.items.map(function (t) { return clean_(t, 80); }).filter(function (t, i, a) { return t && a.indexOf(t) === i; }).slice(0, 10);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const now = news_(ss).filter(function (n) { return n[0] === kind; }).map(function (n) { return n[1]; }), own = boards_();
    if (JSON.stringify(now) !== JSON.stringify(p.was) || (own.indexOf(kind) >= 0) !== !!p.own) return { ok: false, stale: true, news: news_(ss), boards: own, error: '그 사이 다른 관리자가 고쳤습니다. 지금 내용을 다시 불러왔으니 확인하고 고쳐 주세요.' };
    const rows = rows_(ss, '소식');
    for (let i = rows.length - 1; i >= 0; i--) if (rows[i][0].trim() === kind) sh.getRange(i + 2, 1, 1, 2).setValues([['', '']]);
    items.slice().reverse().forEach(function (t) {
      sh.insertRowAfter(1);
      sh.getRange(2, 1, 1, 2).setNumberFormat('@').setFontWeight('normal').setValues([[kind, t]]);
    });
    for (let i = rows_(ss, '소식').length - 1; i >= items.length; i--) if (rows_(ss, '소식')[i].slice(0, 2).join('').trim() === '') sh.deleteRow(i + 2);
    PropertiesService.getScriptProperties().setProperty('NEWS_OWN', own.filter(function (k) { return k !== kind; }).concat(items.length ? [kind] : []).join(','));
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return { ok: true, news: news_(ss), boards: boards_() };
}

function link_(v) { v = String(v).trim(); return /^https:\/\//.test(v) ? v : ''; }

// 갤러리: 공개 칸이 예인 전시와 작품. 작품은 사진 주소가 있어야 나옵니다.
// 이름이 적힌 줄만 내보냅니다. at: 꼭 있어야 하는 칸
function list_(ss, name, at) {
  if (!ss.getSheetByName(name)) return [];
  return rows_(ss, name).filter(function (r) { return r[at].trim(); }).map(function (r) { return r.slice(0, TABS[name].length).map(function (v) { return v.trim(); }); });
}
function people_(ss) { return list_(ss, '섬기는분', 1).map(function (r) { r[3] = link_(r[3]); return r; }); }
function depts_(ss) { return list_(ss, '부서', 0).map(function (r) { r[5] = link_(r[5]); return r; }); }

// 부서마다 최근 사진 60장까지. 새로 올린 것이 맨 위입니다. [주소, 설명, 날짜, 번호]
function photos_(ss) {
  const out = {};
  list_(ss, '사진', 3).forEach(function (r) {
    if (!r[1] || !link_(r[3])) return;
    const a = out[r[1]] = out[r[1]] || [];
    if (a.length < 60) a.push([r[3], r[2], r[0].slice(0, 10), r[4] || r[3]]);
  });
  return out;
}
function folder_() {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('PHOTO_FOLDER');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) { console.error(e); } }
  const made = DriveApp.createFolder('구미중부교회 부서 사진');
  props.setProperty('PHOTO_FOLDER', made.getId());
  return made;
}
function photoAdd_(ss, p, who) {
  const dept = String(p.dept || '').trim(), id = String(p.id || ''), sh = ss.getSheetByName('사진');
  if (!sh || !depts_(ss).some(function (d) { return d[0] === dept; })) return { ok: false, error: '부서를 찾지 못했습니다.' };
  if (!/^[\w-]{16,40}$/.test(id)) return { ok: false, error: '사진을 다시 골라 주세요.' };
  const have = function () { return rows_(ss, '사진').some(function (r) { return r[4] === id; }); };
  if (have()) return { ok: true, photos: photos_(ss) };   // 다시 보내도 한 장만
  const m = String(p.data || '').match(/^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/);
  if (!m || m[1].length > 5600000) return { ok: false, error: '올릴 수 없는 사진입니다.' };
  const bytes = Utilities.base64Decode(m[1]);
  if ((bytes[0] & 255) !== 255 || (bytes[1] & 255) !== 216) return { ok: false, error: '올릴 수 없는 사진입니다.' };
  let file;
  try {
    file = folder_().createFile(Utilities.newBlob(bytes, 'image/jpeg', dept + ' ' + now_().replace(/:/g, '-') + '.jpg'));
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    console.error(e);
    if (file) try { file.setTrashed(true); } catch (x) { console.error(x); }
    return { ok: false, error: '드라이브에 사진을 저장하지 못했습니다. 앱스크립트에서 setup을 한 번 실행하고 권한을 허용해 주세요.' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (have()) file.setTrashed(true);
    else {
      sh.insertRowAfter(1);
      sh.getRange(2, 1, 1, 6).setNumberFormat('@').setFontWeight('normal').setValues([[now_(), dept, clean_(p.text, 100), 'https://drive.google.com/file/d/' + file.getId() + '/view', id, who]]);
      SpreadsheetApp.flush();
    }
  } finally { lock.releaseLock(); }
  return { ok: true, photos: photos_(ss) };
}
function photoDel_(ss, p) {
  const sh = ss.getSheetByName('사진'), lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const rows = rows_(ss, '사진'), i = rows.findIndex(function (r) { return String(p.id) && (r[4].trim() || r[3].trim()) === String(p.id); });
    if (i >= 0) {
      const made = rows[i][4].trim(), m = rows[i][3].match(/\/d\/([\w-]{20,})/);
      sh.deleteRow(i + 2);
      SpreadsheetApp.flush();
      // 홈페이지에서 올린 사진만 드라이브 휴지통으로. 시트에 직접 적은 주소의 원본은 건드리지 않습니다
      if (made && m) try { DriveApp.getFileById(m[1]).setTrashed(true); } catch (e) { console.error(e); }
    }
  } finally { lock.releaseLock(); }
  return { ok: true, photos: photos_(ss) };
}
function deptSet_(ss, p) {
  const sh = ss.getSheetByName('부서'), lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const i = rows_(ss, '부서').findIndex(function (r) { return r[0].trim() === String(p.dept || '').trim() && r[0].trim(); });
    if (i < 0) return { ok: false, error: '부서를 찾지 못했습니다.' };
    const text = String(p.text || '').split(/\r?\n/).map(function (l) { return clean_(l, 300); }).join('\n').trim().slice(0, 1500);
    sh.getRange(i + 2, 2, 1, 4).setNumberFormat('@').setValues([[clean_(p.time, 60), clean_(p.place, 60), clean_(p.lead, 60), text]]);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return { ok: true, depts: depts_(ss) };
}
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
    const ss = ready_(), info = info_(ss), shows = shows_(ss);
    shows.forEach(function (s) { s.taken = [].concat.apply([], taken_(ss, s.id).map(seatList_)); });
    const worship = rows_(ss, '예배').filter(function (r) { return r[0].trim(); }).map(function (r) { return r.slice(0, 3); });
    return json_({ ok: true, info: info, worship: worship, shows: shows, history: rows_(ss, '지난무대').filter(function (r) { return r[1].trim(); }).map(function (r) { return r.slice(0, 3); }), sermons: sermons_(info), news: news_(ss), boards: boards_(), people: people_(ss), depts: depts_(ss), photos: photos_(ss), exhibits: exhibits_(ss), works: works_(ss), login: !!ss.getSheetByName('회원'), apply: !!ss.getSheetByName('대관') });
  } catch (e) { console.error(e); return json_({ ok: false, error: '내용을 불러오지 못했습니다.' }); }
}

/* ---------- 로그인 ---------- */
function clean_(v, max) { return String(v == null ? '' : v).replace(/[\x00-\x1f]/g, ' ').replace(/^[\s=+\-@']+/, '').trim().slice(0, max); }

function action_(p) {
  const ss = book_();
  if (p.action === 'login') return member_(ss, p);
  if (p.action === 'admin') return admin_(ss, p);
  if (p.action === 'logout') { if (p.token) CacheService.getScriptCache().remove('admin-' + p.token); return { ok: true }; }
  if (p.action === 'apply') return apply_(ss, p);
  if (['adminCount', 'adminList', 'adminSet', 'photoAdd', 'photoDel', 'deptSet', 'newsSet'].indexOf(p.action) >= 0) {
    const who = who_(p);
    if (!who) return { ok: false, expired: true, error: '관리자로 다시 로그인해 주세요.' };
    if (p.action === 'photoAdd') return photoAdd_(ss, p, who);
    if (p.action === 'photoDel') return photoDel_(ss, p);
    if (p.action === 'newsSet') return newsSet_(ss, p);
    if (p.action === 'deptSet') return deptSet_(ss, p);
    return p.action === 'adminCount' ? { ok: true, count: count_(ss) } : p.action === 'adminList' ? board_(ss) : set_(ss, p, who);
  }
  if (p.action !== 'newsAdd' && p.action !== 'newsDel') return { ok: false, error: '알 수 없는 요청입니다.' };

  if (!who_(p)) return { ok: false, expired: true, error: '관리자로 다시 로그인해 주세요.' };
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

/* ---------- 대관 신청과 관리자 현황 ---------- */
function who_(p) { return /^[\w-]{30,80}$/.test(String(p.token)) ? CacheService.getScriptCache().get('admin-' + p.token) || '' : ''; }
function now_() { return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'); }
function no_(head) { return head + '-' + Utilities.getUuid().replace(/-/g, '').slice(0, 6).toUpperCase(); }
function phone_(v) {
  const d = String(v || '').replace(/\D/g, '');
  return /^0\d{8,10}$/.test(d) ? d.replace(/^(02|\d{3})(\d{3,4})(\d{4})$/, '$1-$2-$3') : '';
}
// 메일을 못 보내도 접수는 그대로 남습니다.
function notify_(ss, subject, lines) {
  try {
    const row = rows_(ss, '기본정보').filter(function (r) { return r[0].trim() === MAIL_KEY; })[0];
    const to = (row ? row[1] : '').split(/[,\s]+/).filter(function (m) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(m); });
    if (to.length) MailApp.sendEmail({ to: to.join(','), name: '구미중부교회 홈페이지', subject: subject, body: lines.join('\n') + '\n\n현황 보기: https://tem1004-eng.github.io/jungbu/admin/' });
  } catch (e) { console.error(e); }
}

function apply_(ss, p) {
  if (!ss.getSheetByName('대관')) return { ok: false, error: '온라인 신청을 준비하고 있습니다. 전화로 문의해 주세요.' };
  const place = String(p.place), name = clean_(p.name, 30), phone = phone_(p.phone), title = clean_(p.title, 60);
  const from = date_(p.from), to = date_(p.to) || from, today = now_().slice(0, 10);
  if (PLACES.indexOf(place) < 0) return { ok: false, error: '대관할 곳을 골라 주세요.' };
  if (!name) return { ok: false, error: '이름을 적어 주세요.' };
  if (!phone) return { ok: false, error: '연락처를 확인해 주세요.' };
  if (!title) return { ok: false, error: '행사나 전시 이름을 적어 주세요.' };
  if (!from) return { ok: false, error: '날짜를 골라 주세요.' };
  if (from < today) return { ok: false, error: '지난 날짜는 신청할 수 없습니다.' };
  if (to < from) return { ok: false, error: '끝나는 날이 시작하는 날보다 빠릅니다.' };
  if (p.agree !== true) return { ok: false, error: '이름과 연락처 전달에 동의해 주세요.' };
  const text = String(p.text == null ? '' : p.text).split(/\r?\n/).map(function (l) { return clean_(l, 300); }).filter(String).join('\n').slice(0, 1000);
  let id;
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    // 단추를 두 번 누르거나 다시 보내도 한 건만 남깁니다
    const same = rows_(ss, '대관').filter(function (r) { return r[1] === place && r[5] === phone && r[7] === title && date_(r[9]) === from && date_(r[10]) === to && r[3].trim() === '접수'; })[0];
    if (same) return { ok: true, no: same[2], again: true };
    const cache = CacheService.getScriptCache(), n = +cache.get('applies') || 0;
    if (n >= 40) return { ok: false, error: '지금은 신청이 많습니다. 잠시 뒤에 다시 하시거나 전화해 주세요.' };
    cache.put('applies', String(n + 1), 600);
    id = no_(place === '소극장' ? 'T' : 'G');
    const sh = ss.getSheetByName('대관');
    sh.getRange(sh.getLastRow() + 1, 1, 1, TABS['대관'].length).setNumberFormat('@').setValues([[now_(), place, id, '접수', name, phone, clean_(p.group, 40), title, clean_(p.kind, 20), from, to, clean_(p.time, 40), clean_(p.size, 40), text, '', '']]);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  notify_(ss, '[' + place + ' 신청] ' + title + ' (' + from + ')', ['신청 번호: ' + id, '이름: ' + name, '연락처: ' + phone, '단체: ' + (clean_(p.group, 40) || '없음'), '기간: ' + from + (to !== from ? ' ~ ' + to : ''), '시간: ' + (clean_(p.time, 40) || '적지 않음'), '내용: ' + (text || '적지 않음')]);
  return { ok: true, no: id };
}

// 시트에 손으로 적은 줄에도 번호와 상태를 채워, 현황에서 빠지지 않게 합니다.
function fill_(ss, name, idAt, stateAt, head) {
  const sh = ss.getSheetByName(name);
  if (!sh) return [];
  let rows = rows_(ss, name);
  const lack = function (r) { return r.slice(0, 8).some(function (c) { return String(c || '').trim(); }) && (!String(r[idAt] || '').trim() || !String(r[stateAt] || '').trim()); };
  if (rows.some(lack)) {
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      rows = rows_(ss, name);
      rows.forEach(function (r, i) {
        if (!lack(r)) return;
        if (!String(r[idAt] || '').trim()) { r[idAt] = no_(head(r)); sh.getRange(i + 2, idAt + 1, 1, 1).setNumberFormat('@').setValues([[r[idAt]]]); }
        if (!String(r[stateAt] || '').trim()) { r[stateAt] = '접수'; sh.getRange(i + 2, stateAt + 1, 1, 1).setNumberFormat('@').setValues([['접수']]); }
      });
      SpreadsheetApp.flush();
    } finally { lock.releaseLock(); }
  }
  return rows.map(function (r) { const a = []; for (let i = 0; i < TABS[name].length; i++) a.push(String(r[i] == null ? '' : r[i]).trim()); return a; }).filter(function (r) { return r[idAt]; });
}
function seatRows_(ss) { return fill_(ss, '예약', 8, 6, function () { return 'S'; }); }
function rentRows_(ss) { return fill_(ss, '대관', 2, 3, function (r) { return r[1] === '갤러리' ? 'G' : 'T'; }); }
function count_(ss) {
  const rents = rentRows_(ss).filter(function (r) { return r[3] === '접수'; });
  return { seats: seatRows_(ss).filter(function (r) { return r[6] === '접수'; }).length, theater: rents.filter(function (r) { return r[1] !== '갤러리'; }).length, gallery: rents.filter(function (r) { return r[1] === '갤러리'; }).length };
}
function board_(ss) {
  const info = info_(ss);
  return {
    ok: true, at: now_(), rows: info.rows, cols: info.cols, aisle: info.aisle,
    shows: shows_(ss).map(function (s) { return { id: s.id, title: s.title, date: s.date, time: s.time }; }),
    exhibits: exhibits_(ss).map(function (e) { return { title: e.title, from: e.from, to: e.to }; }),
    seats: seatRows_(ss).map(function (r) { return { at: r[0], show: r[1], when: r[2], seats: seatList_(r), name: r[4], phone: r[5], state: r[6], showId: r[7], id: r[8], memo: r[9], log: r[10] }; }),
    rents: rentRows_(ss).map(function (r) { return { at: r[0], place: r[1], id: r[2], state: r[3], name: r[4], phone: r[5], group: r[6], title: r[7], kind: r[8], from: date_(r[9]), to: date_(r[10]) || date_(r[9]), time: r[11], size: r[12], text: r[13], memo: r[14], log: r[15] }; })
  };
}

// 상태와 메모 바꾸기. was: 관리자가 보고 있던 상태. 그 사이 다른 사람이 바꿨으면 덮어쓰지 않습니다.
function set_(ss, p, who) {
  const seat = p.type === 'seat', name = seat ? '예약' : '대관', states = seat ? SEAT_STATES : RENT_STATES;
  const at = seat ? { id: 8, state: 6, memo: 9, log: 10 } : { id: 2, state: 3, memo: 14, log: 15 };
  if (states.indexOf(p.state) < 0) return { ok: false, error: '상태를 다시 골라 주세요.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const rows = rows_(ss, name), i = rows.findIndex(function (r) { return String(r[at.id] || '').trim() === String(p.id) && String(p.id); });
    if (i < 0) return { ok: false, stale: true, error: '이 신청을 찾지 못했습니다. 목록을 새로 불러옵니다.' };
    const r = rows[i], old = r[at.state].trim();
    if (old !== p.was) return { ok: false, stale: true, error: '그 사이 상태가 "' + old + '"(으)로 바뀌었습니다. 확인하고 다시 해 주세요.' };
    if (seat && old === '취소' && p.state !== '취소') {
      const used = [].concat.apply([], taken_(ss, r[7]).map(seatList_)), hit = seatList_(r).filter(function (s) { return used.indexOf(s) >= 0; });
      if (hit.length) return { ok: false, error: hit.join(', ') + ' 자리에 이미 다른 예약이 있어 되살릴 수 없습니다.' };
    }
    if (!seat && p.state === '확정' && old !== '확정' && p.force !== true) {
      const from = date_(r[9]), to = date_(r[10]) || from, meet = function (a, b) { return a && a <= to && (b || a) >= from; };
      const hit = rows.filter(function (x, k) { return k !== i && x[1] === r[1] && x[3].trim() === '확정' && meet(date_(x[9]), date_(x[10])); }).map(function (x) { return x[7] + ' (' + x[9] + ')'; })
        .concat(r[1] === '갤러리' ? exhibits_(ss).filter(function (e) { return e.from && meet(e.from, e.to || '9999'); }).map(function (e) { return '전시 ' + e.title; }) : shows_(ss).filter(function (s) { return meet(s.date); }).map(function (s) { return '공연 ' + s.title + ' (' + s.date + ')'; }));
      if (hit.length) return { ok: false, conflict: hit, error: '같은 날짜에 이미 일정이 있습니다.' };
    }
    const memo = String(p.memo == null ? r[at.memo] || '' : p.memo).split(/\r?\n/).map(function (l) { return clean_(l, 300); }).join('\n').trim().slice(0, 1000);
    const did = [old !== p.state ? old + ' → ' + p.state : '', memo !== String(r[at.memo] || '').trim() ? '메모 고침' : ''].filter(String).join(', ');
    if (did) {
      const log = [now_().slice(0, 16) + ' ' + who + ': ' + did].concat(String(r[at.log] || '').split('\n').filter(String)).slice(0, 30).join('\n');
      const sh = ss.getSheetByName(name);
      sh.getRange(i + 2, at.state + 1, 1, 1).setNumberFormat('@').setValues([[p.state]]);
      sh.getRange(i + 2, at.memo + 1, 1, 2).setNumberFormat('@').setValues([[memo, log]]);
      SpreadsheetApp.flush();
    }
  } finally { lock.releaseLock(); }
  return board_(ss);
}

function admins_() {
  const props = PropertiesService.getScriptProperties(), get = function (k) { return String(props.getProperty(k) || '').trim(); };
  return ADMINS.map(function (a) { return { key: a[0], base: a[1], name: get(a[0] + '_NAME') || a[1], password: get(a[0] + '_PASSWORD') }; });
}

// 관리자: 아이디와 스크립트 속성의 비밀번호. 다섯 번 틀리면 그 아이디를 10분 동안 막습니다.
function admin_(ss, p) {
  const want = String(p.name || '').replace(/\s+/g, '').toLowerCase();
  const same = function (k) { return all.filter(function (a) { return a[k].replace(/\s+/g, '').toLowerCase() === want; })[0]; };
  const all = admins_(), found = same('name') || same('base'), wrong = { ok: false, error: '아이디나 비밀번호가 맞지 않습니다.' };
  if (!found) return wrong;
  const name = found.name, real = found.password;
  if (real.length < 6) return { ok: false, error: real ? '등록한 비밀번호가 여섯 자보다 짧습니다. 스크립트 속성에서 여섯 자 이상으로 바꿔 주세요.' : '이 관리자의 비밀번호가 아직 없습니다. 앱스크립트 스크립트 속성의 ' + found.key + '_PASSWORD를 확인해 주세요.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const cache = CacheService.getScriptCache(), key = 'admin-miss-' + found.key, miss = +cache.get(key) || 0;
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
    const no = no_('S');
    sh.getRange(sh.getLastRow() + 1, 1, 1, TABS['예약'].length).setNumberFormat('@').setValues([[
      now_(), show.title, show.date + ' ' + show.time, seats.join(', '), name, phone, '접수', show.id, no, '', ''
    ]]);
    SpreadsheetApp.flush();
    lock.releaseLock(); lock = null;
    notify_(ss, '[좌석 예약] ' + show.title + ' ' + seats.length + '석', ['예약 번호: ' + no, '공연: ' + show.title + ', ' + show.date + ' ' + show.time, '좌석: ' + seats.join(', '), '이름: ' + name, '연락처: ' + phone]);
    return json_({ ok: true, no: no, taken: used.concat(seats) });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: '저장하지 못했습니다. 전화로 문의해 주세요.' });
  } finally { if (lock) lock.releaseLock(); }
}
