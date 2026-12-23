/**
 * 마녀공장 콘텐츠 라이브러리 - Google 스프레드시트 저장소
 *
 * 지시서를 저장하고, 광고 성과를 콘텐츠 코드(MC0001)로 연결해 대시보드를 만듭니다.
 *
 * 스크립트 속성(프로젝트 설정 > 스크립트 속성)
 *   TEAM_PASSCODE  필수. 팀원이 입력할 암호 (12자 이상 권장)
 */
const SHEETS = ['products', 'briefs', 'hooks', 'settings'];
const HEAD = ['id', '요약', '수정자', '수정 시각', 'data'];

const DIRS = ["고민 공감형", "효과 증명형", "상식 파괴형", "성분 탐구형", "사용법·꿀팁형", "지식·정보형", "비교·실험형", "리뷰·사회적 증거형", "감각·비주얼형", "스토리·브랜드형"];
const FORMATS = {"A01": "상세페이지 요약형", "A02": "카드뉴스형", "A03": "인포그래픽형", "A04": "매거진·기사형", "A05": "SNS·메신저형", "B01": "인플루언서 영상형", "B02": "UGC 셀프캠형", "B03": "전문가 설명형", "B04": "브이로그·GRWM형", "B05": "언박싱·첫인상형", "C01": "실험·테스트형", "C02": "Before & After형", "C03": "비교·대결형", "C04": "튜토리얼형", "C05": "현미경·확대 촬영형", "D01": "친구 대화형", "D02": "팟캐스트형", "D03": "거리 인터뷰형", "D04": "질문·답변형", "D05": "토론·논쟁형", "E01": "상황극형", "E02": "숏드라마형", "E03": "웹툰형", "E04": "1인 다역형", "E05": "다큐멘터리형", "F01": "2D 애니메이션형", "F02": "3D 메커니즘형", "F03": "모션그래픽형", "F04": "AI 가상모델형", "F05": "스톱모션형", "G01": "음악·공연형", "G02": "댄스·챌린지형", "G03": "밈·패러디형", "G04": "예능·게임형", "G05": "마술·퍼포먼스형", "H01": "ASMR형", "H02": "제형·매크로형", "H03": "시네마틱형", "H04": "초현실·CGI형", "H05": "트랜지션형"};
const TRIGGERS = ['', '호기심','충격','반전','참신함','상식 파괴','재미·유머','엉뚱함·발상의 전환','부조화·의외성','과장·극단성','경쟁·승부','불안·경각심','손실 회피','긴급성','희소성','소외 불안(FOMO)','선망·동경','변신·개선 기대','즉각적인 보상','편리함·귀차니즘 해소','경제적 이익·가성비','공감·자기 관련성','사회적 증거·동조','권위·전문성','비밀·내부자 정보','논쟁·편 가르기','시각적 쾌감','해소감·카타르시스','혐오와 매혹','아름다움·심미성','긴장감·결말 기대'];
const ORIGINS = ["검증된 콘텐츠의 변형·확장", "바이럴 성공 요소를 응용한 신규", "새 포맷 실험"];

const DB = '지시서_DB', RAW = '성과_RAW', CONF = '설정', DASH = '대시보드';
const RAW_HEAD = ['날짜', '광고명', '노출', '3초 조회', '클릭', '구매', '매출', '광고비(vat+)'];
const CONF_HEAD = ['사용', '파일 URL (비우면 이 파일)', '시트 이름', '날짜 열', '광고명 열', '노출 열', '3초 조회 열', '클릭 열', '구매 열', '매출 열', '광고비 열', '광고비 배수', '마지막 결과 (자동)'];
const DB_HEAD = ['콘텐츠 코드', '상품', '상품페이지', '타깃', '방향', '형식', '시선 트리거', '몰입 트리거', '구매 트리거', '후킹 유형', '첫 3초 카피', 'CTA', '매체', '시리즈', '제작 구분', '상태', '예정일', '담당', '소재 링크', '후속 조치',
  '노출', '3초 조회', '클릭', '구매', '매출', '광고비(vat+)', '3초 조회율', 'CTR', 'CVR', 'CPA', 'ROAS', 'id'];
const PERF_AT = 20; // DB_HEAD에서 '노출'의 위치
const DASH_HEAD = ['콘텐츠 수', '노출', '3초 조회율', '클릭', 'CTR', '구매', 'CVR', '매출', '광고비(vat+)', 'CPA', 'ROAS'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('콘텐츠 라이브러리')
    .addItem('대시보드 새로고침', 'refreshDashboard')
    .addItem('Meta 성과 가져오기 (최근 7일)', 'collectMeta')
    .addItem('Meta 성과 가져오기 (최근 30일)', 'collectMeta30')
    .addItem('처음 설정', 'setup')
    .addToUi();
}

/** 처음 한 번 실행: 시트, 자동 새로고침, 차트를 만듭니다. 다시 실행해도 데이터는 지워지지 않습니다. */
function setup() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  SHEETS.forEach(sheet_);
  table_(DB, DB_HEAD);
  table_(RAW, RAW_HEAD);
  if (!book.getSheetByName(CONF)) {
    table_(CONF, CONF_HEAD).getRange(2, 1, 1, 12).setValues([['Y', '', RAW].concat(RAW_HEAD, [1])]);
  }
  if (!book.getSheetByName(DASH)) {
    const d = book.insertSheet(DASH);
    d.getRange(1, 1, 5, 3).setValues([['콘텐츠 성과 대시보드', '', ''], ['', '', ''], ['시작일', '', '비우면 전체 기간'], ['종료일', '', ''], ['상품', '전체', '상품명 또는 전체']]);
    d.getRange(1, 1).setFontSize(18).setFontWeight('bold');
    d.getRange(3, 2, 3, 1).setBackground('#d4f25a');
    d.getRange(3, 2, 2, 1).setNumberFormat('yyyy-mm-dd');
    d.setColumnWidth(1, 300);
  }
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['refreshDashboard', 'onDashboardEdit'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('refreshDashboard').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('onDashboardEdit').forSpreadsheet(book).onEdit().create();
  if (typeof setupMeta_ === 'function') setupMeta_();
  assignCodes_();
  refreshDashboard();
  charts_(book.getSheetByName(DASH));
}

/** 대시보드의 기간·상품 칸을 바꾸면 바로 다시 계산합니다. */
function onDashboardEdit(e) {
  const r = e && e.range;
  if (r && r.getSheet().getName() === DASH && r.getColumn() === 2 && r.getRow() >= 3 && r.getRow() <= 5) refreshDashboard();
}

function doGet() {
  return out_({ ok: true });
}

function doPost(e) {
  try {
    const props = PropertiesService.getScriptProperties();
    const req = JSON.parse(e.postData.contents);
    const pass = props.getProperty('TEAM_PASSCODE');
    if (!pass || req.key !== pass) return out_({ error: 'auth' });

    if (req.action === 'list') return out_({ docs: list_(), perf: perfById_(), sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl() });
    if (req.action === 'write') return write_(req);
    return out_({ error: 'invalid_argument' });
  } catch (err) {
    console.error(err);
    return out_({ error: 'unavailable' });
  }
}

function list_() {
  const docs = {};
  SHEETS.forEach(name => rows_(sheet_(name)).forEach(r => {
    if (!r[0]) return;
    try { docs[name + '/' + r[0]] = JSON.parse(r[4]); } catch (err) { console.warn('읽을 수 없는 행: ' + name + '/' + r[0]); }
  }));
  return docs;
}

function write_(req) {
  const ops = req.ops || [];
  if (!ops.length || ops.length > 200) return out_({ error: 'invalid_argument' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return out_({ error: 'unavailable' });
  try {
    // 먼저 전부 검사하고, 문제가 없을 때만 저장합니다.
    const state = {};
    const plan = [];
    for (const o of ops) {
      const m = /^(products|briefs|hooks|settings)\/([\w-]{1,80})$/.exec(o.path || '');
      if (!m || ['set', 'update', 'delete'].indexOf(o.op) < 0) return out_({ error: 'invalid_argument' });
      const s = state[m[1]] = state[m[1]] || index_(m[1]);
      let data = null;
      if (o.op !== 'delete') {
        if (!o.data || typeof o.data !== 'object' || Array.isArray(o.data)) return out_({ error: 'invalid_argument' });
        if (o.op === 'update' && !s.docs[m[2]]) return out_({ error: 'invalid_argument' });
        data = Object.assign({}, o.op === 'update' ? s.docs[m[2]] : {}, o.data);
        if (m[1] === 'briefs') {
          data.code = (s.docs[m[2]] && s.docs[m[2]].code) || nextCode_(); // 코드는 한 번 정해지면 바뀌지 않습니다.
          delete data.perf; // 성과는 광고 데이터에서만 계산합니다.
        }
        if (JSON.stringify(data).length > 45000) return out_({ error: 'quota_exceeded' });
      }
      s.docs[m[2]] = data;
      plan.push({ s: s, id: m[2], path: o.path });
    }
    plan.forEach(p => save_(p.s, p.id, String(req.user || '')));
    if (state.briefs || state.products) saveDb_(null);
    SpreadsheetApp.flush();
    const saved = {};
    plan.forEach(p => { if (p.s.docs[p.id]) saved[p.path] = p.s.docs[p.id]; });
    return out_({ ok: true, saved: saved });
  } finally {
    lock.releaseLock();
  }
}

function index_(name) {
  const sheet = sheet_(name), row = {}, docs = {};
  rows_(sheet).forEach((r, i) => {
    if (!r[0]) return;
    row[r[0]] = i + 2;
    try { docs[r[0]] = JSON.parse(r[4]); } catch (err) { docs[r[0]] = null; }
  });
  return { sheet: sheet, row: row, docs: docs, next: sheet.getLastRow() + 1 };
}

function save_(s, id, user) {
  const data = s.docs[id];
  if (!data) {
    if (s.row[id]) s.sheet.getRange(s.row[id], 1, 1, HEAD.length).clearContent();
    delete s.row[id];
    return;
  }
  if (!s.row[id]) s.row[id] = s.next++;
  fit_(s.sheet, s.row[id], HEAD.length);
  const title = data.name || data.hook || data.text || '';
  const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
  const range = s.sheet.getRange(s.row[id], 1, 1, HEAD.length);
  range.setNumberFormat('@'); // 입력값이 수식으로 실행되지 않게 텍스트로 저장
  range.setValues([[id, safe_(title), safe_(user), now, JSON.stringify(data)]]);
}

function safe_(v) {
  v = String(v);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function rows_(sheet) {
  const n = sheet.getLastRow() - 1;
  return n > 0 ? sheet.getRange(2, 1, n, HEAD.length).getValues() : [];
}

function sheet_(name) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let s = book.getSheetByName(name);
  if (!s) {
    s = book.insertSheet(name);
    s.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}

/* ───────── 콘텐츠 코드 ───────── */

function nextCode_() {
  const props = PropertiesService.getScriptProperties();
  const n = Number(props.getProperty('LAST_CODE') || 0) + 1;
  if (n > 9999) throw new Error('콘텐츠 코드 9999개를 모두 사용했습니다.');
  props.setProperty('LAST_CODE', String(n)); // 삭제된 코드도 다시 쓰지 않습니다.
  return 'MC' + ('000' + n).slice(-4);
}

/** 코드가 없는 기존 지시서에 코드를 붙입니다. */
function assignCodes_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = index_('briefs');
    Object.keys(s.docs).forEach(id => {
      if (s.docs[id] && !s.docs[id].code) { s.docs[id].code = nextCode_(); save_(s, id, '자동'); }
    });
  } finally { lock.releaseLock(); }
}

/* ───────── 성과 집계 ───────── */

const zero_ = () => [0, 0, 0, 0, 0, 0, 0]; // 노출, 3초 조회, 클릭, 구매, 매출, 광고비, 3초 조회가 있는 행의 노출
const add_ = (a, b) => a.map((v, i) => v + b[i]);
const div_ = (a, b) => b ? a / b : '';
const rates_ = v => [div_(v[1], v[6]), div_(v[2], v[0]), div_(v[3], v[2]), div_(v[5], v[3]), div_(v[4], v[5])];
const num_ = v => typeof v === 'number' ? v : Number(String(v || '').replace(/[^0-9.\-]/g, '')) || 0;

/** 날짜 값, 2026. 4. 12, 2026-04-12, 20260412 형식을 모두 yyyy-MM-dd로 맞춥니다. */
function day_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v) ? '' : Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  const m = /^\s*(\d{4})\s*[.\-\/년]?\s*(\d{1,2})\s*[.\-\/월]?\s*(\d{1,2})/.exec(String(v || ''));
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}

function week_(day) {
  const p = day.split('-').map(Number), d = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
  d.setUTCDate(d.getUTCDate() - (d.getUTCDay() + 6) % 7);
  return d.toISOString().slice(0, 10);
}

/** 설정 시트에 적힌 광고 데이터를 읽습니다. 광고명 속 콘텐츠 코드로 연결합니다. */
function readAds_() {
  const book = SpreadsheetApp.getActiveSpreadsheet(), conf = table_(CONF, CONF_HEAD), n = conf.getLastRow() - 1;
  const ads = [], none = { rows: 0, cost: 0 };
  if (n < 1) return { ads: ads, none: none, bad: 0 };
  let bad = 0;
  const notes = conf.getRange(2, 1, n, 12).getValues().map(c => {
    if (String(c[0]).trim().toUpperCase() !== 'Y') return [c[2] ? '사용 안 함' : ''];
    try {
      const url = String(c[1]).trim();
      const src = !url ? book : /^https/.test(url) ? SpreadsheetApp.openByUrl(url) : SpreadsheetApp.openById(url);
      const sheet = src.getSheetByName(String(c[2]).trim());
      if (!sheet) { bad++; return ['오류: 시트를 찾을 수 없습니다']; }
      const all = sheet.getDataRange().getValues(), names = c.slice(3, 11).map(x => String(x).trim());
      const top = all.slice(0, 10).findIndex(r => r.some(x => String(x).trim() === names[1]) && r.some(x => String(x).trim() === names[0]));
      if (top < 0) { bad++; return ['오류: 날짜 열과 광고명 열을 찾을 수 없습니다']; }
      const head = all[top].map(x => String(x).trim()), at = names.map(x => x ? head.indexOf(x) : -1);
      const lost = names.filter((x, i) => x && at[i] < 0), rate = num_(c[11]) || 1;
      let hit = 0, noDay = 0;
      all.slice(top + 1).forEach(r => {
        const ad = String(r[at[1]] || '');
        if (!ad) return;
        const v = [2, 3, 4, 5, 6, 7].map(i => at[i] < 0 ? 0 : num_(r[at[i]]));
        v[5] *= rate;
        v.push(v[1] ? v[0] : 0);
        const m = /(?:^|[^A-Z0-9])(MC\d{4})(?!\d)/.exec(ad.toUpperCase()), day = day_(r[at[0]]);
        if (!m) { none.rows++; none.cost += v[5]; return; }
        if (!day) noDay++;
        hit++;
        ads.push({ code: m[1], day: day, v: v });
      });
      return ['연결 ' + hit + '행' + (noDay ? ', 날짜 오류 ' + noDay + '행' : '') + (lost.length ? ', 없는 열: ' + lost.join(', ') : '')];
    } catch (err) {
      bad++;
      return ['오류: ' + String(err.message || err).slice(0, 120)];
    }
  });
  conf.getRange(2, 13, n, 1).setValues(notes);
  return { ads: ads, none: none, bad: bad };
}

/** 1시간마다 자동 실행됩니다. 메뉴에서 직접 실행할 수도 있습니다. */
function refreshDashboard() {
  const got = readAds_(), total = {};
  got.ads.forEach(a => total[a.code] = add_(total[a.code] || zero_(), a.v));
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    saveDb_(total);
    dashboard_(got);
  } finally { lock.releaseLock(); }
}

function briefs_() {
  const docs = list_();
  const pick = p => Object.keys(docs).filter(k => k.indexOf(p + '/') === 0);
  const products = {};
  pick('products').forEach(k => products[k.slice(9)] = docs[k]);
  return pick('briefs').map(k => {
    const b = docs[k], p = products[b.pro] || {}, t = b.trig || [];
    return { id: k.slice(7), b: b, code: b.code || '', product: p.name || '상품 미정', url: p.url || '', dir: DIRS[b.dir - 1] || '', fmt: FORMATS[b.fmt] || '', trig: [0, 1, 2].map(i => TRIGGERS[t[i]] || ''), who: [b.age, b.skin, b.concern, b.buyer].filter(String).filter(Boolean).join(' · ') };
  }).sort((a, b) => a.code < b.code ? -1 : 1);
}

/** 지시서_DB를 다시 씁니다. total이 없으면 기존 성과 수치를 유지합니다. */
function saveDb_(total) {
  const sheet = table_(DB, DB_HEAD), w = DB_HEAD.length, old = Math.max(0, sheet.getLastRow() - 1);
  const keep = {};
  if (!total && old) sheet.getRange(2, 1, old, w).getValues().forEach(r => keep[r[0]] = r.slice(PERF_AT, PERF_AT + 11));
  const rows = briefs_().map(x => {
    const b = x.b, v = total && total[x.code] || zero_();
    const perf = !total && keep[x.code] || v.slice(0, 6).concat(rates_(v));
    return [x.code, x.product, x.url, x.who, x.dir, x.fmt].concat(x.trig, [b.hookType || '', b.hook || '', [b.cta, b.ctaText].filter(Boolean).join(' · '), (b.ch || []).join(', '), b.series || '', ORIGINS[b.org - 1] || '', b.st || '', b.due || '', b.own || '', b.link || '', b.act || '']).map(safe_).concat(perf, [x.id]);
  });
  if (old > rows.length) sheet.getRange(2 + rows.length, 1, old - rows.length, w).clearContent();
  if (!rows.length) return;
  fit_(sheet, rows.length + 1, w);
  sheet.getRange(2, 1, rows.length, w).setValues(rows);
  sheet.getRange(2, PERF_AT + 1, rows.length, 6).setNumberFormat('#,##0');
  sheet.getRange(2, PERF_AT + 7, rows.length, 3).setNumberFormat('0.00%');
  sheet.getRange(2, PERF_AT + 10, rows.length, 1).setNumberFormat('#,##0');
  sheet.getRange(2, PERF_AT + 11, rows.length, 1).setNumberFormat('0%');
}

/** 웹 화면에 보여줄 누적 성과 */
function perfById_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DB), out = {};
  if (!sheet || sheet.getLastRow() < 2) return out;
  sheet.getRange(2, 1, sheet.getLastRow() - 1, DB_HEAD.length).getValues().forEach(r => {
    const v = r.slice(PERF_AT, PERF_AT + 6).map(num_);
    if (v.some(Boolean)) out[r[DB_HEAD.length - 1]] = { imp: v[0], clk: v[2], buy: v[3], rev: v[4], cost: v[5], r3: r[PERF_AT + 6] ? (num_(r[PERF_AT + 6]) * 100).toFixed(1) : '' };
  });
  return out;
}

function dashboard_(got) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DASH);
  if (!sheet) return;
  const f = sheet.getRange(3, 2, 3, 1).getValues(), from = day_(f[0][0]), to = day_(f[1][0]), name = String(f[2][0]).trim();
  const all = briefs_(), byCode = {};
  all.forEach(x => byCode[x.code] = x);
  let unknown = 0;
  const ads = got.ads.filter(a => {
    const x = byCode[a.code];
    if (!x) { unknown++; return false; }
    return (!from || a.day >= from) && (!to || (a.day && a.day <= to)) && (!name || name === '전체' || x.product === name);
  });

  const group = keyOf => {
    const g = {};
    ads.forEach(a => {
      const k = keyOf(byCode[a.code], a) || '미지정', o = g[k] = g[k] || { v: zero_(), codes: {} };
      o.v = add_(o.v, a.v); o.codes[a.code] = 1;
    });
    return g;
  };
  const line = (label, o) => {
    if (!o) return [safe_(label)].concat(DASH_HEAD.map(() => ''));
    const v = o.v, r = rates_(v);
    return [safe_(label), Object.keys(o.codes).length, v[0], r[0], v[2], r[1], v[3], r[2], v[4], v[5], r[3], r[4]];
  };
  const roas = o => o.v[5] ? o.v[4] / o.v[5] : -1;
  const ranked = (g, max) => Object.keys(g).sort((a, b) => roas(g[b]) - roas(g[a])).slice(0, max).map(k => line(k, g[k]));

  const W = DASH_HEAD.length + 1, grid = [], titles = [], heads = [];
  const pad = r => r.concat(Array(W - r.length).fill(''));
  const section = (title, first, rows) => {
    titles.push(7 + grid.length); grid.push(pad([title]));
    heads.push(7 + grid.length); grid.push([first].concat(DASH_HEAD));
    (rows.length ? rows : [pad(['해당 데이터 없음'])]).forEach(r => grid.push(r));
    grid.push(pad([]));
  };
  // 차트가 참조하므로 앞의 세 표는 행 수를 고정합니다.
  section('전체', '구분', [line('합계', group(() => '합계')['합계'])]);
  const wk = group((x, a) => a.day ? week_(a.day) : ''), weeks = Object.keys(wk).filter(k => k !== '미지정').sort().slice(-12);
  section('주차별 추이 (최근 12주, 월요일 시작)', '주차', weeks.map(k => line(k, wk[k])).concat(Array(12 - weeks.length).fill(0).map(() => pad([]))));
  const gd = group(x => x.dir);
  section('방향별', '방향', DIRS.concat(['미지정']).map(k => line(k, gd[k])));
  section('형식별', '형식', ranked(group(x => x.fmt), 40));
  section('첫 3초 트리거별', '트리거', ranked(group(x => x.trig[0]), 31));
  section('후킹 유형별', '유형', ranked(group(x => x.b.hookType), 10));
  section('타깃 연령별', '연령·성별', ranked(group(x => x.b.age), 30));
  section('상품별', '상품', ranked(group(x => x.product), 50));
  section('콘텐츠별 (ROAS 높은 순, 최대 100편)', '콘텐츠', ranked(group(x => x.code + ' ' + (x.b.hook || '')), 100));

  titles.push(7 + grid.length); grid.push(pad(['점검']));
  grid.push(pad(['코드가 없는 광고 행', got.none.rows]), pad(['코드가 없는 광고비', Math.round(got.none.cost)]), pad(['DB에 없는 코드 행', unknown]), pad(['읽지 못한 성과 시트', got.bad]));

  const old = sheet.getLastRow() - 6;
  if (old > 0) sheet.getRange(7, 1, old, W).clearContent().setBackground(null).setFontColor(null).setFontWeight('normal');
  const n = grid.length;
  fit_(sheet, n + 7, W);
  sheet.getRange(7, 1, n, 1).setNumberFormat('@');
  sheet.getRange(7, 2, n, W - 1).setNumberFormat('#,##0');
  [4, 6, 8].forEach(c => sheet.getRange(7, c, n, 1).setNumberFormat('0.00%'));
  sheet.getRange(7, W, n, 1).setNumberFormat('0%');
  sheet.getRange(7, 1, n, W).setValues(grid);
  titles.forEach(r => sheet.getRange(r, 1, 1, W).setFontWeight('bold').setFontColor('#4f35c4'));
  heads.forEach(r => sheet.getRange(r, 1, 1, W).setFontWeight('bold').setFontColor('#ffffff').setBackground('#1f1a2e'));
  sheet.getRange(2, 1).setValue('마지막 새로고침 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'));
}

function charts_(sheet) {
  if (sheet.getCharts().length) return;
  // 전체 7~10행, 주차별 11행 제목·12행 머리글·13~24행, 방향별 26행 제목·27행 머리글·28~38행
  sheet.insertChart(sheet.newChart().setChartType(Charts.ChartType.LINE)
    .addRange(sheet.getRange(12, 1, 13, 1)).addRange(sheet.getRange(12, 12, 13, 1)).setNumHeaders(1)
    .setOption('title', '주차별 ROAS').setOption('colors', ['#5b3fd6']).setPosition(7, 14, 0, 0).build());
  sheet.insertChart(sheet.newChart().setChartType(Charts.ChartType.BAR)
    .addRange(sheet.getRange(27, 1, 12, 1)).addRange(sheet.getRange(27, 12, 12, 1)).setNumHeaders(1)
    .setOption('title', '방향별 ROAS').setOption('colors', ['#5b3fd6']).setPosition(26, 14, 0, 0).build());
}

/** 시트의 행이나 열이 모자라면 늘립니다. */
function fit_(sheet, rows, cols) {
  const r = sheet.getMaxRows(), c = sheet.getMaxColumns();
  if (r < rows) sheet.insertRowsAfter(r, rows - r + 200);
  if (c < cols) sheet.insertColumnsAfter(c, cols - c);
}

function table_(name, head) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let s = book.getSheetByName(name);
  if (!s) {
    s = book.insertSheet(name);
    fit_(s, 2, head.length);
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setFontColor('#ffffff').setBackground('#1f1a2e');
    s.setFrozenRows(1);
  }
  return s;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
