/**
 * Meta 광고 성과 수집 (이 스프레드시트 전용)
 *
 * 기존 광고_집계, META_raw, meta_image와 연결되지 않습니다.
 * 광고명에 콘텐츠 코드(MC0001)가 있는 광고만 가져와 Meta_RAW에 저장합니다.
 *
 * 스크립트 속성
 *   META_TOKEN    필수. 이 라이브러리용으로 새로 발급한 토큰 (ads_read 권한만)
 *   META_VERSION  선택. 기본값 v26.0
 */
const META_RAW = 'Meta_RAW', META_ACC = 'Meta_계정';
const META_HEAD = ['날짜', '광고명', '노출', '3초 조회', '링크 클릭', '구매', '매출', '광고비(VAT 별도)', '계정', '광고 ID'];
const META_ACC_HEAD = ['사용', '계정 ID', '계정 이름', '구매 기준 (픽셀/협력광고)', '마지막 결과 (자동)'];
const META_DAYS = 7; // 전환이 뒤늦게 잡히므로 매일 최근 7일을 다시 받습니다.

/** setup()에서 자동으로 불립니다. */
function setupMeta_() {
  table_(META_RAW, META_HEAD);
  table_(META_ACC, META_ACC_HEAD);
  const conf = table_(CONF, CONF_HEAD), n = conf.getLastRow() - 1;
  const has = n > 0 && conf.getRange(2, 3, n, 1).getValues().some(r => String(r[0]).trim() === META_RAW);
  if (!has) {
    const at = conf.getLastRow() + 1;
    fit_(conf, at, CONF_HEAD.length);
    conf.getRange(at, 1, 1, 12).setValues([['Y', '', META_RAW].concat(META_HEAD.slice(0, 8), [1.1])]);
  }
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'collectMeta') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('collectMeta').timeBased().everyDays(1).atHour(7).create();
}

/** 매일 오전 7시대에 자동 실행: 최근 7일(어제까지) */
function collectMeta() {
  metaRun_(META_DAYS);
}

/** 처음 연결했을 때 한 번: 최근 30일 */
function collectMeta30() {
  metaRun_(30);
}

function metaRun_(days) {
  const token = PropertiesService.getScriptProperties().getProperty('META_TOKEN');
  if (!token) throw new Error('스크립트 속성에 META_TOKEN을 먼저 넣어 주세요.');
  const from = metaDay_(days), to = metaDay_(1);
  const acc = table_(META_ACC, META_ACC_HEAD), n = acc.getLastRow() - 1;
  if (n < 1) throw new Error('Meta_계정 탭에 광고 계정을 먼저 적어 주세요.');
  const notes = acc.getRange(2, 1, n, 4).getValues().map(a => {
    const id = String(a[1]).replace(/\D/g, '');
    if (String(a[0]).trim().toUpperCase() !== 'Y' || !id) return [id ? '사용 안 함' : ''];
    try {
      const rows = metaFetch_(id, String(a[2] || id), /협력/.test(a[3]), from, to, token);
      metaSave_(String(a[2] || id), from, to, rows);
      return [from + ' ~ ' + to + ' ' + rows.length + '행'];
    } catch (err) {
      return ['오류: ' + String(err.message || err).slice(0, 200)]; // 실패한 계정은 기존 데이터를 그대로 둡니다.
    }
  });
  acc.getRange(2, 5, n, 1).setValues(notes);
  refreshDashboard();
}

function metaDay_(ago) {
  return Utilities.formatDate(new Date(Date.now() - ago * 864e5), 'Asia/Seoul', 'yyyy-MM-dd');
}

function metaFetch_(id, name, collab, from, to, token) {
  const version = PropertiesService.getScriptProperties().getProperty('META_VERSION') || 'v26.0';
  const query = {
    level: 'ad', time_increment: 1, limit: 500,
    time_range: JSON.stringify({ since: from, until: to }),
    filtering: JSON.stringify([{ field: 'ad.name', operator: 'CONTAIN', value: 'MC' }]),
    fields: ['date_start', 'ad_id', 'ad_name', 'impressions', 'inline_link_clicks', 'spend', 'actions'].concat(collab ? ['catalog_segment_actions', 'catalog_segment_value'] : ['action_values']).join(',')
  };
  const rows = [];
  let after = '';
  for (let page = 0; page < 200; page++) {
    const q = Object.keys(query).map(k => k + '=' + encodeURIComponent(query[k])).join('&') + (after ? '&after=' + encodeURIComponent(after) : '');
    const res = UrlFetchApp.fetch('https://graph.facebook.com/' + version + '/act_' + id + '/insights?' + q, {
      headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true
    });
    const body = JSON.parse(res.getContentText());
    if (body.error) throw new Error(body.error.message + ' (코드 ' + body.error.code + ')');
    (body.data || []).forEach(d => {
      const buys = collab ? d.catalog_segment_actions : d.actions, value = collab ? d.catalog_segment_value : d.action_values;
      rows.push([d.date_start, safe_(d.ad_name), num_(d.impressions), metaPick_(d.actions, ['video_view']), num_(d.inline_link_clicks),
        metaPick_(buys, META_BUY), metaPick_(value, META_BUY), num_(d.spend), safe_(name), d.ad_id]);
    });
    after = body.paging && body.paging.next && body.paging.cursors ? body.paging.cursors.after : '';
    if (!after) return rows;
  }
  throw new Error('데이터가 너무 많아 중단했습니다.');
}

// 같은 구매가 여러 이름으로 중복 집계되므로 앞에서부터 하나만 씁니다.
const META_BUY = ['omni_purchase', 'purchase', 'offsite_conversion.fb_pixel_purchase'];

function metaPick_(list, types) {
  for (const t of types) {
    const x = (list || []).find(a => a.action_type === t);
    if (x) return num_(x.value);
  }
  return 0;
}

/** 같은 계정의 같은 기간을 새 데이터로 바꿉니다. */
function metaSave_(name, from, to, rows) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const s = table_(META_RAW, META_HEAD), w = META_HEAD.length, n = s.getLastRow() - 1;
    const keep = (n > 0 ? s.getRange(2, 1, n, w).getValues() : []).filter(r => {
      const d = day_(r[0]);
      return r[0] && !(String(r[8]) === name && d >= from && d <= to);
    }).map(r => { r[0] = day_(r[0]); r[1] = safe_(r[1]); r[8] = safe_(r[8]); r[9] = String(r[9]); return r; });
    const all = keep.concat(rows).sort((a, b) => a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0);
    if (n > all.length) s.getRange(2 + all.length, 1, n - all.length, w).clearContent();
    if (!all.length) return;
    fit_(s, all.length + 1, w);
    s.getRange(2, 1, all.length, 1).setNumberFormat('yyyy-mm-dd');
    s.getRange(2, 10, all.length, 1).setNumberFormat('@'); // 긴 광고 ID가 반올림되지 않게
    s.getRange(2, 1, all.length, w).setValues(all);
  } finally { lock.releaseLock(); }
}
