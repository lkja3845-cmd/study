/** 우리집 공부방 – 학습 기록 받기
 *  1) 이 코드를 Apps Script에 붙여넣고 저장
 *  2) 위쪽 함수 선택에서 setup 을 고르고 ▶ 실행 (처음 한 번, 시트 양식 만들기)
 *  3) 배포 → 새 배포 → 웹 앱 (실행: 나 / 액세스: 모든 사용자)
 */
const TOKEN = 'q970KMhgD3P3fZ3x';   // 앱과 짝이 맞는 확인 문자 (바꾸지 마세요)
const HEAD = ['일시','날짜','아이','과목','단원','구분','바로 맞힘','문제 수','시간(분)','틀린 문제','오답 노트 남음','id'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.token !== TOKEN) return out_('bad token');
    const sh = logSheet_();
    const last = sh.getLastRow();
    if (last > 1) {
      const start = Math.max(2, last - 300);
      const ids = sh.getRange(start, 12, last - start + 1, 1).getValues().flat();
      if (ids.indexOf(d.id) >= 0) return out_('dup');
    }
    sh.appendRow([d.when, d.date, d.name, d.subj, d.unit, d.kind,
      Number(d.stars) || 0, Number(d.total) || 0, Number(d.min) || 0,
      String(d.miss || ''), Number(d.left) || 0, String(d.id)]);
    return out_('ok');
  } catch (err) {
    return out_('error');
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return out_('우리집 공부방 기록 서버가 켜져 있어요'); }

function out_(t) { return ContentService.createTextOutput(t); }

function logSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('기록');
  if (!sh) {
    sh = ss.insertSheet('기록');
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#ffd23f');
    sh.setFrozenRows(1);
    sh.getRange('A:B').setNumberFormat('@');   // 날짜를 글자로 저장 (시간대 밀림 방지)
    sh.getRange('L:L').setNumberFormat('@');
    sh.setColumnWidth(5, 140); sh.setColumnWidth(10, 420);
  }
  return sh;
}

/** 처음 한 번 실행: 기록 탭 + 요약 탭 만들기 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  logSheet_();
  let sm = ss.getSheetByName('요약');
  if (sm) ss.deleteSheet(sm);
  sm = ss.insertSheet('요약', 0);
  const T = 'TEXT(TODAY(),"yyyy-mm-dd")';
  const kids = ['수아', '지아'];

  sm.getRange('A1').setValue('오늘 공부 현황').setFontSize(14).setFontWeight('bold');
  sm.getRange('A2:F2').setValues([['아이','오늘 판 수','바로 맞힘률','공부 시간(분)','마지막 학습','오늘 했나요?']]).setFontWeight('bold').setBackground('#ffd23f');
  kids.forEach((k, i) => {
    const r = 3 + i;
    sm.getRange(r, 1).setValue(k);
    sm.getRange(r, 2).setFormula('=COUNTIFS(기록!$C:$C,$A' + r + ',기록!$B:$B,' + T + ')');
    sm.getRange(r, 3).setFormula('=IFERROR(SUMIFS(기록!$G:$G,기록!$C:$C,$A' + r + ',기록!$B:$B,' + T + ')/SUMIFS(기록!$H:$H,기록!$C:$C,$A' + r + ',기록!$B:$B,' + T + '),"-")').setNumberFormat('0%');
    sm.getRange(r, 4).setFormula('=SUMIFS(기록!$I:$I,기록!$C:$C,$A' + r + ',기록!$B:$B,' + T + ')');
    sm.getRange(r, 5).setFormula('=IFERROR(INDEX(FILTER(기록!$A$2:$A,기록!$C$2:$C=$A' + r + '),COUNTIF(기록!$C$2:$C,$A' + r + ')),"-")');
    sm.getRange(r, 6).setFormula('=IF(B' + r + '>0,"✅ 했어요","❌ 아직")');
  });

  sm.getRange('A6').setValue('최근 7일 판 수').setFontSize(14).setFontWeight('bold');
  sm.getRange('A7').setValue('아이').setFontWeight('bold').setBackground('#ffd23f');
  for (let c = 0; c < 7; c++) {
    const day = 'TODAY()-' + (6 - c);
    sm.getRange(7, 2 + c).setFormula('=TEXT(' + day + ',"m/d ddd")').setFontWeight('bold').setBackground('#ffd23f');
    kids.forEach((k, i) => {
      const r = 8 + i;
      sm.getRange(r, 1).setValue(k);
      sm.getRange(r, 2 + c).setFormula('=COUNTIFS(기록!$C:$C,$A' + r + ',기록!$B:$B,TEXT(' + day + ',"yyyy-mm-dd"))');
    });
  }

  sm.getRange('A11').setValue('단원별 바로 맞힘률 (단계 연습)').setFontSize(14).setFontWeight('bold');
  sm.getRange('A12').setFormula('=IFERROR(QUERY(기록!A2:L,"select C, D, E, count(A), sum(G)/sum(H) where C is not null and F = \'단계 연습\' group by C, D, E label C \'아이\', D \'과목\', E \'단원\', count(A) \'판 수\', sum(G)/sum(H) \'바로 맞힘률\' format sum(G)/sum(H) \'0%\'",0),"아직 단계 연습 기록이 없어요")');

  sm.setColumnWidth(1, 90); sm.setColumnWidth(5, 150);
  const rule = SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground('#c8f0d4').setRanges([sm.getRange('B8:H9')]).build();
  sm.setConditionalFormatRules([rule]);
  ss.setActiveSheet(sm);
}

/* =====================================================================
 *  주간 리포트 메일 (휴대폰 Gmail 알림으로 받기)
 *  1) 아래 설정을 원하는 대로 바꾸고 저장
 *  2) 함수 목록에서 setupReport 선택 → ▶ 실행 → 권한 허용 (메일 보내기 권한)
 *  3) 바로 확인하려면 testReport 실행 → 메일함 확인
 *  ※ 웹 앱 재배포는 필요 없습니다.
 * ===================================================================== */
const REPORT_DAY = 'SUNDAY';   // 주간 리포트 요일: MONDAY ~ SUNDAY
const REPORT_HOUR = 20;        // 보내는 시각 (0~23시, 한국 시간)
const DAILY_REPORT = false;    // true로 바꾸면 매일 저녁 '오늘 했나요' 짧은 메일도 받음
const DAILY_HOUR = 21;
const KIDS = ['수아', '지아'];
const TZ = 'Asia/Seoul';

function setupReport() {
  ScriptApp.getProjectTriggers()
    .filter(t => ['weeklyReport', 'dailyReport'].indexOf(t.getHandlerFunction()) >= 0)
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('weeklyReport').timeBased().onWeekDay(ScriptApp.WeekDay[REPORT_DAY])
    .atHour(REPORT_HOUR).inTimezone(TZ).create();
  if (DAILY_REPORT) ScriptApp.newTrigger('dailyReport').timeBased().everyDays(1)
    .atHour(DAILY_HOUR).inTimezone(TZ).create();
  Logger.log('예약 완료: 매주 ' + REPORT_DAY + ' ' + REPORT_HOUR + '시' + (DAILY_REPORT ? ' + 매일 ' + DAILY_HOUR + '시' : ''));
}
function testReport() { weeklyReport(); }
function weeklyReport() { sendReport_(7); }
function dailyReport() { sendReport_(1); }

function ymd_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function md_(s) { return Number(s.slice(5, 7)) + '/' + Number(s.slice(8, 10)); }
function pct_(a, b) { return b ? Math.round(a / b * 100) + '%' : '-'; }
function esc_(s) { return String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }

function sendReport_(days) {
  // 날짜 칸이 글자('2026-12-08')든 날짜 값이든 모두 'yyyy-MM-dd' 글자로 맞춤
  const sheetTZ = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || TZ;
  const dkey = v => v instanceof Date ? Utilities.formatDate(v, sheetTZ, 'yyyy-MM-dd') : String(v || '').trim().slice(0, 10);
  const raw = logSheet_().getDataRange().getValues().slice(1).filter(r => r[2]);
  const nDate = raw.filter(r => r[1] instanceof Date).length;
  const rows = raw.map(r => { const c = r.slice(); c[1] = dkey(r[1]) || dkey(r[0]); c[2] = String(r[2]).trim(); return c; });
  if (nDate) fixDates_(sheetTZ);   // 시트에도 글자로 고쳐 저장 → 요약 탭 수식도 정상화
  const now = new Date(), dates = [];
  for (let i = days - 1; i >= 0; i--) dates.push(ymd_(new Date(now.getTime() - i * 864e5)));
  const prev = [];
  for (let i = 2 * days - 1; i >= days; i--) prev.push(ymd_(new Date(now.getTime() - i * 864e5)));
  const inR = (r, ds) => ds.indexOf(String(r[1])) >= 0;
  const TH = 'style="background:#ffd23f;padding:6px 8px;border:1px solid #ddd;text-align:left"';
  const TD = 'style="padding:6px 8px;border:1px solid #ddd"';
  const table = (head, body) => '<table style="border-collapse:collapse;font-size:14px;margin:6px 0 14px">'
    + '<tr>' + head.map(h => '<th ' + TH + '>' + h + '</th>').join('') + '</tr>'
    + body.map(r => '<tr>' + r.map(c => '<td ' + TD + '>' + c + '</td>').join('') + '</tr>').join('') + '</table>';

  let html = '<div style="font-family:sans-serif;color:#2b1a0e">';
  const summary = [], weekly = [];
  KIDS.forEach(k => {
    const R = rows.filter(r => r[2] === k && inR(r, dates)), P = rows.filter(r => r[2] === k && inR(r, prev));
    // 시간(분)은 예전 기록에 '켜 두고 자리 비운 시간'이 섞여 있어 한 판당 문제 수×1분까지만 인정
    const sum = (A, i) => A.reduce((a, r) => a + (i === 8 ? Math.min(Number(r[8]) || 0, Number(r[7]) || 10) : (Number(r[i]) || 0)), 0);
    const studied = dates.filter(d => R.some(r => String(r[1]) === d));
    const diff = R.length - P.length;
    summary.push([k, studied.length + '/' + days + '일', R.length + '판'
      + (days > 1 ? ' <small>(지난주 ' + (diff >= 0 ? '+' : '') + diff + ')</small>' : ''),
      pct_(sum(R, 6), sum(R, 7)), sum(R, 8) + '분']);
    if (days === 1) return;

    html += '<h3 style="margin:18px 0 4px">' + k + '</h3>';

    // 단원별: 지난주 vs 이번 주 (단계 연습)
    const byUnit = A => {
      const U = {};
      A.filter(r => r[5] === '단계 연습').forEach(r => {
        const key = r[3] + ' · ' + r[4];
        U[key] = U[key] || { n: 0, s: 0, t: 0 };
        U[key].n++; U[key].s += Number(r[6]) || 0; U[key].t += Number(r[7]) || 0;
      });
      return U;
    };
    const UC = byUnit(R), UP = byUnit(P), acc = u => u && u.t ? u.s / u.t : null;
    const units = Object.keys(Object.assign({}, UP, UC)).map(key => {
      const c = acc(UC[key]), pv = acc(UP[key]), d = c != null && pv != null ? Math.round((c - pv) * 100) : null;
      const st = c == null ? ['💤', '이번 주 안 함', 4] : c < .7 ? ['⚠', '어려움', 0] : d != null && d <= -10 ? ['📉', '떨어짐', 1]
        : d != null && d >= 10 ? ['📈', '좋아짐', 2] : pv == null ? ['🆕', '새로 시작', 3] : ['✅', '안정', 3];
      return { key, c, pv, d, n: UC[key] ? UC[key].n : 0, st };
    }).sort((x, y) => x.st[2] - y.st[2] || (x.c == null ? 1 : x.c) - (y.c == null ? 1 : y.c));
    const pc = v => v == null ? '-' : Math.round(v * 100) + '%';
    const up = units.filter(u => u.st[1] === '좋아짐'), hard = units.filter(u => u.st[1] === '어려움' || u.st[1] === '떨어짐');
    const line = (up.length ? '📈 좋아진 단원: ' + up.map(u => esc_(u.key.split(' · ')[1]) + ' (' + pc(u.pv) + '→' + pc(u.c) + ')').join(', ') : '📈 좋아진 단원: 없음')
      + '<br>' + (hard.length ? '⚠ 어려운 단원: ' + hard.map(u => esc_(u.key.split(' · ')[1]) + ' (' + pc(u.c) + ')').join(', ') : '⚠ 어려운 단원: 없음');
    html += '<p style="margin:4px 0 8px;padding:8px 10px;background:#fff6d6;border-radius:8px">' + line + '</p>';

    if (!R.length) html += '<p>이번 주에는 공부한 기록이 없어요.</p>';
    else html += '<p style="margin:2px 0">요일별: ' + dates.map(d => {
      const n = R.filter(r => String(r[1]) === d).length;
      return md_(d) + (n ? ' ✅' + n : ' ❌');
    }).join(' · ') + '</p>';

    if (units.length) html += table(['단원 (단계 연습)', '지난주', '이번 주', '변화', '상태'],
      units.map(u => [esc_(u.key), pc(u.pv), pc(u.c) + (u.n ? ' <small>(' + u.n + '판)</small>' : ''),
        u.d == null ? '-' : (u.d > 0 ? '+' : '') + u.d + '%p', u.st[0] + ' ' + u.st[1]]));

    // 최근 4주 추이
    const wk = [];
    for (let w = 3; w >= 0; w--) {
      const ds = [];
      for (let i = 6; i >= 0; i--) ds.push(ymd_(new Date(now.getTime() - (w * 7 + i) * 864e5)));
      const W = rows.filter(r => r[2] === k && inR(r, ds));
      wk.push([md_(ds[0]) + '~' + md_(ds[6]) + (w === 0 ? ' (이번 주)' : ''),
        ds.filter(d => W.some(r => String(r[1]) === d)).length + '일', W.length + '판', pct_(sum(W, 6), sum(W, 7))]);
    }
    html += '<p style="margin:4px 0"><b>최근 4주 추이</b></p>' + table(['주', '공부한 날', '판 수', '바로 맞힘'], wk);

    weekly.push([dates[0] + '~' + md_(dates[6]), k, studied.length, R.length,
      sum(R, 7) ? Math.round(sum(R, 6) / sum(R, 7) * 100) / 100 : '', sum(R, 8),
      up.map(u => u.key.split(' · ')[1]).join(', '), hard.map(u => u.key.split(' · ')[1]).join(', ')]);
    if (!R.length) return;

    // 자주 틀린 문제
    const M = {};
    R.forEach(r => String(r[9] || '').split(' / ').filter(Boolean).forEach(m => {
      const q = m.split(' → ')[0], ans = (m.match(/정답 ([^(]+)/) || [])[1] || '';
      const f = (m.match(/처음 ([^,]+),/) || [])[1] || '';
      M[q] = M[q] || { n: 0, a: ans.trim(), f: {} }; M[q].n++; if (f) M[q].f[f.trim()] = (M[q].f[f.trim()] || 0) + 1;
    }));
    const ml = Object.keys(M).sort((a, b) => M[b].n - M[a].n).slice(0, 8);
    if (ml.length) html += '<p style="margin:4px 0"><b>틀린 문제</b> (많이 틀린 순)</p>'
      + table(['문제', '정답', '아이가 쓴 답', '횟수'], ml.map(q => [esc_(q), esc_(M[q].a),
        esc_(Object.keys(M[q].f).sort((x, y) => M[q].f[y] - M[q].f[x]).slice(0, 3).join(', ')), M[q].n]));
  });

  const range = days > 1 ? md_(dates[0]) + '~' + md_(dates[days - 1]) : md_(dates[0]);
  const top = '<h2 style="margin:0 0 6px">우리집 공부방 ' + (days > 1 ? '주간 리포트' : '오늘 현황') + ' (' + range + ')</h2>'
    + table(['아이', '공부한 날', '판 수', '바로 맞힘', '시간'], summary);
  html = top + html + '<p style="color:#888;font-size:12px;margin-top:16px">⚠ 어려움 = 이번 주 바로 맞힘 70% 미만 · 📈/📉 = 지난주보다 10%p 이상 오르거나 내림 · 판 수가 1~2판이면 우연일 수 있어요.<br>주차별 기록은 시트 "주간 기록" 탭, 자세한 기록은 "기록" 탭에 있어요.</p></div>';

  html = html.slice(0, -6) + ('<p style="color:#aaa;font-size:11px">기록 ' + raw.length + '줄 확인'
    + (nDate ? ' · 날짜값 ' + nDate + '줄 변환' : '') + ' · 최근 날짜 ' + (rows.length ? rows[rows.length - 1][1] : '-') + '</p></div>');
  const plain = html.replace(/<br>|<\/p>|<\/tr>|<\/h[23]>/g, '\n').replace(/<\/t[dh]>/g, ' | ')
    .replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
    .replace(/\n{3,}/g, '\n\n').trim();
  if (days > 1) saveWeekly_(weekly);
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    subject: '[우리집 공부방] ' + (days > 1 ? '주간 리포트 ' : '오늘 현황 ') + range,
    body: plain, htmlBody: html
  });
}

/** 주간 기록 탭: 매주 아이별 한 줄 누적 (같은 주를 다시 보내면 덮어씀) */
function saveWeekly_(list) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('주간 기록');
  if (!sh) {
    sh = ss.insertSheet('주간 기록');
    sh.getRange(1, 1, 1, 8).setValues([['주', '아이', '공부한 날', '판 수', '바로 맞힘', '시간(분)', '좋아진 단원', '어려운 단원']])
      .setFontWeight('bold').setBackground('#ffd23f');
    sh.setFrozenRows(1); sh.getRange('A:A').setNumberFormat('@'); sh.getRange('E:E').setNumberFormat('0%');
    sh.setColumnWidth(7, 220); sh.setColumnWidth(8, 220);
  }
  const last = sh.getLastRow(), cur = last > 1 ? sh.getRange(2, 1, last - 1, 2).getValues() : [];
  list.forEach(row => {
    const i = cur.findIndex(c => String(c[0]) === row[0] && c[1] === row[1]);
    if (i >= 0) sh.getRange(i + 2, 1, 1, row.length).setValues([row]);
    else { sh.appendRow(row); cur.push([row[0], row[1]]); }
  });
}

/** 기록 탭의 날짜·일시 칸이 날짜 값으로 바뀌어 있으면 글자로 되돌림 (필요하면 직접 실행해도 됨) */
function fixDates_(tz) {
  tz = tz || SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || TZ;
  const sh = logSheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return;
  const rg = sh.getRange(2, 1, n, 2), v = rg.getValues();
  const out = v.map(r => [r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd HH:mm') : String(r[0]),
                          r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1])]);
  sh.getRange('A:B').setNumberFormat('@');
  rg.setValues(out);
}
function fixDates() { fixDates_(); }
