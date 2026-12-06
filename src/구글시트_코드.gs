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
