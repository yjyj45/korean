/**
 * 국어 4-2 복습 퀴즈 결과 받기 (구글 시트 Apps Script)
 *
 * 시트 두 개를 만듭니다.
 *  - 응시기록: 학생이 단원을 끝낼 때마다 한 줄씩 쌓입니다.
 *              노란 칸(9번·10번 교사 점수)에 0~3을 쓰면 자동 점수 대신 그 점수가 총점에 들어갑니다.
 *  - 학생별 결과: 반·번호별로 단원마다 가장 최근 총점을 보여 줍니다. (수식으로 자동 계산)
 *
 * 처음 한 번: 위 메뉴에서 setup 을 골라 ▶ 실행 → 권한 허용.
 * 그다음: 배포 → 새 배포 → 유형 "웹 앱", 실행 사용자 "나", 액세스 권한 "모든 사용자" → 배포 → 웹 앱 URL 복사.
 */

const LOG = '응시기록';
const SUM = '학생별 결과';
const UNITS = ['1단원', '2단원', '3단원', '4단원', '5단원'];
const LOG_HEAD = ['제출 시각', '반', '번호', '단원',
  '객관식·단답형 (10점)', '한 번에 맞힘', '다시 도전해 맞힘', '정답 확인',
  '문항별 결과 (O 한 번에 · △ 다시 도전 · X 틀림 · 서 서술형 점수)',
  '9번 답안', '9번 확인된 요소', '9번 자동 점수', '9번 교사 점수',
  '10번 답안', '10번 확인된 요소', '10번 자동 점수', '10번 교사 점수',
  '총점 (16점)'];
const SUM_HEAD = ['반', '번호'].concat(UNITS, ['합계 (80점)']);

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let log = ss.getSheetByName(LOG);
  if (!log) log = ss.insertSheet(LOG);
  if (log.getLastRow() === 0) {
    log.appendRow(LOG_HEAD);
    log.setFrozenRows(1);
    log.getRange(1, 1, 1, LOG_HEAD.length).setFontWeight('bold').setBackground('#dbe4ff').setWrap(true);
    log.setColumnWidth(9, 260);
    log.setColumnWidth(10, 320);
    log.setColumnWidth(14, 320);
    // 교사 점수 칸: 노란색, 0~3만 입력
    const rule = SpreadsheetApp.newDataValidation().requireNumberBetween(0, 3)
      .setHelpText('0~3 사이 점수를 쓰세요. 비워 두면 자동 점수가 들어갑니다.').build();
    [13, 17].forEach(c => {
      log.getRange(2, c, log.getMaxRows() - 1, 1).setBackground('#fff4c2').setDataValidation(rule);
      log.getRange(1, c).setBackground('#ffd43b');
    });
  }
  let sum = ss.getSheetByName(SUM);
  if (!sum) sum = ss.insertSheet(SUM);
  if (sum.getLastRow() === 0) {
    sum.appendRow(SUM_HEAD);
    sum.setFrozenRows(1);
    sum.getRange(1, 1, 1, SUM_HEAD.length).setFontWeight('bold').setBackground('#dbe4ff');
  }
  const first = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(first);
}

function doGet() {
  return ContentService.createTextOutput('국어 퀴즈 결과 받기가 켜져 있어요.');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ban = toInt(d.ban, 1, 30), num = toInt(d.num, 1, 60);
    if (!ban || !num || UNITS.indexOf(d.unit) < 0) return out('bad request');
    setup();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const log = ss.getSheetByName(LOG);
    const e9 = d.es9 || {}, e10 = d.es10 || {};
    log.appendRow([new Date(), ban, num, d.unit,
      toInt(d.obj, 0, 10), toInt(d.first, 0, 10), toInt(d.second, 0, 10), toInt(d.wrong, 0, 10),
      clean(d.detail),
      clean(e9.ans), clean(e9.found), toInt(e9.auto, 0, 3), '',
      clean(e10.ans), clean(e10.found), toInt(e10.auto, 0, 3), '',
      '']);
    const r = log.getLastRow();
    log.getRange(r, 18).setFormula(`=E${r}+IF(M${r}="",L${r},M${r})+IF(Q${r}="",P${r},Q${r})`);
    const rule = SpreadsheetApp.newDataValidation().requireNumberBetween(0, 3).build();
    [13, 17].forEach(c => log.getRange(r, c).setBackground('#fff4c2').setDataValidation(rule));
    addStudent(ss.getSheetByName(SUM), ban, num);
    return out('ok');
  } finally {
    lock.releaseLock();
  }
}

function addStudent(sum, ban, num) {
  // 반·번호 순서가 유지되도록 알맞은 자리에 새 줄을 끼워 넣습니다.
  const n = sum.getLastRow();
  const rows = n > 1 ? sum.getRange(2, 1, n - 1, 2).getValues() : [];
  if (rows.some(x => x[0] === ban && x[1] === num)) return;
  let at = rows.findIndex(x => x[0] > ban || (x[0] === ban && x[1] > num));
  let r;
  if (at < 0) { r = n + 1; } else { r = at + 2; sum.insertRowBefore(r); }
  const f = UNITS.map((u, i) => {
    const col = String.fromCharCode(67 + i); // C~G
    return `=IFERROR(CHOOSEROWS(FILTER('${LOG}'!$R:$R,'${LOG}'!$B:$B=$A${r},'${LOG}'!$C:$C=$B${r},'${LOG}'!$D:$D=${col}$1),-1),"")`;
  });
  f.push(`=SUM(C${r}:G${r})`);
  sum.getRange(r, 1, 1, 2).setValues([[ban, num]]);
  sum.getRange(r, 3, 1, f.length).setFormulas([f]);
}

function toInt(v, lo, hi) {
  const n = Math.round(Number(v));
  return isFinite(n) && n >= lo && n <= hi ? n : '';
}

// 학생 답안이 = + - @ 로 시작하면 수식으로 바뀌지 않게 막습니다.
function clean(s) {
  s = String(s == null ? '' : s).slice(0, 2000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function out(s) {
  return ContentService.createTextOutput(s);
}
