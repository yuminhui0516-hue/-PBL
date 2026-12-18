/**
 * 문서관리대장 자동화 예시 (강사용 정답 예시 — 훈련생은 Claude에 요구사항을 말로 정리해 직접 만들어 봅니다)
 * 시트: '문서관리대장' (2행 머리글, 3행부터 데이터), '개정이력'
 * 열: A 문서번호, B 문서명, C 구분(QM/QP/QF), D 개정번호, E 시행일, F 검토주기(개월), G 다음검토일, H 승인자, I 상태
 */
const SHEET = '문서관리대장', LOG = '개정이력', FIRST = 3;

function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== SHEET || e.range.getRow() < FIRST) return;
  const r = e.range.getRow(), c = e.range.getColumn();
  const row = sh.getRange(r, 1, 1, 9).getValues()[0];

  // 1) 문서번호 자동 부여: 문서명·구분이 있고 번호가 비어 있으면 구분별 다음 번호
  if (!row[0] && row[1] && row[2]) {
    const prefix = String(row[2]).trim();
    const nums = sh.getRange(FIRST, 1, Math.max(sh.getLastRow() - FIRST + 1, 1), 1).getValues().flat()
      .filter(v => String(v).startsWith(prefix + '-'))
      .map(v => parseInt(String(v).split('-')[1], 10) || 0);
    const next = (nums.length ? Math.max(...nums) : 0) + 1;
    sh.getRange(r, 1).setValue(prefix + '-' + String(next).padStart(2, '0'));
  }
  // 2) 다음검토일 = 시행일 + 검토주기(개월)
  if (row[4] instanceof Date && row[5]) {
    const d = new Date(row[4]); d.setMonth(d.getMonth() + Number(row[5]));
    sh.getRange(r, 7).setValue(d);
  }
  // 3) 개정번호가 바뀌면 개정이력에 한 줄 추가
  if (c === 4 && e.oldValue !== undefined && String(e.value) !== String(e.oldValue)) {
    const log = e.source.getSheetByName(LOG);
    log.appendRow([new Date(), sh.getRange(r, 1).getValue(), row[1], e.oldValue, e.value, '(개정 내용 입력)', Session.getActiveUser().getEmail()]);
  }
}

/** 매일 아침: 다음검토일이 30일 이내인 문서를 메일로 알림 (트리거: 시간 기반 › 일 단위 › 오전 8~9시) */
function dailyReviewAlert() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET);
  const data = sh.getRange(FIRST, 1, sh.getLastRow() - FIRST + 1, 9).getValues();
  const today = new Date(); const soon = [];
  data.forEach(r => {
    if (r[6] instanceof Date && r[8] !== '폐기') {
      const days = Math.ceil((r[6] - today) / 86400000);
      if (days <= 30) soon.push(`${r[0]} ${r[1]} — 다음검토일 ${Utilities.formatDate(r[6], 'Asia/Seoul', 'yyyy-MM-dd')} (${days}일)`);
    }
  });
  if (soon.length) MailApp.sendEmail(Session.getActiveUser().getEmail(), '[문서관리대장] 검토 임박 문서 ' + soon.length + '건', soon.join('\n'));
}

/** 트리거 한 번에 설치 (편집기에서 이 함수를 한 번 실행) */
function installTriggers() {
  ScriptApp.newTrigger('dailyReviewAlert').timeBased().everyDays(1).atHour(8).create();
}
