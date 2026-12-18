/**
 * 원재료 재고 알림 (교육용 예시) — 구글 시트 '원재료_입출고' 에 붙여 씁니다.
 * 판정(재고 부족·주문 필요)은 '재고현황' 시트의 수식이 합니다. 이 코드는 결과를 읽어 알리기만 합니다.
 * 쓰는 법: 붙여넣고 저장 → 구글 시트 새로고침 → 위쪽 '재고알림' 메뉴
 *   - 지금 재고 확인 : 바로 점검하고 메일 보내기 (처음 한 번 권한 승인)
 *   - 자동 알림 켜기 : 매일 아침 8시 + '입출고_정리'를 고칠 때 자동 점검
 *   - 자동 알림 끄기 : 자동 점검 멈추기
 */
const STATUS_SHEET = '재고현황';   // 2행 머리글, 3행부터 품목
const LOG_SHEET = '입출고_정리';    // 이 시트를 고치면 바로 점검
const ALERT_TO = '';                // 비우면 스크립트를 실행한 내 메일로 보냄
const ADD_CALENDAR = false;         // true면 구글 캘린더에 '원료 주문' 일정도 등록

// 상태가 '정상'이 아닌 품목을 모읍니다.
function findAlerts_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(STATUS_SHEET);
  const rows = sh.getRange(3, 1, sh.getLastRow() - 2, 9).getDisplayValues();
  return rows
    .filter(r => r[0] && r[8] && r[8] !== '정상')
    .map(r => ({ code: r[0], name: r[1], unit: r[2], safe: r[3], now: r[6], need: r[7], status: r[8] }));
}

// 메일(과 캘린더)로 알립니다. 같은 내용은 하루에 한 번만 보냅니다.
function checkStock() {
  const items = findAlerts_();
  const props = PropertiesService.getDocumentProperties();
  const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  const sign = today + '|' + items.map(i => i.code + i.status).join(',');
  if (items.length === 0) {
    Logger.log('보낼 알림 없음 (0건)');
    return '확인할 원료가 없습니다. 모두 정상입니다.';
  }
  if (props.getProperty('lastAlert') === sign) {
    Logger.log('오늘 같은 내용을 이미 보냄 (' + items.length + '건)');
    return '오늘 같은 내용(' + items.length + '건)은 이미 메일로 보냈습니다.';
  }
  const to = ALERT_TO || Session.getActiveUser().getEmail();
  const lines = items.map(i => `· [${i.status}] ${i.code} ${i.name}: 현재고 ${i.now}${i.unit} / 안전재고 ${i.safe} / 7일 내 필요 ${i.need}`);
  const url = SpreadsheetApp.getActive().getUrl();
  MailApp.sendEmail(to, `[재고알림] 원료 확인 ${items.length}건`,
    '아래 원료를 확인하고 주문 여부를 결재해 주세요.\n\n' + lines.join('\n') + '\n\n시트: ' + url +
    '\n\n※ 장부 재고입니다. 자투리 미입력이 있을 수 있으니 재물조사 결과와 함께 확인하세요.');
  if (ADD_CALENDAR) {
    CalendarApp.getDefaultCalendar().createAllDayEvent('원료 주문 확인: ' + items.map(i => i.name).join(', '), new Date(),
      { description: lines.join('\n') });
  }
  props.setProperty('lastAlert', sign);
  Logger.log('알림 보냄: ' + items.length + '건 → ' + to);
  return '메일을 보냈습니다: 확인할 원료 ' + items.length + '건 → ' + to;
}

// 입출고_정리 시트를 고치면 바로 점검합니다(설치형 트리거로 실행).
function onStockEdit(e) {
  if (!e || e.range.getSheet().getName() !== LOG_SHEET) return;
  SpreadsheetApp.flush();   // 수식이 다시 계산된 뒤 읽기
  checkStock();
}

// 자동 알림 켜기: 매일 아침 8시 점검 + 입력할 때 점검 (여러 번 눌러도 2개만 남음)
function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('checkStock').timeBased().everyDays(1).atHour(8).create();
  ScriptApp.newTrigger('onStockEdit').forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create();
  Logger.log('트리거 2개 설치 완료');
}

// 자동 알림 끄기
function removeTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  Logger.log('트리거 모두 삭제');
}

// 시트를 열면 위쪽에 '재고알림' 메뉴를 만듭니다.
function onOpen() {
  SpreadsheetApp.getUi().createMenu('재고알림')
    .addItem('지금 재고 확인', 'menuCheckStock')
    .addSeparator()
    .addItem('자동 알림 켜기', 'menuInstallTriggers')
    .addItem('자동 알림 끄기', 'menuRemoveTriggers')
    .addToUi();
}

// 메뉴에서 누르면 결과를 화면 오른쪽 아래에 알려 줍니다.
function menuCheckStock() {
  SpreadsheetApp.getActive().toast(checkStock(), '재고알림', 8);
}
function menuInstallTriggers() {
  installTriggers();
  SpreadsheetApp.getActive().toast('자동 알림을 켰습니다: 매일 아침 8시 + 입출고_정리를 고칠 때', '재고알림', 8);
}
function menuRemoveTriggers() {
  removeTriggers();
  SpreadsheetApp.getActive().toast('자동 알림을 껐습니다.', '재고알림', 8);
}
