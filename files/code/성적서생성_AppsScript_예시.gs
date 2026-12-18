/**
 * 시험기록 → 성적서 자동 생성 예시 (강사용)
 * 준비: 성적서_템플릿.docx를 구글 드라이브에 올려 '구글 문서로 열기' → 주소의 문서 ID를 TEMPLATE_ID에 넣기
 *       결과를 저장할 폴더 ID를 FOLDER_ID에 넣기
 * 사용: '시험기록' 시트에서 성적서를 만들 행을 선택 → 메뉴 [성적서] › [선택 행 성적서 만들기]
 */
const TEMPLATE_ID = '여기에_템플릿_문서ID', FOLDER_ID = '여기에_폴더ID';
const NAMES = { 'NB-S100': '토양개량용 미생물제', 'NB-A200': '축산 악취저감 미생물제', 'NB-W300': '수처리용 미생물제' };

function onOpen() {
  SpreadsheetApp.getUi().createMenu('성적서').addItem('선택 행 성적서 만들기', 'makeReport').addToUi();
}

function specOf(code) {
  const rows = SpreadsheetApp.getActive().getSheetByName('판정기준').getDataRange().getValues();
  const r = rows.find(x => x[0] === code);
  if (!r) throw new Error('판정기준에 없는 제품코드: ' + code);
  return { unit: r[2], cfuMin: r[3], water: r[5], phMin: r[6], phMax: r[7] };
}

function makeReport() {
  const sh = SpreadsheetApp.getActiveSheet();
  if (sh.getName() !== '시험기록') throw new Error('시험기록 시트에서 행을 선택하세요');
  const r = sh.getActiveRange().getRow();
  const [no, tdate, code, lot, mdate, cfu, unit, ecoli, water, ph, tester] = sh.getRange(r, 1, 1, 11).getValues()[0];

  // 입력 점검 (발행 전)
  const errs = [];
  if (!lot) errs.push('로트번호 없음');
  if (!tester) errs.push('시험자 없음');
  if (typeof cfu !== 'number') errs.push('총균수가 숫자가 아님');
  if (tdate < mdate) errs.push('시험일이 제조일보다 빠름');
  if (typeof ph !== 'number' || ph < 0 || ph > 14) errs.push('pH 값 이상');
  if (errs.length) { SpreadsheetApp.getUi().alert('발행 중단: ' + errs.join(', ')); return; }

  const s = specOf(code);
  const okCfu = cfu >= s.cfuMin, okE = ecoli === '불검출', okPh = ph >= s.phMin && ph <= s.phMax;
  const hasWater = typeof s.water === 'number', okW = !hasWater || water <= s.water;
  const all = okCfu && okE && okPh && okW;
  const j = ok => (ok ? '적합' : '부적합');
  const fmt = d => Utilities.formatDate(new Date(d), 'Asia/Seoul', 'yyyy-MM-dd');

  const copy = DriveApp.getFileById(TEMPLATE_ID).makeCopy(`성적서_${code}_${lot}`, DriveApp.getFolderById(FOLDER_ID));
  const body = DocumentApp.openById(copy.getId()).getBody();
  const map = {
    성적서번호: 'R-' + no, 발행일: fmt(new Date()), 제품코드: code, 제품명: NAMES[code] || '', 로트번호: lot,
    제조일: fmt(mdate), 시험일: fmt(tdate), 시험자: tester, 균수단위: s.unit,
    총균수기준: s.cfuMin.toExponential(1) + ' 이상', 총균수: cfu.toExponential(2), 총균수판정: j(okCfu),
    대장균: ecoli, 대장균판정: j(okE),
    수분기준: hasWater ? s.water + ' 이하' : '해당 없음', 수분: hasWater ? water : '해당 없음', 수분판정: hasWater ? j(okW) : '-',
    pH기준: `${s.phMin}~${s.phMax}`, pH: ph, pH판정: j(okPh),
    종합판정: j(all), 코멘트: all ? '전 항목 기준 충족' : '기준 미달 항목 있음 — 부적합 처리 절차(QP-03) 진행',
  };
  Object.entries(map).forEach(([k, v]) => body.replaceText('\\{\\{' + k + '\\}\\}', String(v)));
  SpreadsheetApp.getUi().alert('성적서를 만들었습니다: ' + copy.getUrl());
}
