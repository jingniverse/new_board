/**
 * 테스트 1 — 업무관리 시트 읽기
 * - 읽기만 합니다. 시트에 아무것도 쓰거나 고치지 않습니다.
 * - 결과는 실행 로그에만 표시하고 어디에도 저장하지 않습니다.
 * - 셀 내용은 출력하지 않고, 탭 이름과 B~E열에 내용이 있는 행 수만 보여줍니다.
 */

// ▼ 여기에 업무관리 시트 주소(브라우저 주소창의 전체 URL)를 붙여넣으세요.
const SHEET_URL = '여기에_업무관리_시트_주소_붙여넣기';

function test1_readSheet() {
  if (SHEET_URL.indexOf('https://') !== 0) {
    Logger.log('⛔ SHEET_URL에 시트 주소를 먼저 붙여넣어 주세요.');
    return;
  }
  try {
    const ss = SpreadsheetApp.openByUrl(SHEET_URL);
    const tabs = ss.getSheets();
    Logger.log('✅ 시트 열기 성공 · 탭 ' + tabs.length + '개');
    tabs.forEach(function (sh) {
      const last = sh.getLastRow();
      if (last < 1) {
        Logger.log(' - ' + sh.getName() + ': 빈 탭');
        return;
      }
      const values = sh.getRange(1, 2, last, 4).getValues(); // B~E열
      const filled = values.filter(function (row) {
        return row.some(function (v) { return String(v).trim() !== ''; });
      }).length;
      Logger.log(' - ' + sh.getName() + ': B~E열 내용 있는 행 ' + filled + '개');
    });
    Logger.log('끝 · 시트에는 아무것도 쓰지 않았습니다.');
  } catch (e) {
    Logger.log('⛔ 실패: ' + e.message);
  }
}
