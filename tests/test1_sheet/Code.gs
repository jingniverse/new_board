/**
 * 테스트 1 — 업무관리 시트 읽기 (읽기 전용 권한만 사용)
 * - SpreadsheetApp은 읽기 전용 권한으로 다른 시트를 열 수 없어서,
 *   읽기 전용 권한으로 동작하는 Sheets 고급 서비스(Sheets API)를 씁니다.
 * - 시트에 아무것도 쓰지 않고, 셀 내용은 출력하지 않습니다.
 */
const SHEET_URL = '여기에_업무관리_시트_주소_붙여넣기';

function test1_readSheet() {
  const m = SHEET_URL.match(/\/d\/([a-zA-Z0-9-_]+)/);
  if (!m) {
    Logger.log('⛔ SHEET_URL에 시트 주소를 먼저 붙여넣어 주세요.');
    return;
  }
  const id = m[1];
  try {
    const info = Sheets.Spreadsheets.get(id, { fields: 'sheets.properties.title' });
    const titles = info.sheets.map(function (s) { return s.properties.title; });
    Logger.log('✅ 시트 열기 성공 · 탭 ' + titles.length + '개');
    titles.forEach(function (t) {
      const res = Sheets.Spreadsheets.Values.get(id, "'" + t.replace(/'/g, "''") + "'!B:E");
      const rows = res.values || [];
      const filled = rows.filter(function (r) {
        return r.some(function (v) { return String(v).trim() !== ''; });
      }).length;
      Logger.log(' - ' + t + ': B~E열 내용 있는 행 ' + filled + '개');
    });
    Logger.log('끝 · 시트에는 아무것도 쓰지 않았습니다.');
  } catch (e) {
    Logger.log('⛔ 실패: ' + e.message);
  }
}
