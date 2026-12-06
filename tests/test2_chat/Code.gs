/**
 * 테스트 2 — 구글챗 읽기
 * - 읽기만 합니다. 메시지를 보내거나 고치지 않습니다.
 * - 메시지 본문은 출력하지 않고, 채팅방 이름·개수·메시지 시각·글자 수만 보여줍니다.
 * - 결과는 실행 로그에만 표시하고 어디에도 저장하지 않습니다.
 */

function test2_readChat() {
  try {
    const res = Chat.Spaces.list({ pageSize: 50 });
    const spaces = res.spaces || [];
    Logger.log('✅ 채팅방 목록 읽기 성공 · ' + spaces.length + '개 (최대 50개까지만 확인)');
    spaces.slice(0, 10).forEach(function (s) {
      Logger.log(' - ' + (s.displayName || '(1:1 대화)') + ' [' + s.spaceType + ']');
    });

    const target = spaces.filter(function (s) { return s.spaceType === 'SPACE'; })[0] || spaces[0];
    if (!target) {
      Logger.log('읽을 채팅방이 없습니다.');
      return;
    }
    const msgRes = Chat.Spaces.Messages.list(target.name, { pageSize: 5, orderBy: 'createTime desc' });
    const msgs = msgRes.messages || [];
    Logger.log('✅ "' + (target.displayName || '1:1 대화') + '" 최근 메시지 ' + msgs.length + '개 읽기 성공');
    msgs.forEach(function (m) {
      Logger.log(' - ' + m.createTime + ' · 글자 수 ' + (m.text || '').length);
    });
    Logger.log('끝 · 아무 메시지도 보내지 않았습니다.');
  } catch (e) {
    Logger.log('⛔ 실패: ' + e.message);
  }
}
