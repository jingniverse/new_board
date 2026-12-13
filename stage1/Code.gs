/**
 * 알리미 1단계 (v0.1)
 * - 내 회사 계정의 "중계 시트"에 붙이는 스크립트입니다. 원본 업무관리 시트에는 붙이지 않습니다.
 * - 원본 시트와 구글챗은 읽기만 합니다. 이 중계 시트에만 씁니다.
 * - 처음에는 시험 모드: 메일을 보내지 않고 '시험결과' 탭에만 적습니다.
 * - 메일 문구에는 금액·어르신 이름·채팅 원문을 넣지 않습니다.
 */

// ───────────────────────── 기본값 ─────────────────────────
const VERSION = '2단계 v2.5 (4칸 분류)';
const TAB = {
  SET: '설정', TASK: '업무목록', LEAD: '팀장지시', REC: '기록',
  TEST: '시험결과', PROBE: '구조확인', SENDER: '보낸사람확인', HOL: '휴일', LOG: '로그', LINK: '같은일', IMP: '중요도'
};
const STATUS = ['준비 전', '자료 대기', '확인 필요', '증빙 확인 완료', '해당 없음'];
const DONE = ['증빙 확인 완료', '해당 없음'];
const HOLIDAY_CAL = 'ko.south_korea#holiday@group.v.calendar.google.com';
const WD = ['일', '월', '화', '수', '목', '금', '토'];

const SETTINGS = [
  ['원본 시트 주소', '', '업무관리 시트 주소 전체를 붙여넣기'],
  ['읽을 탭', '', '비우면 전체 탭. 여러 개는 쉼표로 구분'],
  ['시험 모드', '켜짐', '켜짐 = 메일 안 보내고 시험결과 탭에만 적음 / 꺼짐 = 실제 메일 발송'],
  ['알림 받을 메일', '', '비우면 내 회사 메일'],
  ['팀장 사용자ID', '', '보낸사람확인 탭에서 찾아 붙여넣기 (users/숫자). 여러 명은 쉼표'],
  ['내 사용자ID', '', '보낸사람확인 탭에서 내가 보낸 메시지의 ID'],
  ['내 호칭', '', '채팅에서 나를 부르는 말. 여러 개는 쉼표 (예: 이름, 이름님)'],
  ['강동 키워드', '강동', '쉼표로 구분'],
  ['지시 키워드', '부탁,해 주세요,해주세요,해줘,까지,요청,제출,올려,회신,확인 바랍니다,필수,마감', '쉼표로 구분'],
  ['제외 키워드', '참고,고생,감사,수고,축하,ㅎㅎ,ㅋㅋ', '지시 키워드 없이 이 말만 있으면 참고로 분류'],
  ['강한 알람 간격(시간)', '1', '1 또는 2'],
  ['미리 알림 ① SV 혼자(영업일)', '5', ''],
  ['미리 알림 ② 센터장 필요(영업일)', '10', ''],
  ['미리 알림 ③ 일정 잡기(일)', '28', ''],
  ['외부 기록 경고 시작(영업일 전)', '5', '외부 기록형은 이때부터 강한 알람'],
  ['추가 휴일', '', '회사 휴무일 등. 2026-12-31 형식, 쉼표로 구분'],
  ['알림 시작일', '', '이 날짜 전에 마감된 지난 주기는 "놓침"으로 치지 않음 (처음 설정한 날)'],
  ['코드 버전', '', '시작 코드가 읽을 코드 버전(깃허브 커밋 번호). Claude가 고친 뒤 이 칸을 바꿈']
];

const TASK_H = ['키', '탭', '시작행', '기한(B)', '업무명(C)', '세부 단계(D)', '확인(E)', '주기',
  '마감규칙', '규칙 출처', '종류', '기록형', '알림', '다음 마감', '원래 마감(휴일 전)', '알림 시작', '오늘 상태', '메모', '가져온 시각'];
const LEAD_H = ['키', '받은 시각', '채팅방', '분류', '원문', '마감', '마감 근거', '상태', '내 일?', '후속', '보낸사람ID', '최근 시각', '메모', '스레드'];
const REC_H = ['기록 시각', '키', '업무명', '마감일', '상태', '① 어떻게 해결', '② 자료 어디 보관', '③ 앞으로', '증빙(파일·사진 위치)'];
const TEST_H = ['시각', '종류', '받는 곳', '제목', '본문'];
const USER_COLS = ['마감규칙', '규칙 출처', '종류', '기록형', '알림', '메모'];

// ───────────────────────── 메뉴 ─────────────────────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('알리미')
    .addItem('현황판 열기', 'openBoard')
    .addSeparator()
    .addItem('① 처음 설정 (탭 만들기)', 'setup')
    .addItem('② 원본 구조 확인', 'probeStructure')
    .addItem('③ 채팅 보낸사람 확인', 'listRecentSenders')
    .addSeparator()
    .addItem('지금 가져오기 (업무 + 채팅)', 'fetchNow')
    .addItem('선택한 줄 완료 기록 쓰기', 'startRecord')
    .addItem('채팅 다시 읽기 (팀장지시 비우고 최근 7일)', 'resetChatRead')
    .addSeparator()
    .addItem('시험: 아침 요약', 'morningDigest')
    .addItem('시험: 강한 알람 검사', 'strongCheck')
    .addItem('시험: 17시 알림', 'eveningCheck')
    .addSeparator()
    .addItem('예약 실행 켜기', 'installTriggers')
    .addItem('예약 실행 끄기', 'removeTriggers')
    .addToUi();
}

// ───────────────────────── 처음 설정 ─────────────────────────
function setup() {
  const ss = SpreadsheetApp.getActive();
  const set = ensureSheet(TAB.SET, ['항목', '값', '설명']);
  if (set.getLastRow() < 2) {
    set.getRange(2, 1, SETTINGS.length, 3).setValues(SETTINGS);
    set.getRange('B5').setValue(myEmail());
    set.getRange(SETTINGS.map(function (r) { return r[0]; }).indexOf('알림 시작일') + 2, 2).setNumberFormat('@').setValue(ymd(new Date()));
    set.setColumnWidth(1, 220).setColumnWidth(2, 380).setColumnWidth(3, 420);
  }
  ensureSheet(TAB.TASK, TASK_H);
  const lead = ensureSheet(TAB.LEAD, LEAD_H);
  const rec = ensureSheet(TAB.REC, REC_H);
  ensureSheet(TAB.TEST, TEST_H);
  ensureSheet(TAB.LOG, ['시각', '작업', '내용']);

  dropdown(lead, LEAD_H.indexOf('상태') + 1, STATUS);
  dropdown(lead, LEAD_H.indexOf('내 일?') + 1, ['맞음', '아님']);
  dropdown(rec, REC_H.indexOf('상태') + 1, STATUS);

  const first = ss.getSheetByName('시트1') || ss.getSheetByName('Sheet1');
  if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  ss.setActiveSheet(set);
  log('처음 설정', VERSION);
  toast('탭을 만들었습니다. 설정 탭 B2칸에 원본 시트 주소를 넣어 주세요.');
}

// ───────────────────────── 원본 구조 확인 (내용 대신 모양만) ─────────────────────────
function probeStructure() {
  const id = sourceId();
  const titles = listTabs(id);
  const res = Sheets.Spreadsheets.Values.batchGet(id, { ranges: titles.map(function (t) { return quoteTab(t) + '!B1:E15'; }) });
  const out = [['탭', '줄', 'B', 'C', 'D', 'E']];
  res.valueRanges.forEach(function (vr, i) {
    const rows = vr.values || [];
    if (!rows.length) { out.push([titles[i], '-', '(비어 있음)', '', '', '']); return; }
    rows.forEach(function (r, j) {
      out.push([titles[i], j + 1, shape(r[0]), shape(r[1]), shape(r[2]), shape(r[3])]);
    });
  });
  const sh = resetSheet(TAB.PROBE);
  sh.getRange(1, 1, out.length, 6).setValues(out);
  sh.getRange(1, 8, 6, 1).setValues([['읽는 법'], ['· = 빈칸'], ['날짜 = 날짜처럼 보임'], ['숫자 = 숫자'], ['글N = 글자 N자 (내용은 안 적음)'], ['이 탭은 캡처해서 보내도 안전합니다']]);
  sh.setFrozenRows(1);
  log('구조 확인', titles.length + '개 탭');
  toast('구조확인 탭을 만들었습니다. 캡처해서 보내 주세요.');
}

function shape(v) {
  const s = cell(v);
  if (!s) return '·';
  if (/^\d{4}[-.\/]\d{1,2}[-.\/]\d{1,2}/.test(s) || /^\d{1,2}[\/.]\d{1,2}$/.test(s)) return '날짜';
  if (/^-?[\d,]+(\.\d+)?$/.test(s)) return '숫자';
  return '글' + s.length;
}

// ───────────────────────── 채팅 보낸사람 확인 ─────────────────────────
function listRecentSenders() {
  const since = new Date(Date.now() - 7 * 864e5).toISOString();
  const out = [['시각', '채팅방', '보낸사람ID', '글 앞부분(20자)']];
  listSpaces().filter(function (s) { return !s.lastActiveTime || s.lastActiveTime > since; })
    .slice(0, 30).forEach(function (s) {
      const r = Chat.Spaces.Messages.list(s.name, { filter: 'createTime > "' + since + '"', pageSize: 20, orderBy: 'createTime desc' });
      (r.messages || []).forEach(function (m) {
        out.push([kst(m.createTime), spaceLabel(s), (m.sender && m.sender.name) || '', (m.text || '').replace(/\s+/g, ' ').slice(0, 20)]);
      });
    });
  const sh = resetSheet(TAB.SENDER);
  sh.getRange(1, 1, out.length, 4).setValues(out);
  sh.getRange(1, 6, 4, 1).setValues([['쓰는 법'], ['1) 팀장님이 보낸 글을 찾아 보낸사람ID(users/숫자)를 복사'], ['2) 설정 탭 "팀장 사용자ID"에 붙여넣기 (내 글의 ID는 "내 사용자ID"에)'], ['⚠ 이 탭에는 글 앞부분이 보이니 캡처해서 보내지 마세요. 다 쓰면 탭을 지워도 됩니다.']]);
  sh.setFrozenRows(1);
  log('보낸사람 확인', (out.length - 1) + '건');
  toast('보낸사람확인 탭을 만들었습니다.');
}

// ───────────────────────── 지금 가져오기 ─────────────────────────
function fetchNow() {
  ensureSettings();
  const msgs = [];
  [['업무', fetchTasks], ['채팅', fetchChat]].forEach(function (p) {
    try { msgs.push(p[0] + ': ' + p[1]()); } catch (e) { msgs.push(p[0] + ' 실패: ' + e.message); log(p[0] + ' 실패', e.message); }
  });
  toast(msgs.join(' / ') + ' (' + VERSION + ')');
}

/** 채팅을 최근 7일치부터 다시 읽기 (이미 있는 줄은 그대로, 같은 스레드는 합쳐짐) */
/** 새 버전에서 추가된 설정 줄을 설정 탭 끝에 채워 넣음 */
function ensureSettings() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.SET);
  if (!sh) return;
  const have = sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return r[0]; }) : [];
  SETTINGS.forEach(function (row) { if (have.indexOf(row[0]) < 0 && row[0] !== '알림 시작일' && row[0] !== '코드 버전') sh.appendRow(row); });
  cfg.map = null;
}

function resetChatRead() {
  ensureSettings();
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('채팅 다시 읽기', '팀장지시 탭을 비우고 최근 7일치를 처음부터 다시 읽습니다. (상태·메모에 적은 내용도 지워집니다) 진행할까요?', ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;
  const sh = resetSheet(TAB.LEAD);
  sh.getRange(1, 1, 1, LEAD_H.length).setValues([LEAD_H]).setFontWeight('bold').setBackground('#eef2f7');
  sh.setFrozenRows(1);
  PropertiesService.getScriptProperties().setProperty('chatLastRead', new Date(Date.now() - 7 * 864e5).toISOString());
  toast('채팅: ' + fetchChat() + ' (' + VERSION + ')');
}

// ───────────────────────── 업무 가져오기 ─────────────────────────
function fetchTasks() {
  const id = sourceId();
  const titles = listTabs(id);
  const want = splitList(cfg('읽을 탭'));
  const use = want.length ? titles.filter(function (t) { return want.indexOf(t) >= 0; }) : titles;
  const res = Sheets.Spreadsheets.Values.batchGet(id, { ranges: use.map(function (t) { return quoteTab(t) + '!B:E'; }) });
  const merges = mergedB(id, use, res.valueRanges);
  let tasks = [];
  res.valueRanges.forEach(function (vr, i) { tasks = tasks.concat(groupRows(use[i], vr.values || [], merges[use[i]])); });
  writeTasks(tasks);
  PropertiesService.getScriptProperties().setProperty('lastTaskFetch', String(Date.now()));
  log('업무 가져오기', tasks.length + '건');
  return tasks.length + '건';
}

/** 원본 B열(마감기한)이 여러 줄에 걸쳐 병합된 경우: {탭: {줄번호(0부터): 병합 맨 위 값}} */
function mergedB(id, tabs, valueRanges) {
  const out = {};
  const res = Sheets.Spreadsheets.get(id, { ranges: tabs.map(quoteTab), fields: 'sheets(properties(title),merges)' });
  (res.sheets || []).forEach(function (sh) {
    const t = sh.properties.title, i = tabs.indexOf(t);
    if (i < 0) return;
    const vals = valueRanges[i].values || [];
    const m = out[t] = {};
    (sh.merges || []).forEach(function (g) {
      if (!(g.startColumnIndex <= 1 && g.endColumnIndex > 1)) return;          // B열이 들어간 병합만
      const top = cell((vals[g.startRowIndex] || [])[0]);
      if (!top) return;
      for (let r = g.startRowIndex + 1; r < g.endRowIndex; r++) m[r] = top;
    });
  });
  return out;
}

/** B~E를 한 덩어리로. B·C가 빈 줄은 앞 업무의 세부 단계로 붙임 */
function groupRows(tab, rows, mb) {
  const out = [];
  let cur = null;
  rows.forEach(function (r, i) {
    let b = cell(r[0]);
    const c = cell(r[1]), d = cell(r[2]), e = cell(r[3]);
    if (!b && c && mb && mb[i]) b = mb[i];                             // 병합된 마감기한을 새 업무에도 적용
    if (!b && !c && !d && !e) return;
    if (isHeader(b, c)) return;
    if (!b && !c && !cur) return;                                   // 탭 맨 위 제목 줄
    if (b || c) {
      cur = { tab: tab, row: i + 1, b: b, c: c, d: d ? [d] : [], e: e ? [e] : [] };
      out.push(cur);
    } else {
      if (d) cur.d.push(d);
      if (e) cur.e.push(e);
    }
  });
  const seen = {};
  out.forEach(function (t) {
    let k = tab + '|' + (t.c ? t.c.replace(/\s+/g, ' ').slice(0, 60) : 'r' + t.row);
    if (seen[k]) { seen[k]++; k += '#' + seen[k]; } else seen[k] = 1;
    t.key = k;
  });
  return out;
}

function isHeader(b, c) {
  if (/^(마감\s*기한|기한|마감|일정|주기)$/.test(b) && /^(업무|업무명|업무 내용|업무\s*지침|내용|구분|)$/.test(c)) return true;
  if (/^(마감\s*기한|기한|마감)$/.test(b) && /^업무[\s(]/.test(c) && /※/.test(c)) return true;   // "업무 (※클릭 시 매뉴얼 확인 가능)"
  if (/^업무\s*지침$/.test(c) && !b) return true;
  if (/^(일별|주별|월별|분기별|반기별|연도별)\s*업무$/.test(b) && !c) return true;
  return false;
}

function writeTasks(tasks) {
  const sh = ensureSheet(TAB.TASK, TASK_H);
  const old = readTable(sh);
  const byKey = {};
  old.rows.forEach(function (r) { byKey[r['키']] = r; });
  const H = holidays();
  const done = loadDone();
  const today = d0(new Date());
  const now = stamp(new Date());

  const rows = tasks.map(function (t) {
    const prev = byKey[t.key] || {};
    const period = guessPeriod(t.tab, t.b, t.c);
    const text = [t.b, t.c].concat(t.d, t.e).join(' ');
    const mine = prev['규칙 출처'] === '내가 수정';   // 내가 고친 줄은 마감규칙·종류·기록형·알림을 그대로 둠
    const r = {
      '키': t.key, '탭': t.tab, '시작행': t.row, '기한(B)': t.b, '업무명(C)': t.c,
      '세부 단계(D)': t.d.join('\n'), '확인(E)': t.e.join('\n'), '주기': period,
      '마감규칙': mine ? prev['마감규칙'] : guessRule(period, t.b), '규칙 출처': mine ? '내가 수정' : '자동 추정',
      '종류': mine ? prev['종류'] : guessKind(text), '기록형': mine ? prev['기록형'] : guessRecordType(text),
      '알림': mine ? prev['알림'] : (['일', '주', '월', '분기', '반기', '연'].indexOf(period) >= 0 ? 'Y' : 'N'),
      '메모': prev['메모'] || '', '가져온 시각': now
    };
    const info = taskInfo(r, today, H, done);
    r['다음 마감'] = info.due ? ymd(info.due) : '';
    r['원래 마감(휴일 전)'] = info.raw && ymd(info.raw) !== ymd(info.due) ? ymd(info.raw) : '';
    r['알림 시작'] = info.start ? ymd(info.start) : '';
    r['오늘 상태'] = info.label || '';
    return TASK_H.map(function (h) { return r[h] === undefined ? '' : r[h]; });
  });
  sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), TASK_H.length).clearContent();
  if (rows.length) {
    sh.getRange(2, 1, rows.length, TASK_H.length).setValues(rows).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP).setVerticalAlignment('top');
    sh.setRowHeightsForced(2, rows.length, 21);
  }
  dropdown(sh, TASK_H.indexOf('종류') + 1, ['①', '②', '③']);
  dropdown(sh, TASK_H.indexOf('기록형') + 1, ['외부', '내부']);
  dropdown(sh, TASK_H.indexOf('알림') + 1, ['Y', 'N']);
  dropdown(sh, TASK_H.indexOf('규칙 출처') + 1, ['자동 추정', '내가 수정']);
}

// ───────────────────────── 추정 규칙 (설정 탭·업무목록에서 고칠 수 있음) ─────────────────────────
function guessPeriod(tab, b, c) {
  const t = tab + ' ' + b + ' ' + c;
  if (/수시/.test(t)) return '수시';
  if (/반기/.test(t)) return '반기';
  if (/분기/.test(t)) return '분기';
  if (/매년|연간|연별|연도|년도|연\s*\d회|\(연\)/.test(t)) return '연';
  if (/매월|월별|월간|익월|당월|\(월\)/.test(t)) return '월';
  if (/매주|주별|주간|\(주\)/.test(t)) return '주';
  if (/매일|일별|일일|\(일\)/.test(t)) return '일';
  return '모름';
}

function guessRule(period, b) {
  const t = String(b || '').replace(/\s+/g, ' ');
  if (/수령|접수\s*후|받은\s*후/.test(t)) return '수령일 대기';
  if (/\d+\s*(일|개월)\s*(이내|경과|후)|경과\s*시|포함\s*\d+\s*일/.test(t) && !/매\s*(월|년|분기|반기)|마지막|익월|당월/.test(t)) return '날짜 없음';   // "청구일 포함 3일", "1개월 경과" 같은 상대 기한
  const range = t.match(/(\d{1,2})\s*일?\s*[~∼\-]\s*(\d{1,2})\s*일/);
  const md = t.match(/(\d{1,2})\s*월\s*(\d{1,2})\s*일/);
  const monthOnly = t.match(/(\d{1,2})\s*월(?!\s*\d)/);
  const end = /말일|월말|마지막/.test(t);
  const after = /익월|다음\s*달/.test(t);
  const day = t.match(/(\d{1,2})\s*일/);
  if (period === '월') {
    if (range) return '매월 ' + (+range[1]) + '~' + (+range[2]) + '일';
    if (/말일|월말/.test(t)) return '매월 말일';
    if (day) return '매월 ' + (+day[1]) + '일';
  }
  if (period === '분기' || period === '반기') {
    const endM = period === '분기' ? '3,6,9,12' : '6,12';
    const nextM = period === '분기' ? '1,4,7,10' : '1,7';
    const listed = (t.match(/(\d{1,2})\s*월(?!\s*\d)/g) || []).map(function (x) { return parseInt(x, 10); });
    if (listed.length >= 2 && !day) return '매년 ' + listed.join(',') + '월 말일';      // "하절기 5월 / 동절기 11월"
    if (day) return '매년 ' + (after ? nextM : endM) + '월 ' + (+day[1]) + '일';
    if (end || after) return '매년 ' + (after ? nextM : endM) + '월 말일';
  }
  if (period === '연') {
    const fy = t.match(/회계\s*연도\s*개시\s*(\d{1,2})\s*일\s*전/);
    if (fy) return '매년 12월 ' + (32 - +fy[1]) + '일';                  // 1월 1일 개시 기준
    if (md) return '매년 ' + (+md[1]) + '월 ' + (+md[2]) + '일';
    if (monthOnly) return '매년 ' + (+monthOnly[1]) + '월 말일';
  }
  if (period === '주') { const w = t.match(/([월화수목금])요일/); return '매주 ' + (w ? w[1] : '금'); }   // 요일이 없으면 금요일 점검
  if (period === '일') { const tm = t.match(/\d{1,2}:\d{2}/); return '매일' + (tm ? ' ' + tm[0] : ''); }
  return '날짜 없음';
}

function guessKind(text) {
  if (/회의|교육|방문|평가|간담회|일정\s*조율/.test(text)) return '③';
  if (/센터장/.test(text)) return '②';
  return '①';
}

function guessRecordType(text) {
  return /전산|공단|시군구|청구|신고|보고|등록|입력|제출|롱텀|이지케어/.test(text) ? '외부' : '내부';
}

/** 마감규칙 글자를 해석. 알림 대상은 monthly / yearly(분기·반기 포함)만 */
function parseRule(rule) {
  const t = String(rule || '').replace(/\s+/g, ' ').trim();
  let m;
  if ((m = t.match(/^매월 (\d{1,2})~(\d{1,2})일/))) return { kind: 'monthly', from: +m[1], day: +m[2] };
  if (/^매월 말일/.test(t)) return { kind: 'monthly', day: 'end' };
  if ((m = t.match(/^매월 (\d{1,2})일/))) return { kind: 'monthly', day: +m[1] };
  if ((m = t.match(/^매년 ([\d,\s]+)월 말일/))) return { kind: 'yearly', months: nums(m[1]), day: 'end' };
  if ((m = t.match(/^매년 ([\d,\s]+)월 (\d{1,2})일/))) return { kind: 'yearly', months: nums(m[1]), day: +m[2] };
  if ((m = t.match(/^매주 ([월화수목금토일])/))) return { kind: 'weekly', weekday: WD.indexOf(m[1]) };
  if ((m = t.match(/^매일(?:\s+(\d{1,2}:\d{2}))?/))) return { kind: 'daily', time: m[1] || '' };
  return { kind: 'none' };
}

function nums(s) { return s.split(',').map(function (x) { return +x.trim(); }).filter(function (x) { return x >= 1 && x <= 12; }); }

/** from~to 사이의 마감일 목록 [{raw, due, from}] (due = 휴일이면 앞 영업일) */
function dueDates(p, from, to, H) {
  const out = [];
  if (p.kind !== 'monthly' && p.kind !== 'yearly') return out;
  for (let y = from.getFullYear(); y <= to.getFullYear(); y++) {
    for (let mo = 0; mo < 12; mo++) {
      if (p.kind === 'yearly' && p.months.indexOf(mo + 1) < 0) continue;
      const last = new Date(y, mo + 1, 0).getDate();
      const raw = new Date(y, mo, p.day === 'end' ? last : Math.min(p.day, last));
      if (raw < from || raw > to) continue;
      out.push({ raw: raw, due: prevBiz(raw, H), from: p.from ? new Date(y, mo, Math.min(p.from, last)) : null });
    }
  }
  return out;
}

/** 업무 한 줄의 오늘 기준 상태 */
function taskInfo(r, today, H, done) {
  const p = parseRule(r['마감규칙']);
  const info = { due: null, raw: null, start: null, label: '', level: '', section: '', reason: '' };
  if (p.kind === 'none') { info.label = r['마감규칙'] === '수령일 대기' ? '수령일 대기' : '날짜 없음'; return info; }
  if (p.kind === 'weekly' || p.kind === 'daily') return routineInfo(r, p, today, H, done, info);
  const list = dueDates(p, addDays(today, -120), addDays(today, 400), H);
  const isDone = function (d) { return !!done[r['키'] + '|' + ymd(d)]; };
  const ext = r['기록형'] === '외부';

  // 지난 주기 미완료 (최근 92일 이내)
  const since = cfg('알림 시작일') ? dateKey(cfg('알림 시작일')) : '0000';
  const prev = list.filter(function (x) { return x.due < today && today - x.due <= 92 * 864e5 && ymd(x.due) >= since; }).pop();
  if (prev && !isDone(prev.due)) {
    info.due = prev.due; info.raw = prev.raw; info.section = '놓침';
    const fri1 = nextWeekday(prev.due, 5);
    if (ext) { info.level = 'strong'; info.reason = '외부 기록 마감 지남'; }
    else if (today > fri1) { info.level = 'strong'; info.reason = '내부 서면 마감 후 금요일 지남 → 격상'; }
    else { info.level = 'normal'; info.reason = '내부 서면 마감 지남 (금요일 정리)'; }
    info.label = '⚠ 마감 지남 (' + ymd(prev.due) + ')';
    info.start = startOf(r, prev, H);
    return info;
  }
  const next = list.filter(function (x) { return x.due >= today; })[0];
  if (!next) return info;
  info.due = next.due; info.raw = next.raw; info.start = startOf(r, next, H);
  if (isDone(next.due)) { info.label = '✅ 이번 주기 완료'; return info; }
  const dn = Math.round((next.due - today) / 864e5);
  const warn = addBiz(next.due, -num(cfg('외부 기록 경고 시작(영업일 전)'), 5), H);
  if (+next.due === +today) {
    info.section = '오늘 마감'; info.level = ext ? 'strong' : 'normal'; info.reason = '오늘 마감';
  } else if (+info.start === +today) {
    info.section = '오늘 시작'; info.level = 'normal';
    info.reason = r['종류'] === '②' ? '센터장에게 미리 알리기' : r['종류'] === '③' ? '일정 잡기 시작' : '준비 시작';
  } else if (today > info.start) {
    info.section = '진행 중'; info.level = 'info';
    if (ext && today >= warn) {
      info.level = 'strong';
      info.reason = r['종류'] === '②' ? '센터장 이미지 없으면 현장 확인 일정 잡기' : '외부 기록 마감 임박 · 증빙 없음';
    }
  }
  info.label = info.section ? info.section + ' · 마감 D-' + dn : '대기 · 마감 D-' + dn;
  return info;
}

/** 매일·매주 점검 업무: 이번 주기(오늘 / 이번 주)의 상태 */
function routineInfo(r, p, today, H, done, info) {
  const key = r['키'];
  if (p.kind === 'daily') {
    const prev = prevBiz(addDays(today, -1), H);
    const missed = ymd(prev) >= routineSince() && !done[key + '|' + ymd(prev)];
    if (!isBiz(today, H)) { info.label = '쉬는 날'; info.routine = { kind: 'daily', off: true, missedPrev: missed ? prev : null }; return info; }
    const ok = !!done[key + '|' + ymd(today)];
    info.due = today; info.raw = today;
    info.routine = { kind: 'daily', due: today, done: ok, missedPrev: missed ? prev : null, time: p.time || '' };
    info.label = ok ? '✅ 오늘 점검 완료' : '오늘 점검';
    return info;
  }
  const mon = addDays(today, -((today.getDay() + 6) % 7));
  const raw = addDays(mon, (p.weekday + 6) % 7);
  const due = prevBiz(raw, H);
  const ok = !!done[key + '|' + ymd(due)];
  info.due = due; info.raw = raw;
  info.routine = { kind: 'weekly', due: due, done: ok, over: !ok && today > due };
  info.label = ok ? '✅ 이번 주 점검 완료' : today > due ? '⚠ 이번 주 점검 지남' : '이번 주 점검';
  return info;
}

/** 매일 점검을 처음 켠 날 (그 전날 것은 '어제 미확인'으로 치지 않음) */
function routineSince() {
  const p = PropertiesService.getScriptProperties();
  let v = p.getProperty('routineSince');
  if (!v) { v = ymd(new Date()); p.setProperty('routineSince', v); }
  return v;
}

/** 알림 대상 매일·매주 업무 목록 */
function routineItems() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.TASK);
  if (!sh) return [];
  const H = holidays(), done = loadDone(), today = d0(new Date());
  const out = [];
  readTable(sh).rows.forEach(function (r) {
    if (r['알림'] !== 'Y') return;
    const info = taskInfo(r, today, H, done);
    if (!info.routine) return;
    out.push({ key: r['키'], name: taskName(r), r: info.routine });
  });
  return out;
}

function startOf(r, x, H) {
  let s;
  if (r['종류'] === '③') s = addDays(x.due, -num(cfg('미리 알림 ③ 일정 잡기(일)'), 28));
  else if (r['종류'] === '②') s = addBiz(x.due, -num(cfg('미리 알림 ② 센터장 필요(영업일)'), 10), H);
  else s = addBiz(x.due, -num(cfg('미리 알림 ① SV 혼자(영업일)'), 5), H);
  if (x.from && x.from < s) s = x.from;
  return s;
}

function loadDone() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.REC);
  const done = {};
  if (!sh) return done;
  readTable(sh).rows.forEach(function (r) {
    if (DONE.indexOf(r['상태']) >= 0) done[r['키'] + '|' + dateKey(r['마감일'])] = r['상태'];
  });
  return done;
}

// ───────────────────────── 팀장 지시 (구글챗) ─────────────────────────
function fetchChat() {
  const leaders = splitList(cfg('팀장 사용자ID')).map(userId);
  if (!leaders.length) { log('채팅', '팀장 사용자ID가 비어 있어 건너뜀'); return '팀장 사용자ID를 먼저 설정'; }
  const props = PropertiesService.getScriptProperties();
  const last = props.getProperty('chatLastRead') || new Date(Date.now() - 3 * 864e5).toISOString();
  const startedAt = new Date().toISOString();
  const sh = ensureSheet(TAB.LEAD, LEAD_H);
  const table = readTable(sh);
  const byKey = {}, byThread = {};
  table.rows.forEach(function (r, i) { byKey[r['키']] = i; if (r['스레드']) byThread[r['스레드']] = i; });
  const ctx = {
    leaders: leaders, me: cfg('내 사용자ID') ? userId(cfg('내 사용자ID')) : '', nick: splitList(cfg('내 호칭')),
    gd: splitList(cfg('강동 키워드')), kw: splitList(cfg('지시 키워드')),
    ex: splitList(cfg('제외 키워드') || '참고,고생,감사,수고,축하,ㅎㅎ,ㅋㅋ')
  };
  let added = 0, merged = 0;
  listSpaces().filter(function (s) { return !s.lastActiveTime || s.lastActiveTime > last; }).forEach(function (s) {
    let token;
    do {
      const res = Chat.Spaces.Messages.list(s.name, { filter: 'createTime > "' + last + '"', pageSize: 100, pageToken: token, orderBy: 'createTime asc' });
      (res.messages || []).forEach(function (m) {
        if (byKey[m.name] !== undefined) return;                       // 이미 넣은 글
        const text = m.text || '';
        const sender = (m.sender && m.sender.name) || '';
        const isLeader = ctx.leaders.indexOf(sender) >= 0;
        const thread = (m.thread && m.thread.name) || '';
        // 답글(스레드 안의 댓글)만 원래 지시 줄에 붙임. 새 글은 각각 새 줄.
        if (m.threadReply && thread && byThread[thread] !== undefined) {
          const row = table.rows[byThread[thread]];
          if (String(row['후속']).indexOf(m.name) >= 0) return;
          row['후속'] = (row['후속'] ? row['후속'] + '\n' : '') + '[' + kst(m.createTime) + (isLeader ? ' 팀장' : '') + '] ' + text + ' {' + m.name + '}';
          row['최근 시각'] = kst(m.createTime);
          if (isLeader) {
            const dl = parseDeadline(text, new Date(m.createTime));
            if (dl.date) { row['마감'] = dl.label; row['마감 근거'] = dl.evidence; }
          }
          merged++;
          return;
        }
        if (!isLeader) return;
        const dl = parseDeadline(text, new Date(m.createTime));
        const cls = classify(s, m, text, ctx, dl);
        const row = {
          '키': m.name, '받은 시각': kst(m.createTime), '채팅방': spaceLabel(s), '분류': cls, '원문': text,
          '마감': dl.label, '마감 근거': dl.evidence, '상태': cls === '참고' ? '' : '준비 전', '내 일?': '',
          '후속': '', '보낸사람ID': sender, '최근 시각': kst(m.createTime), '메모': '', '스레드': thread
        };
        byKey[m.name] = table.rows.length;
        if (thread && !m.threadReply) byThread[thread] = table.rows.length;
        table.rows.push(row);
        added++;
      });
      token = res.nextPageToken;
    } while (token);
  });
  syncLeadStatus(table.rows);
  writeTable(sh, LEAD_H, table.rows);
  dropdown(sh, LEAD_H.indexOf('상태') + 1, STATUS);
  dropdown(sh, LEAD_H.indexOf('내 일?') + 1, ['맞음', '아님']);
  props.setProperty('chatLastRead', startedAt);
  log('채팅 가져오기', '새 ' + added + '건 / 후속 ' + merged + '건');
  return '새 ' + added + '건, 후속 ' + merged + '건';
}

function classify(s, m, text, ctx, dl) {
  const has = function (list) { return list.some(function (k) { return k && text.indexOf(k) >= 0; }); };
  const anns = m.annotations || [];
  const mentionMe = anns.some(function (a) {
    return a.type === 'USER_MENTION' && a.userMention && a.userMention.user && ctx.me && a.userMention.user.name === ctx.me;
  }) || has(ctx.nick);
  const mentionAll = anns.some(function (a) { return a.type === 'USER_MENTION' && a.userMention && a.userMention.user && a.userMention.user.name === 'users/all'; }) || /@(all|모두|전체)/i.test(text);
  const kw = has(ctx.kw);
  const directive = kw || (dl && dl.date && !has(ctx.ex));     // 시키는 말 또는 마감이 있음
  const toMe = s.spaceType === 'DIRECT_MESSAGE' || mentionMe || has(ctx.gd);
  if (toMe && directive) return '지시 후보';
  if (toMe) return has(ctx.ex) ? '참고' : '확인 필요';          // 나에게 온 정보·안내
  if (directive && (mentionAll || kw)) return '확인 필요';      // 팀 전체 공지
  return '참고';
}

/** 채팅 글에서 마감 찾기. 못 찾으면 '즉시' */
function parseDeadline(text, base) {
  const t = String(text || '');
  const b = d0(base);
  let m, d = null, ev = '';
  const timeM = t.match(/(오전|오후)?\s*(\d{1,2})\s*시(\s*(\d{1,2})\s*분)?\s*(까지|전)?/);
  if ((m = t.match(/(\d{1,2})\s*월\s*(\d{1,2})\s*일/))) { d = fitYear(b, +m[1], +m[2]); ev = m[0]; }
  else if ((m = t.match(/(^|[^\d.])(\d{1,2})\s*\/\s*(\d{1,2})(?![\d\/])/))) { d = fitYear(b, +m[2], +m[3]); ev = m[0].trim(); }
  else if ((m = t.match(/모레/))) { d = addDays(b, 2); ev = m[0]; }
  else if ((m = t.match(/내일/))) { d = addDays(b, 1); ev = m[0]; }
  else if ((m = t.match(/다음\s*주\s*([월화수목금토일])?요?일?/))) {
    const wd = m[1] ? WD.indexOf(m[1]) : 5;
    d = addDays(nextWeekday(b, 1), wd === 0 ? 6 : wd - 1); ev = m[0].trim();
  }
  else if ((m = t.match(/(이번\s*주|금주)\s*([월화수목금토일])?요?일?/))) {
    const wd = m[2] ? WD.indexOf(m[2]) : 5;
    d = addDays(b, ((wd - b.getDay()) + 7) % 7); ev = m[0].trim();
  }
  else if ((m = t.match(/([월화수목금])요일\s*(까지|전|오전|오후)/))) { d = addDays(b, ((WD.indexOf(m[1]) - b.getDay()) + 7) % 7 || 7); ev = m[0]; }
  else if ((m = t.match(/(\d{1,2})\s*일\s*(까지|전|내|오전|오후)/))) {
    d = new Date(b.getFullYear(), b.getMonth(), +m[1]);
    if (d < b) d = new Date(b.getFullYear(), b.getMonth() + 1, +m[1]);
    ev = m[0];
  }
  else if ((m = t.match(/이번\s*달|월말|말일/))) { d = new Date(b.getFullYear(), b.getMonth() + 1, 0); ev = m[0]; }
  else if ((m = t.match(/오늘|금일|당일|바로|즉시|급히|ASAP/i))) { d = b; ev = m[0]; }
  else if (timeM && timeM[5]) { d = b; ev = timeM[0].trim(); }
  if (!d) return { date: null, label: '즉시', evidence: '마감 표현 없음' };
  let label = ymd(d) + '(' + WD[d.getDay()] + ')';
  if (timeM && timeM[5]) {
    let h = +timeM[2];
    if (timeM[1] === '오후' && h < 12) h += 12;
    if (h <= 24) label += ' ' + pad(h) + ':' + pad(timeM[4] ? +timeM[4] : 0);
  }
  return { date: d, label: label, evidence: ev };
}

function fitYear(b, mo, day) {
  let d = new Date(b.getFullYear(), mo - 1, day);
  if (d < addDays(b, -60)) d = new Date(b.getFullYear() + 1, mo - 1, day);
  return d;
}

/** 기록 탭에 완료 기록이 있으면 팀장지시 상태를 맞춤 */
function syncLeadStatus(rows) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.REC);
  if (!sh) return;
  const last = {};
  readTable(sh).rows.forEach(function (r) { if (r['키']) last[r['키']] = r['상태']; });
  rows.forEach(function (r) { if (last[r['키']] && DONE.indexOf(last[r['키']]) >= 0) r['상태'] = last[r['키']]; });
}

// ───────────────────────── 완료 기록 ─────────────────────────
function startRecord() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getActiveSheet();
  const name = sh.getName();
  if (name !== TAB.TASK && name !== TAB.LEAD) { toast('업무목록 또는 팀장지시 탭에서 기록할 줄을 먼저 눌러 주세요.'); return; }
  const row = sh.getActiveRange().getRow();
  if (row < 2) { toast('제목 줄 말고 업무 줄을 눌러 주세요.'); return; }
  const H = name === TAB.TASK ? TASK_H : LEAD_H;
  const v = sh.getRange(row, 1, 1, H.length).getValues()[0];
  const get = function (h) { return v[H.indexOf(h)]; };
  const key = get('키');
  const title = name === TAB.TASK ? get('업무명(C)') : String(get('원문')).replace(/\s+/g, ' ').slice(0, 40);
  const due = name === TAB.TASK ? get('다음 마감') : String(get('마감')).slice(0, 10);
  const rec = ensureSheet(TAB.REC, REC_H);
  const prev = readTable(rec).rows.filter(function (r) { return r['키'] === key; }).pop() || {};
  const out = [stamp(new Date()), key, title, due, '확인 필요',
    prev['① 어떻게 해결'] || '', prev['② 자료 어디 보관'] || '', prev['③ 앞으로'] || '', ''];
  rec.appendRow(out);
  dropdown(rec, REC_H.indexOf('상태') + 1, STATUS);
  ss.setActiveSheet(rec);
  rec.setActiveRange(rec.getRange(rec.getLastRow(), 6));
  toast((prev['키'] ? '지난번 기록을 미리 채웠습니다. ' : '') + '세 칸을 채우고, 증빙이 확인되면 상태를 "증빙 확인 완료"로 바꿔 주세요. 이어지는 일이 없으면 ③에 "이어지는 일 없음".');
}

// ───────────────────────── 알림 ─────────────────────────
function collectItems() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.TASK);
  if (!sh) return [];
  const H = holidays(), done = loadDone(), today = d0(new Date());
  const items = [];
  readTable(sh).rows.forEach(function (r) {
    if (r['알림'] !== 'Y') return;
    const info = taskInfo(r, today, H, done);
    if (!info.section) return;
    items.push({ name: taskName(r), due: info.due, raw: info.raw, section: info.section, level: info.level, reason: info.reason, tags: tagsOf(r, info, today).map(function (t) { return '[' + t + ']'; }).join(' ') });
  });
  return items;
}

function taskName(r) { return String(r['업무명(C)'] || r['기한(B)'] || r['키']).split('\n')[0]; }

function tagsOf(r, info, today) {
  const tags = [];
  if (info.due) { const dn = Math.round((info.due - today) / 864e5); tags.push(dn < 0 ? '마감 ' + (-dn) + '일 지남' : '마감 D-' + dn); }
  if (r['종류'] === '②') tags.push('센터장');
  if (r['기록형'] === '외부') tags.push('외부 기록');
  if (r['종류'] === '②' || r['종류'] === '③' || String(r['세부 단계(D)']).split('\n').filter(String).length >= 4) tags.push('오래 걸림');
  return tags;
}

// ───────────────────────── 현황 보드 (웹 화면) ─────────────────────────
function doGet() {
  // 시작 코드(loader)로 실행 중이면 깃허브에서 받은 화면, 아니면 이 프로젝트의 Board 파일
  const html = typeof boardHtml_ === 'function' ? HtmlService.createHtmlOutput(boardHtml_()) : HtmlService.createHtmlOutputFromFile('Board');
  return html
    .setTitle('알리미 현황')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 시트 메뉴: 현황판 열기 — 시트 안에서 큰 창으로 바로 엶 (웹 주소 문제와 상관없이 PC에서 동작) */
function openBoard() {
  const url = ScriptApp.getService().getUrl();
  if (url) saveBoardUrl_(url);
  const html = (typeof boardHtml_ === 'function' ? HtmlService.createHtmlOutput(boardHtml_()) : HtmlService.createHtmlOutputFromFile('Board'))
    .setWidth(1200).setHeight(820);
  SpreadsheetApp.getUi().showModalDialog(html, '알리미 현황판');
}

/** 현황판 주소를 설정 탭에 적어 둠 (Claude가 링크를 바로 안내할 수 있게) */
function saveBoardUrl_(url) {
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(TAB.SET);
    const names = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(function (r) { return String(r[0]); });
    const i = names.indexOf('현황판 주소');
    if (i < 0) sh.appendRow(['현황판 주소', url, '현황판 열기를 누르면 자동으로 적힘']);
    else if (sh.getRange(i + 1, 2).getValue() !== url) sh.getRange(i + 1, 2).setValue(url);
  } catch (e) {}
}

/** 보드에 보여 줄 데이터. refresh=true면 원본·채팅을 먼저 새로 읽음 */
function getBoardData(refresh) {
  if (refresh) { safe('업무', fetchTasks); safe('채팅', fetchChat); }
  const ss = SpreadsheetApp.getActive();
  const H = holidays(), done = loadDone(), today = d0(new Date());
  const todayS = ymd(today);
  const weekEnd = addDays(today, (7 - today.getDay()) % 7);               // 이번 주 일요일
  const monthEnd = new Date(today.getFullYear(), today.getMonth() + 1, 0);  // 이번 달 말일
  const fmt = function (d) { return (d.getMonth() + 1) + '/' + d.getDate() + '(' + WD[d.getDay()] + ')'; };

  // 업무관리
  const tasks = [], doneTasks = [], routines = [];
  const recs = lastRecords();
  let noDate = 0;
  const tsh = ss.getSheetByName(TAB.TASK);
  (tsh ? readTable(tsh).rows : []).forEach(function (r) {
    if (r['알림'] !== 'Y') return;
    const info = taskInfo(r, today, H, done);
    if (info.routine) {
      const x = info.routine;
      if (x.off && !x.missedPrev) return;
      const rec = x.due ? recs[r['키'] + '|' + ymd(x.due)] : null;
      routines.push({
        kind: 'routine', key: r['키'], name: taskName(r), tab: r['탭'], every: x.kind === 'daily' ? '매일' : '매주',
        due: x.due ? fmt(x.due) : '', done: !!x.done, over: !!x.over, off: !!x.off, time: x.time || '',
        missedPrev: x.missedPrev ? fmt(x.missedPrev) : '',
        problem: rec && !x.done && rec['상태'] === '확인 필요' ? String(rec['① 어떻게 해결'] || '문제 있음') : '',
        steps: String(r['세부 단계(D)'] || '').split('\n').filter(String).slice(0, 6)
      });
      return;
    }
    if (!info.due) { noDate++; return; }
    const dn = Math.round((info.due - today) / 864e5);
    const base = {
      kind: 'task', key: r['키'], name: taskName(r), tab: r['탭'], rule: r['마감규칙'],
      due: fmt(info.due), dueYmd: ymd(info.due), dn: dn,
      shifted: info.raw && ymd(info.raw) !== ymd(info.due) ? fmt(info.raw) : '',
      start: info.start ? fmt(info.start) : '', reason: info.reason || '',
      strong: info.level === 'strong', boss: r['종류'] === '②', ext: r['기록형'] === '외부',
      steps: String(r['세부 단계(D)'] || '').split('\n').filter(String).slice(0, 6)
    };
    if (info.label.indexOf('완료') >= 0) { if (info.due <= monthEnd) doneTasks.push(base); return; }
    let g;
    if (dn < 0) g = 'over';
    else if (dn === 0) g = 'today';
    else if (info.due <= weekEnd) g = 'week';
    else if (info.due <= monthEnd) g = 'month';
    else if (info.start && info.start <= today) g = 'ahead';               // 다음 달 이후 마감이지만 준비 시작됨
    else return;
    base.g = g;
    tasks.push(base);
  });

  // 팀장지시
  const leads = [];
  const lsh = ss.getSheetByName(TAB.LEAD);
  (lsh ? readTable(lsh).rows : []).forEach(function (r) {
    if (r['분류'] === '참고' || r['내 일?'] === '아님' || DONE.indexOf(r['상태']) >= 0) return;
    const got = d0(new Date(String(r['받은 시각']).slice(0, 10) + 'T00:00:00'));
    const age = Math.round((today - got) / 864e5);
    if (r['분류'] === '확인 필요' && r['마감'] === '즉시' && age > 7) return;   // 오래된 안내는 숨김
    const dueS = r['마감'] === '즉시' ? '' : dateKey(String(r['마감']).slice(0, 10));
    let g, due = '기한 없음', dn = null;
    if (/^\d{4}-\d{2}-\d{2}$/.test(dueS)) {
      const d = d0(new Date(dueS + 'T00:00:00'));
      dn = Math.round((d - today) / 864e5); due = fmt(d);
      g = dn < 0 ? 'over' : dn === 0 ? 'today' : d <= weekEnd ? 'week' : d <= monthEnd ? 'month' : 'ahead';
    } else g = 'none';
    leads.push({
      kind: 'lead', key: r['키'], g: g, due: due, dueYmd: dueS, dn: dn, age: age,
      notice: r['분류'] === '확인 필요', asap: r['마감'] === '즉시', got: String(r['받은 시각']), room: r['채팅방'],
      text: String(r['원문']).replace(/\s+/g, ' ').slice(0, 300), status: r['상태'] || '준비 전',
      follow: String(r['후속']).split('\n').filter(String).length
    });
  });

  // 같은 일 (확정 + 추측)
  const links = loadLinks();
  const tByKey = {}, lByKey = {};
  tasks.forEach(function (t) { tByKey[t.key] = t; });
  leads.forEach(function (l) { lByKey[l.key] = l; });
  links.yes.forEach(function (p) {
    if (tByKey[p.t]) tByKey[p.t].link = p.l;
    if (lByKey[p.l]) lByKey[p.l].link = p.t;
  });
  const pairs = guessLinks(tasks, leads.filter(function (l) { return !l.notice; }), links);
  pairs.forEach(function (p) {
    if (!tByKey[p.t].guess) tByKey[p.t].guess = p.l;
    if (!lByKey[p.l].guess) lByKey[p.l].guess = p.t;
  });
  const linked = links.yes.map(function (p) {
    return { t: p.t, l: p.l, tName: p.tName, lText: p.lText, open: !!(tByKey[p.t] || lByKey[p.l]) };
  }).filter(function (p) { return p.open; });

  const imps = loadImportance();
  tasks.forEach(function (t) { classify_(t, imps); });
  leads.forEach(function (l) { classify_(l, imps); });

  return {
    now: stamp(new Date()), today: fmt(today), todayYmd: todayS, version: VERSION,
    test: cfg('시험 모드') !== '꺼짐', url: ss.getUrl(), noDate: noDate,
    tasks: tasks, doneTasks: doneTasks, routines: routines, leads: leads, pairs: pairs, linked: linked
  };
}

// ── 같은 일 찾기 ──
const LINK_H = ['업무 키', '지시 키', '판정', '시각', '업무명', '지시 원문'];
const STOP = ['확인', '작성', '제출', '준비', '관리', '업무', '점검', '기록', '서류', '안내', '자료', '진행', '등록', '처리',
  '보고', '정리', '변경', '공유', '요청', '센터', '이번', '다음', '오늘', '내일', '부탁', '해주세요', '주세요', '까지', '관련', '여부',
  '내용', '사항', '필요', '완료', '대상', '전체', '해당', '매월', '매주', '분기', '반기', '연도'];
const JOSA = /(을|를|이|가|은|는|에서|에게|에|의|도|로|으로|와|과|까지|부터|만|요|입니다|해서|하고)$/;

function wordsOf(s) {
  return String(s || '').replace(/[^0-9A-Za-z가-힣]+/g, ' ').split(' ')
    .map(function (w) { return w.replace(JOSA, ''); })
    .filter(function (w) { return w.length >= 2 && STOP.indexOf(w) < 0 && !/^\d+$/.test(w); });
}

/** 업무명과 지시 원문에 같은 핵심 단어가 있으면 '같은 일?' 후보로 */
function guessLinks(tasks, leads, links) {
  const out = [];
  leads.forEach(function (l) {
    if (l.link) return;
    const lw = wordsOf(l.text);
    let best = null;
    tasks.forEach(function (t) {
      if (t.link || links.no[t.key + '|' + l.key]) return;
      const tw = wordsOf(t.name);
      const words = tw.filter(function (w) { return l.text.indexOf(w) >= 0; })
        .concat(lw.filter(function (x) { return t.name.indexOf(x) >= 0; }))
        .filter(function (w, i, a) { return a.indexOf(w) === i; });
      if (!words.length) return;
      if (!best || words.length > best.words.length) best = { t: t.key, l: l.key, words: words };
    });
    if (best) {
      best.weak = best.words.length < 2;
      const t = tasks.filter(function (x) { return x.key === best.t; })[0];
      best.tName = t.name; best.tDue = t.due; best.lText = l.text; best.lDue = l.due;
      out.push(best);
    }
  });
  return out.sort(function (a, b) { return b.words.length - a.words.length; }).slice(0, 20);
}

function loadLinks() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.LINK);
  const res = { yes: [], no: {} };
  if (!sh) return res;
  const last = {};
  readTable(sh).rows.forEach(function (r) { last[r['업무 키'] + '|' + r['지시 키']] = r; });   // 마지막 판정이 우선
  Object.keys(last).forEach(function (k) {
    const r = last[k];
    if (r['판정'] === '맞음') res.yes.push({ t: r['업무 키'], l: r['지시 키'], tName: r['업무명'], lText: r['지시 원문'] });
    else res.no[k] = true;
  });
  return res;
}

// ── 시급·중요 4칸 분류 ──
const IMP_H = ['항목', '중요', '시각', '이름'];
const IMP_MONEY = /청구|가산|감액|환수|본인부담|인건비|급여정산|4대보험|연말정산|예산|결산|신고|지출|세무|희망이음/;
const IMP_RISK = /평가|법정|의무|공단|시군구|안전|계약|보수교육|위험도|위헙도/;
const IMP_MUST = /필수|반드시|꼭|중요|엄수|누락|미제출|지적/;

/** 내가 직접 정한 중요도 {kind:key: 'Y'|'N'} (마지막 지정이 우선, 빈 값은 자동으로 되돌림) */
function loadImportance() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.IMP), out = {};
  if (!sh) return out;
  readTable(sh).rows.forEach(function (r) { out[r['항목']] = String(r['중요'] || ''); });
  return out;
}

/** 보드 버튼: 중요도 직접 지정. v = 'Y'(중요) | 'N'(덜 중요) | ''(자동으로) */
function setImportance(id, v, name) {
  if (['Y', 'N', ''].indexOf(v) < 0) throw new Error('알 수 없는 값');
  ensureSheet(TAB.IMP, IMP_H).appendRow([id, v, stamp(new Date()), String(name || '').slice(0, 60)]);
  return true;
}

/** 시급: 마감 7일 이내(지난 것 포함), 기한 없는 지시는 '즉시'일 때. 중요: 돈·청구(2점), 평가·법정(1), 외부 기록(1), 센터장 필요(1), 팀장 지시(1), '필수' 같은 말(1) → 2점 이상 */
function classify_(x, imps) {
  const id = x.kind + ':' + x.key;
  let score = 0, why = [];
  if (x.kind === 'lead' && x.notice) { x.imp = false; x.urg = false; x.q = 4; x.impWhy = '공지·확인만'; x.impSet = ''; return; }
  const text = x.kind === 'task' ? x.name + ' ' + (x.steps || []).join(' ') : x.text;
  if (IMP_MONEY.test(text)) { score += 2; why.push('돈·청구 관련'); }
  if (IMP_RISK.test(text)) { score += 1; why.push('평가·법정 관련'); }
  if (x.kind === 'task' && x.ext) { score += 1; why.push('외부 기록'); }
  if (x.kind === 'task' && x.boss) { score += 1; why.push('센터장 필요'); }
  if (x.kind === 'lead') { score += 1; why.push('팀장 지시'); }
  if (x.kind === 'lead' && IMP_MUST.test(text)) { score += 1; why.push('강조하는 말'); }
  x.impSet = imps[id] || '';
  x.imp = x.impSet ? x.impSet === 'Y' : score >= 2;
  x.impWhy = x.impSet ? '내가 직접 정함' : (why.join(' · ') || '해당 없음');
  x.urg = x.dn != null ? x.dn <= 7 : !!x.asap;
  x.q = x.imp && x.urg ? 1 : x.imp ? 2 : x.urg ? 3 : 4;
}

/** 보드 버튼: 같은 일 판정 (맞음 / 아님 / 끊음) */
function judgeLink(taskKey, leadKey, verdict, tName, lText) {
  if (['맞음', '아님', '끊음'].indexOf(verdict) < 0) throw new Error('알 수 없는 판정');
  ensureSheet(TAB.LINK, LINK_H).appendRow([taskKey, leadKey, verdict, stamp(new Date()),
    String(tName || '').slice(0, 60), String(lText || '').slice(0, 60)]);
  log('보드', '같은 일 ' + verdict);
  return true;
}

function linkedOf(key, side) {
  return loadLinks().yes.filter(function (p) { return side === 'task' ? p.t === key : p.l === key; })
    .map(function (p) { return side === 'task' ? p.l : p.t; });
}

/** 보드 버튼: 팀장 지시를 '처리함' 또는 '내 일 아님'으로 표시. 같은 일로 연결된 업무도 같이 완료 */
function markLead(key, action, memo, noChain) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.LEAD);
  if (!sh || sh.getLastRow() < 2) throw new Error('팀장지시 탭이 비어 있습니다.');
  const H = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, H.length).getValues();
  const i = vals.map(function (r) { return r[H.indexOf('키')]; }).indexOf(key);
  if (i < 0) throw new Error('해당 줄을 찾지 못했습니다. 지금 가져오기 후 다시 해 주세요.');
  const row = i + 2, now = stamp(new Date());
  if (action === 'notmine') {
    sh.getRange(row, H.indexOf('내 일?') + 1).setValue('아님');
  } else {
    sh.getRange(row, H.indexOf('상태') + 1).setValue('증빙 확인 완료');
    if (memo) sh.getRange(row, H.indexOf('메모') + 1).setValue(memo);
    ensureSheet(TAB.REC, REC_H).appendRow([now, key, String(vals[i][H.indexOf('원문')]).replace(/\s+/g, ' ').slice(0, 40),
      String(vals[i][H.indexOf('마감')]).slice(0, 10), '증빙 확인 완료', memo || '', '', '', '보드에서 SV 직접 확인 ' + now]);
    if (!noChain) linkedOf(key, 'lead').forEach(function (t) { safe('연결 업무 완료', function () { markTask(t, memo ? memo + ' (연결된 지시와 같이 완료)' : '연결된 지시와 같이 완료', true); }); });
  }
  log('보드', (action === 'notmine' ? '내 일 아님' : '처리함') + ' · ' + String(vals[i][H.indexOf('받은 시각')]));
  return true;
}

/** 보드 버튼: 매일·매주 점검. ok=true면 '이상 없음'(완료), false면 '문제 있음'(메모와 함께, 계속 남음) */
function markRoutine(key, ok, memo) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.TASK);
  const r = sh && readTable(sh).rows.filter(function (x) { return x['키'] === key; })[0];
  if (!r) throw new Error('해당 업무를 찾지 못했습니다. 지금 가져오기 후 다시 해 주세요.');
  const info = taskInfo(r, d0(new Date()), holidays(), loadDone());
  if (!info.routine || !info.due) throw new Error('오늘은 점검하는 날이 아닙니다.');
  const now = stamp(new Date());
  ensureSheet(TAB.REC, REC_H).appendRow([now, key, taskName(r), ymd(info.due), ok ? '증빙 확인 완료' : '확인 필요',
    ok ? (memo || '이상 없음') : (memo || '문제 있음'), '', '', '보드에서 SV 직접 확인 ' + now]);
  log('보드', (ok ? '이상 없음' : '문제 있음') + ' · ' + taskName(r));
  return true;
}

/** 현황판에서 이름으로 기능 부르기 (시작 코드 없이 쓸 때) */
function call(name, args) {
  const g = typeof globalThis !== 'undefined' ? globalThis : this;
  if (typeof g[name] !== 'function') throw new Error('없는 기능입니다: ' + name);
  return g[name].apply(null, args || []);
}

/** 기록 탭에서 키|마감일별 마지막 기록 */
function lastRecords() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.REC);
  const out = {};
  if (sh) readTable(sh).rows.forEach(function (r) { out[r['키'] + '|' + dateKey(r['마감일'])] = r; });
  return out;
}

/** 보드 버튼: 업무를 이번 주기 완료로 기록. 같은 일로 연결된 지시도 같이 처리함 */
function markTask(key, memo, noChain) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.TASK);
  if (!sh) throw new Error('업무목록 탭이 없습니다.');
  const r = readTable(sh).rows.filter(function (x) { return x['키'] === key; })[0];
  if (!r) throw new Error('해당 업무를 찾지 못했습니다. 지금 가져오기 후 다시 해 주세요.');
  const info = taskInfo(r, d0(new Date()), holidays(), loadDone());
  if (!info.due) throw new Error('이 업무는 마감일이 없어 완료로 기록할 수 없습니다.');
  const now = stamp(new Date());
  ensureSheet(TAB.REC, REC_H).appendRow([now, key, taskName(r), ymd(info.due), '증빙 확인 완료', memo || '', '', '', '보드에서 SV 직접 확인 ' + now]);
  if (!noChain) linkedOf(key, 'task').forEach(function (l) { safe('연결 지시 처리', function () { markLead(l, 'done', memo ? memo + ' (연결된 업무와 같이 완료)' : '연결된 업무와 같이 완료', true); }); });
  log('보드', '업무 완료 · ' + taskName(r));
  return true;
}

function leadItems() {
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.LEAD);
  if (!sh) return [];
  const today = ymd(new Date());
  return readTable(sh).rows.filter(function (r) {
    return r['분류'] !== '참고' && r['내 일?'] !== '아님' && DONE.indexOf(r['상태']) < 0;
  }).map(function (r) {
    const due = String(r['마감']).slice(0, 10);
    const over = r['마감'] !== '즉시' && due && due < today;
    return { when: r['받은 시각'], room: r['채팅방'], cls: r['분류'], due: r['마감'], todayDue: due === today, over: over, receivedToday: String(r['받은 시각']).slice(0, 10) === today };
  });
}

function lineOf(x) {
  const shift = x.raw && x.due && ymd(x.raw) !== ymd(x.due) ? ' (원래 ' + ymd(x.raw) + ', 휴일이라 앞당김)' : '';
  return '· ' + x.name + ' ' + x.tags + '\n   → ' + (x.reason || '') + (x.due ? ' / 마감 ' + ymd(x.due) + '(' + WD[x.due.getDay()] + ')' + shift : '');
}

function leadLine(l) {
  return '· ' + l.when + ' · ' + l.room + ' · ' + l.cls + ' · 마감 ' + l.due + (l.over ? ' ⚠ 지남' : '');
}

function morningDigest() {
  const p = PropertiesService.getScriptProperties();
  if (Date.now() - Number(p.getProperty('lastTaskFetch') || 0) > 30 * 60 * 1000) safe('업무', fetchTasks);
  safe('채팅', fetchChat);
  const items = collectItems();
  const leads = leadItems();
  const order = ['오늘 마감', '오늘 시작', '진행 중', '놓침'];
  const title = { '오늘 마감': '■ 오늘 마감', '오늘 시작': '■ 오늘 시작 (움직이기 시작하는 날)', '진행 중': '■ 진행 중', '놓침': '■ 놓친 것 (마감 지남)' };
  const parts = [];
  if (leads.length) parts.push('■ 팀장 지시 (처리 안 함 ' + leads.length + '건)\n' + leads.sort(function (a, b) { return (b.over - a.over) || (b.todayDue - a.todayDue); }).map(leadLine).join('\n'));
  const rt = routineItems();
  const missed = rt.filter(function (x) { return x.r.missedPrev; });
  if (missed.length) parts.push('■ 어제 미확인 (매일 점검)\n' + missed.map(function (x) { return '· ' + x.name + ' (' + ymd(x.r.missedPrev) + ')'; }).join('\n'));
  if (new Date().getDay() === 1) {
    const wk = rt.filter(function (x) { return x.r.kind === 'weekly' && !x.r.done; });
    if (wk.length) parts.push('■ 이번 주 점검 (매주)\n' + wk.map(function (x) { return '· ' + x.name + ' → ' + ymd(x.r.due) + '(' + WD[x.r.due.getDay()] + ')까지'; }).join('\n'));
  }
  order.forEach(function (s) {
    const xs = items.filter(function (x) { return x.section === s; });
    if (xs.length) parts.push(title[s] + '\n' + xs.map(lineOf).join('\n'));
  });
  const today = new Date();
  send('아침 요약', '[알리미] ' + ymd(today) + '(' + WD[today.getDay()] + ') 아침 요약 · 할 일 ' + (items.length + leads.length) + '건',
    parts.length ? parts.join('\n\n') : '오늘 알릴 월간 이상 업무와 팀장 지시가 없습니다.');
}

function strongCheck() {
  const now = new Date();
  const hm = now.getHours() * 60 + now.getMinutes();
  if (hm >= 7 * 60 + 30 && hm < 8 * 60 + 40) return;           // 출근 운전 시간
  safe('채팅', fetchChat);
  const items = collectItems().filter(function (x) { return x.level === 'strong'; });
  const leads = leadItems().filter(function (l) { return l.over; });
  if (!items.length && !leads.length) return;
  const p = PropertiesService.getScriptProperties();
  const gap = Math.max(1, num(cfg('강한 알람 간격(시간)'), 1)) * 3600 * 1000 - 5 * 60 * 1000;
  if (now - Number(p.getProperty('lastStrong') || 0) < gap) return;
  const body = [];
  if (items.length) body.push('■ 업무\n' + items.map(lineOf).join('\n'));
  if (leads.length) body.push('■ 팀장 지시 (마감 지남)\n' + leads.map(leadLine).join('\n'));
  body.push('증빙을 확인하고 기록 탭 상태를 "증빙 확인 완료"로 바꾸면 이 알람이 멈춥니다.');
  send('강한 알람', '[알리미·강] 지금 처리 ' + (items.length + leads.length) + '건', body.join('\n\n'));
  p.setProperty('lastStrong', String(now.getTime()));
}

function eveningCheck() {
  safe('채팅', fetchChat);
  const today = new Date();
  const items = collectItems();
  const leads = leadItems();
  const parts = [];
  const dueToday = items.filter(function (x) { return x.section === '오늘 마감'; });
  if (dueToday.length) parts.push('■ 오늘 마감인데 기록 없음\n' + dueToday.map(lineOf).join('\n'));
  const rt = routineItems();
  const daily = rt.filter(function (x) { return x.r.kind === 'daily' && !x.r.off && !x.r.done; });
  if (daily.length) parts.push('■ 오늘 매일 점검 안 한 것\n' + daily.map(function (x) { return '· ' + x.name; }).join('\n'));
  if (today.getDay() === 5) {
    const wk = rt.filter(function (x) { return x.r.kind === 'weekly' && !x.r.done; });
    if (wk.length) parts.push('■ 이번 주 점검 남은 것 (매주)\n' + wk.map(function (x) { return '· ' + x.name; }).join('\n'));
  }
  const recv = leads.filter(function (l) { return l.receivedToday; });
  parts.push('■ 오늘 받은 팀장 지시 중 처리 안 함: ' + recv.length + '건' + (recv.length ? '\n' + recv.map(leadLine).join('\n') : ''));
  if (today.getDay() === 5) {
    const missed = items.filter(function (x) { return x.section === '놓침'; });
    if (missed.length) parts.push('■ 금요일 정리: 마감 지난 것\n' + missed.map(lineOf).join('\n'));
  }
  send('17시 알림', '[알리미] 퇴근 1시간 전 확인', parts.join('\n\n'));
}

function send(kind, subject, body) {
  const to = cfg('알림 받을 메일') || myEmail();
  const url = SpreadsheetApp.getActive().getUrl();
  const full = body + '\n\n— 중계 시트에서 보기: ' + url + '\n(' + VERSION + ')';
  if (cfg('시험 모드') !== '꺼짐') {
    ensureSheet(TAB.TEST, TEST_H).appendRow([stamp(new Date()), kind, to, subject, full]);
    log('시험 모드', kind + ' → 시험결과 탭');
    return;
  }
  MailApp.sendEmail(to, subject, full);
  log('메일 발송', kind);
}

// ───────────────────────── 예약 실행 ─────────────────────────
function installTriggers() {
  removeTriggers(true);
  const t = function (fn) { return ScriptApp.newTrigger(fn).timeBased(); };
  t('fetchTasks').atHour(8).nearMinute(20).everyDays(1).create();
  t('fetchTasks').atHour(12).nearMinute(30).everyDays(1).create();
  t('fetchTasks').atHour(16).nearMinute(30).everyDays(1).create();
  t('morningDigest').atHour(8).nearMinute(40).everyDays(1).create();
  t('eveningCheck').atHour(17).nearMinute(0).everyDays(1).create();
  t('strongCheck').everyHours(1).create();
  t('fetchChat').everyMinutes(30).create();
  log('예약 실행', '켬');
  toast('예약 실행을 켰습니다. 구글 예약은 정한 시각 앞뒤 15분 안에 돌아갑니다.');
}

function removeTriggers(quiet) {
  ScriptApp.getProjectTriggers().forEach(function (tr) { ScriptApp.deleteTrigger(tr); });
  if (quiet !== true) { log('예약 실행', '끔'); toast('예약 실행을 껐습니다.'); }
}

// ───────────────────────── 휴일 ─────────────────────────
let HOL_CACHE = null;
function holidays() {
  if (HOL_CACHE) return HOL_CACHE;
  const H = {};
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(TAB.HOL);
  const year = new Date().getFullYear();
  const stale = !sh || sh.getLastRow() < 2 || String(sh.getRange('D1').getValue()) !== String(year);
  if (stale) {
    try {
      const res = Calendar.Events.list(HOLIDAY_CAL, {
        timeMin: new Date(year, 0, 1).toISOString(), timeMax: new Date(year + 2, 0, 1).toISOString(),
        singleEvents: true, maxResults: 250
      });
      const rows = (res.items || []).filter(function (e) {
        return e.start && e.start.date && (!e.description || /공휴일|Public holiday/i.test(e.description));
      }).map(function (e) { return [e.start.date, e.summary || '']; });
      sh = resetSheet(TAB.HOL);
      sh.getRange(1, 1, 1, 4).setValues([['날짜', '이름', '불러온 해', year]]);
      if (rows.length) sh.getRange(2, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
      log('휴일', rows.length + '일 불러옴');
    } catch (e) { log('휴일 불러오기 실패', e.message + ' → 주말만 휴일로 계산'); }
  }
  if (sh && sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().forEach(function (r) { if (r[0]) H[dateKey(r[0])] = 1; });
  splitList(cfg('추가 휴일')).forEach(function (d) { H[dateKey(d)] = 1; });
  HOL_CACHE = H;
  return H;
}

// ───────────────────────── 날짜 도구 ─────────────────────────
function d0(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function pad(n) { return (n < 10 ? '0' : '') + n; }
function ymd(d) { return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
function addDays(d, n) { const x = d0(d); x.setDate(x.getDate() + n); return x; }
function isBiz(d, H) { const w = d.getDay(); return w !== 0 && w !== 6 && !H[ymd(d)]; }
function prevBiz(d, H) { let x = d0(d); while (!isBiz(x, H)) x = addDays(x, -1); return x; }
function addBiz(d, n, H) {
  let x = d0(d); const s = n < 0 ? -1 : 1; let k = Math.abs(n);
  while (k > 0) { x = addDays(x, s); if (isBiz(x, H)) k--; }
  return x;
}
/** d 다음(같은 날 제외) 요일 wd */
function nextWeekday(d, wd) { let x = addDays(d, 1); while (x.getDay() !== wd) x = addDays(x, 1); return x; }
function dateKey(v) {
  if (v instanceof Date) return ymd(v);
  const m = String(v || '').match(/(\d{4})\D(\d{1,2})\D(\d{1,2})/);
  return m ? m[1] + '-' + pad(+m[2]) + '-' + pad(+m[3]) : String(v || '');
}
function stamp(d) { return ymd(d) + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()); }
function kst(iso) { return iso ? stamp(new Date(iso)) : ''; }

// ───────────────────────── 시트 도구 ─────────────────────────
function cfg(label) {
  if (!cfg.map) {
    cfg.map = {};
    const sh = SpreadsheetApp.getActive().getSheetByName(TAB.SET);
    if (sh && sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(function (r) { cfg.map[r[0]] = String(r[1]).trim(); });
  }
  return cfg.map[label] || '';
}
function num(v, def) { const n = Number(v); return isFinite(n) && v !== '' ? n : def; }
function splitList(s) { return String(s || '').split(',').map(function (x) { return x.trim(); }).filter(String); }
function userId(s) { s = String(s).trim(); return /^users\//.test(s) ? s : 'users/' + s; }
function cell(v) { return String(v == null ? '' : v).trim(); }
function quoteTab(t) { return "'" + t.replace(/'/g, "''") + "'"; }

function sourceId() {
  const m = cfg('원본 시트 주소').match(/\/d\/([a-zA-Z0-9-_]+)/);
  if (!m) throw new Error('설정 탭 "원본 시트 주소"에 업무관리 시트 주소를 넣어 주세요.');
  return m[1];
}
function listTabs(id) {
  return Sheets.Spreadsheets.get(id, { fields: 'sheets.properties.title' }).sheets.map(function (s) { return s.properties.title; });
}
function listSpaces() {
  let out = [], token;
  do {
    const r = Chat.Spaces.list({ pageSize: 100, pageToken: token });
    out = out.concat(r.spaces || []);
    token = r.nextPageToken;
  } while (token && out.length < 500);
  return out;
}
function spaceLabel(s) { return s.displayName || (s.spaceType === 'DIRECT_MESSAGE' ? '1:1 대화' : '그룹 대화'); }

function ensureSheet(name, header) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (header) { sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#eef2f7'); sh.setFrozenRows(1); }
  }
  return sh;
}
function resetSheet(name) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  return sh;
}
function readTable(sh) {
  const n = sh.getLastRow(), c = sh.getLastColumn();
  if (n < 1 || c < 1) return { header: [], rows: [] };
  const v = sh.getRange(1, 1, n, c).getValues();
  const h = v[0].map(String);
  return {
    header: h,
    rows: v.slice(1).filter(function (r) { return r.some(function (x) { return x !== ''; }); }).map(function (r) {
      const o = {}; h.forEach(function (k, i) { o[k] = r[i] instanceof Date ? stamp(r[i]) : r[i]; }); return o;
    })
  };
}
function writeTable(sh, header, rows) {
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, header.length).clearContent();
  if (!rows.length) return;
  sh.getRange(2, 1, rows.length, header.length).setValues(rows.map(function (r) { return header.map(function (h) { return r[h] === undefined ? '' : r[h]; }); }));
}
function dropdown(sh, col, list) {
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(true).build();
  sh.getRange(2, col, 999, 1).setDataValidation(rule);
}
function log(what, msg) {
  const sh = ensureSheet(TAB.LOG, ['시각', '작업', '내용']);
  sh.appendRow([stamp(new Date()), what, msg]);
  if (sh.getLastRow() > 600) sh.deleteRows(2, 100);
}
function safe(name, fn) { try { fn(); } catch (e) { log(name + ' 실패', e.message); } }
function toast(msg) { try { SpreadsheetApp.getActive().toast(msg, '알리미', 8); } catch (e) { /* 예약 실행 중에는 표시 안 함 */ } }
function myEmail() { try { return Session.getEffectiveUser().getEmail(); } catch (e) { return ''; } }
