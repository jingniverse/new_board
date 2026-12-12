/**
 * 알리미 시작 코드 — 한 번만 붙여넣으면 됩니다. 앞으로 다시 붙여넣을 필요 없습니다.
 *
 * 실제 코드는 깃허브 저장소(jingniverse/new_board)의 stage1/Code.gs, stage1/Board.html 입니다.
 * 설정 탭 '코드 버전' 칸에 적힌 버전(커밋 번호)만 읽어서 실행합니다.
 * → 저장소에 누가 무엇을 올려도, '코드 버전' 칸을 바꾸기 전에는 실행되지 않습니다.
 * 읽어 온 코드는 이 스크립트 안(스크립트 속성)에 보관해서, 같은 버전은 다시 받지 않습니다.
 * 회사 데이터는 밖으로 보내지 않습니다. (깃허브에서 코드를 '받기'만 함)
 */
const REPO_RAW_ = 'https://raw.githubusercontent.com/jingniverse/new_board/';
const CHUNK_ = 2500;
let CORE_ = null;

function codeVersion_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('설정');
  if (!sh || sh.getLastRow() < 2) throw new Error("설정 탭이 없습니다.");
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues();
  for (let i = 0; i < rows.length; i++) if (rows[i][0] === '코드 버전') {
    const v = String(rows[i][1]).trim();
    if (!/^[0-9a-f]{40}$/.test(v)) throw new Error("설정 탭 '코드 버전' 값이 올바르지 않습니다.");
    return v;
  }
  throw new Error("설정 탭에 '코드 버전' 줄이 없습니다.");
}

/** 지정한 버전의 파일을 보관함에서 꺼내거나, 없으면 깃허브에서 받아 보관 */
function source_(path) {
  const sha = codeVersion_();
  const props = PropertiesService.getScriptProperties();
  const all = props.getProperties();
  const k = 'src|' + path + '|';
  if (all[k + 'sha'] === sha) {
    let s = '';
    for (let i = 0; i < +all[k + 'n']; i++) s += all[k + i] || '';
    if (s.length === +all[k + 'len']) return s;
  }
  const res = UrlFetchApp.fetch(REPO_RAW_ + sha + '/' + path, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('코드를 받지 못했습니다 (' + res.getResponseCode() + '): ' + path);
  const s = res.getContentText('UTF-8');
  const put = {}, n = Math.ceil(s.length / CHUNK_);
  Object.keys(all).forEach(function (x) { if (x.indexOf(k) === 0) props.deleteProperty(x); });
  for (let i = 0; i < n; i++) put[k + i] = s.slice(i * CHUNK_, (i + 1) * CHUNK_);
  put[k + 'n'] = String(n); put[k + 'len'] = String(s.length); put[k + 'sha'] = sha;
  props.setProperties(put);
  return s;
}

function core_() {
  if (CORE_) return CORE_;
  const src = source_('stage1/Code.gs');
  const names = [];
  src.replace(/^function\s+([A-Za-z_$][\w$]*)\s*\(/gm, function (_, n) { names.push(n); });
  CORE_ = new Function(src + '\n;return {' + names.map(function (n) { return n + ':' + n; }).join(',') + '};')();
  return CORE_;
}
function run_(name, args) {
  const f = core_()[name];
  if (typeof f !== 'function') throw new Error('없는 기능입니다: ' + name);
  return f.apply(null, args || []);
}

/** 현황판 화면 (Code.gs의 doGet이 이걸 씀) */
function boardHtml_() { return source_('stage1/Board.html'); }

// ── 시트 메뉴 ──
function onOpen(e) {
  try { run_('onOpen', [e]); }
  catch (err) {
    SpreadsheetApp.getUi().createMenu('알리미').addItem('알리미 메뉴 불러오기', 'onOpen').addToUi();
    console.error(err);
  }
}

// ── 웹 화면 · 현황판 버튼 ──
function doGet(e) { return run_('doGet', [e]); }
function call(name, args) { return run_(name, args); }

// ── 메뉴 · 예약 실행에서 부르는 이름들 ──
function openBoard() { return run_('openBoard'); }
function setup() { return run_('setup'); }
function probeStructure() { return run_('probeStructure'); }
function listRecentSenders() { return run_('listRecentSenders'); }
function fetchNow() { return run_('fetchNow'); }
function fetchTasks() { return run_('fetchTasks'); }
function fetchChat() { return run_('fetchChat'); }
function startRecord() { return run_('startRecord'); }
function resetChatRead() { return run_('resetChatRead'); }
function morningDigest() { return run_('morningDigest'); }
function strongCheck() { return run_('strongCheck'); }
function eveningCheck() { return run_('eveningCheck'); }
function installTriggers() { return run_('installTriggers'); }
function removeTriggers() { return run_('removeTriggers', arguments); }
function getBoardData(r) { return run_('getBoardData', [r]); }
function markLead(k, a, m) { return run_('markLead', [k, a, m]); }
function markTask(k, m) { return run_('markTask', [k, m]); }
function judgeLink(t, l, v, a, b) { return run_('judgeLink', [t, l, v, a, b]); }
