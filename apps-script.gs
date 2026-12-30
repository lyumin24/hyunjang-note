/** @OnlyCurrentDoc */
// ============================================================
//  현장노트 동기화 서버 (구글 시트 Apps Script)
//  1) 아래 PASSWORD를 원하는 팀 비밀번호로 바꾸고 저장하세요.
//  2) 배포 → 새 배포 → 웹 앱 (실행: 나 / 액세스: 모든 사용자)
//  3) 나온 웹 앱 URL을 현장노트 ⚙️ 설정 → 같이 보기에 붙여넣으세요.
//  ※ 시트의 내용은 보기용이에요. 고칠 때는 현장노트 앱에서 고쳐주세요.
// ============================================================
const PASSWORD = '여기에-팀-비밀번호';

const KINDS = {
  logs:  { name: '일지',     cols: ['학교', '날짜', '행사', '장소', '상황', '조치', '결과', '처리', '비고'],
           pick: function (d) { return [d.school, d.date, d.event, d.place, d.situation, d.action, d.result, d.status, d.tip]; } },
  works: { name: '업무정리', cols: ['제목', '학교', '분류', '내용'],
           pick: function (d) { return [d.title, d.school, d.category, d.content]; } },
  sols:  { name: '해결방법', cols: ['제목', '단계', '팁', '상태'],
           pick: function (d) { return [d.title, (d.steps || []).join('\n'), d.tip, d.status]; } }
};
// 앞 6칸은 앱이 쓰는 칸(숨김, 작성자만 보임), 그 뒤는 사람이 보기 좋은 칸
const SYS = ['id', 'updatedAt', 'serverTime', 'deleted', '작성자', 'data'];

function doGet() {
  return out({ ok: true, msg: '현장노트 동기화 서버가 작동 중이에요.' });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: 'bad_request' }); }
  if (String(req.pw) !== PASSWORD) return out({ ok: false, error: 'password' });
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    if (req.action === 'push' && Array.isArray(req.records)) pushRecords(req.records);
    var now = Date.now();
    return out({ ok: true, now: now, records: pullRecords(Number(req.since) || 0) });
  } finally {
    lock.releaseLock();
  }
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheetFor(kind) {
  var k = KINDS[kind];
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(k.name);
  if (!sh) {
    sh = ss.insertSheet(k.name);
    var head = SYS.concat(['작성일', '수정일']).concat(k.cols);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#eeeeee');
    sh.setFrozenRows(1);
    sh.hideColumns(1, 4);   // id, updatedAt, serverTime, deleted
    sh.hideColumns(6, 1);   // data
  }
  return sh;
}

// 수식으로 해석되지 않게 (=LEN(...) 같은 글자를 그대로 보관)
function plain(v) {
  if (v === null || v === undefined) return '';
  var s = String(v);
  return /^[=+@]/.test(s) ? "'" + s : s;
}

function fmt(t) {
  if (!t) return '';
  return Utilities.formatDate(new Date(Number(t)), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
}

function pushRecords(records) {
  var byKind = {};
  records.forEach(function (r) {
    if (r && KINDS[r.kind] && r.id) (byKind[r.kind] = byKind[r.kind] || []).push(r);
  });
  Object.keys(byKind).forEach(function (kind) {
    var sh = sheetFor(kind);
    var k = KINDS[kind];
    var last = sh.getLastRow();
    var index = {};
    if (last > 1) {
      sh.getRange(2, 1, last - 1, 2).getValues().forEach(function (row, i) {
        index[String(row[0])] = { row: i + 2, updatedAt: Number(row[1]) || 0 };
      });
    }
    var now = Date.now();
    byKind[kind].forEach(function (r) {
      var ex = index[r.id];
      var upd = Number(r.updatedAt) || now;
      if (ex && upd < ex.updatedAt) return;            // 시트에 더 최신 내용이 있으면 무시
      var d = r.data || {};
      var readable = r.deleted
        ? k.cols.map(function (_, i) { return i === 0 ? '(삭제됨)' : ''; })
        : k.pick(d).map(plain);
      var values = [String(r.id), upd, now, !!r.deleted, plain(r.author || d.author || ''),
                    r.deleted ? '' : JSON.stringify(d), fmt(d.createdAt), fmt(upd)].concat(readable);
      if (ex) {
        sh.getRange(ex.row, 1, 1, values.length).setValues([values]);
        ex.updatedAt = upd;
      } else {
        sh.appendRow(values);
        index[r.id] = { row: sh.getLastRow(), updatedAt: upd };
      }
    });
  });
}

function pullRecords(since) {
  var res = [];
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(KINDS).forEach(function (kind) {
    var sh = ss.getSheetByName(KINDS[kind].name);
    if (!sh || sh.getLastRow() < 2) return;
    sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(function (row) {
      if (Number(row[2]) <= since) return;
      var data = null;
      try { data = row[5] ? JSON.parse(row[5]) : null; } catch (e) { data = null; }
      res.push({ kind: kind, id: String(row[0]), updatedAt: Number(row[1]) || 0,
                 deleted: row[3] === true || String(row[3]).toUpperCase() === 'TRUE',
                 author: String(row[4] || ''), data: data });
    });
  });
  return res;
}
