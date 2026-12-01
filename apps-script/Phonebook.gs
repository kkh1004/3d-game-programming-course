/**
 * 교내 전화번호부(index6.html) 데이터 백엔드.
 *
 * ⚠️ Code.gs(프로젝트팀 관리), Timetable.gs(시간표)와는 완전히 별개의
 *    Apps Script 프로젝트로 배포한다. 합치지 말 것.
 *
 * 배포 방법
 *  1. https://script.google.com 에서 "새 프로젝트"를 만들고 이 파일 내용을 붙여넣는다.
 *  2. 배포 > 새 배포 > 유형: 웹 앱
 *       - 실행 사용자: 나
 *       - 액세스 권한: 모든 사용자
 *  3. 처음 배포할 때 Google 계정 권한 승인 (교수 계정 1회)
 *  4. 발급된 웹앱 URL(.../exec)을 index6.html 의 API_URL 에 넣는다.
 *  5. index6.html 을 처음 열면 "처음 설정" 화면에서 열람 비밀번호와 편집
 *     비밀번호를 정한다. 그다음 설정 > "엑셀로 전체 불러오기"로 명단을 올린다.
 *
 * 코드를 고친 뒤에는 "배포 관리 > 편집 > 버전: 새 버전"으로 다시 배포해야
 * 바뀐 내용이 반영된다. (URL은 그대로 유지된다)
 *
 * 데이터
 *   스크립트가 자동으로 만든 구글 시트 "교내 전화번호부 데이터"에 저장한다.
 *     groups  시트: id | type | category | name | fax       (행 순서 = 화면 순서)
 *     members 시트: id | groupId | name | position | ext | duty
 *   시트를 직접 열어 고쳐도 된다. (첫 행은 머리글)
 *
 * 비밀번호
 *   열람/편집 비밀번호는 평문으로 저장하지 않는다. 스크립트 속성에
 *   salt + SHA-256 해시로만 저장하므로 시트나 코드를 봐도 알 수 없다.
 *   이 파일에는 기본 비밀번호가 없다 — 저장소가 공개 상태이기 때문이다.
 *
 * ⚠️ 공개 범위
 *   전화번호 데이터는 열람 또는 편집 비밀번호를 낸 요청에만 내려준다.
 *   데이터는 이 시트에만 있고 GitHub 저장소에는 올리지 않는다.
 */

var GROUP_SHEET = 'groups';
var MEMBER_SHEET = 'members';
var GROUP_HEAD = ['id', 'type', 'category', 'name', 'fax'];
var MEMBER_HEAD = ['id', 'groupId', 'name', 'position', 'ext', 'duty'];
var TYPES = ['dept', 'major'];          // dept = 행정부서, major = 학과
var PROP_SHEET_ID = 'phonebookSheetId';
var PROP_VIEW = 'phonebookViewAuth';
var PROP_EDIT = 'phonebookEditAuth';
var MIN_PASSWORD = 4;

/* ============================================================
 * 시트 읽기·쓰기
 * ============================================================ */
function getSpreadsheet() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(PROP_SHEET_ID);
  if (id) return SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.create('교내 전화번호부 데이터');
  props.setProperty(PROP_SHEET_ID, ss.getId());
  return ss;
}

function getTable(ss, name, head) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function readRows(sh, width) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  // 전부 글자로 읽는다 — 내선 "0764" 의 앞자리 0이 사라지지 않게
  return sh.getRange(2, 1, last - 1, width).getDisplayValues();
}

function writeRows(sh, head, rows) {
  sh.clearContents();
  sh.getRange(1, 1, 1, head.length).setValues([head]);
  if (rows.length) {
    var range = sh.getRange(2, 1, rows.length, head.length);
    range.setNumberFormat('@');   // 글자 서식 — 앞자리 0 보존
    range.setValues(rows);
  }
}

function readData() {
  var ss = getSpreadsheet();
  var gs = getTable(ss, GROUP_SHEET, GROUP_HEAD);
  var ms = getTable(ss, MEMBER_SHEET, MEMBER_HEAD);
  var groups = [];
  var byId = {};
  readRows(gs, GROUP_HEAD.length).forEach(function (r) {
    if (!r[0]) return;
    var g = { id: r[0], type: TYPES.indexOf(r[1]) !== -1 ? r[1] : 'dept',
              category: r[2], name: r[3], fax: r[4], members: [] };
    groups.push(g);
    byId[g.id] = g;
  });
  readRows(ms, MEMBER_HEAD.length).forEach(function (r) {
    if (!r[0] || !byId[r[1]]) return;
    byId[r[1]].members.push({ id: r[0], name: r[2], position: r[3], ext: r[4], duty: r[5] });
  });
  return { groups: groups };
}

function writeData(data) {
  var ss = getSpreadsheet();
  var gRows = [];
  var mRows = [];
  data.groups.forEach(function (g) {
    gRows.push([g.id, g.type, g.category || '', g.name || '', g.fax || '']);
    (g.members || []).forEach(function (m) {
      mRows.push([m.id, g.id, m.name || '', m.position || '', m.ext || '', m.duty || '']);
    });
  });
  writeRows(getTable(ss, GROUP_SHEET, GROUP_HEAD), GROUP_HEAD, gRows);
  writeRows(getTable(ss, MEMBER_SHEET, MEMBER_HEAD), MEMBER_HEAD, mRows);
}

/* ============================================================
 * 비밀번호 — salt + SHA-256 해시로만 저장
 * ============================================================ */
function hashPassword(password, salt) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, salt + '|' + String(password), Utilities.Charset.UTF_8);
  var hex = '';
  for (var i = 0; i < bytes.length; i++) {
    var b = bytes[i] < 0 ? bytes[i] + 256 : bytes[i];
    hex += (b < 16 ? '0' : '') + b.toString(16);
  }
  return hex;
}

function setPassword(key, password) {
  var salt = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty(key,
    JSON.stringify({ salt: salt, hash: hashPassword(password, salt) }));
}

function checkPassword(key, password) {
  if (!password) return false;
  var raw = PropertiesService.getScriptProperties().getProperty(key);
  if (!raw) return false;
  var rec = JSON.parse(raw);
  return hashPassword(password, rec.salt) === rec.hash;
}

function isInitialized() {
  var props = PropertiesService.getScriptProperties();
  return !!(props.getProperty(PROP_VIEW) && props.getProperty(PROP_EDIT));
}

/* 비밀번호를 하나씩 맞춰 보는 시도를 느리게 만든다 */
function slowFail(error) {
  Utilities.sleep(800);
  return { ok: false, error: error };
}

/* ============================================================
 * 입력값 정리 — 길이를 제한하고 앞뒤 공백을 없앤다
 * ============================================================ */
function clean(v, max) {
  return String(v == null ? '' : v).replace(/ /g, ' ').trim().slice(0, max);
}

function newId(prefix) {
  return prefix + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
}

function cleanMember(m) {
  return {
    id: clean(m.id, 40),
    name: clean(m.name, 30),
    position: clean(m.position, 40),
    ext: clean(m.ext, 30),
    duty: clean(m.duty, 120)
  };
}

function cleanGroup(g) {
  return {
    id: clean(g.id, 40),
    type: TYPES.indexOf(g.type) !== -1 ? g.type : 'dept',
    category: clean(g.category, 40),
    name: clean(g.name, 60),
    fax: clean(g.fax, 30)
  };
}

function findGroup(data, id) {
  for (var i = 0; i < data.groups.length; i++) {
    if (data.groups[i].id === id) return data.groups[i];
  }
  return null;
}

/* ============================================================
 * 요청 처리 — 모든 요청은 POST(JSON). 비밀번호를 URL에 싣지 않는다.
 * ============================================================ */
function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  // 데이터는 내려주지 않는다. 서버가 살아 있는지와 초기 설정 여부만 알려준다.
  return jsonOut({ ok: true, initialized: isInitialized() });
}

function doPost(e) {
  var req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonOut({ ok: false, error: 'bad request' });
  }
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
  } catch (err) {
    return jsonOut({ ok: false, error: 'busy' });
  }
  try {
    return jsonOut(handle(req.action, req.payload || {}, req.viewPassword, req.editPassword));
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function handle(action, p, viewPw, editPw) {
  if (action === 'status') return { ok: true, initialized: isInitialized() };

  // 처음 한 번 — 아직 비밀번호가 없을 때만 정할 수 있다
  if (action === 'setup') {
    if (isInitialized()) return { ok: false, error: 'already initialized' };
    var v = String(p.viewPassword || '');
    var ed = String(p.editPassword || '');
    if (v.length < MIN_PASSWORD || ed.length < MIN_PASSWORD) return { ok: false, error: 'password too short' };
    if (v === ed) return { ok: false, error: 'passwords must differ' };
    setPassword(PROP_VIEW, v);
    setPassword(PROP_EDIT, ed);
    return { ok: true, data: readData() };
  }

  if (!isInitialized()) return { ok: false, error: 'not initialized' };

  var canEdit = checkPassword(PROP_EDIT, editPw);
  var canView = canEdit || checkPassword(PROP_VIEW, viewPw);

  if (action === 'getData') {
    if (!canView) return slowFail('wrong view password');
    return { ok: true, data: readData() };
  }

  if (action === 'verifyEdit') {
    if (!canEdit) return slowFail('wrong edit password');
    return { ok: true };
  }

  // 여기부터는 모두 편집 비밀번호가 필요하다
  if (!canEdit) return slowFail('wrong edit password');

  var data = readData();
  var g, m, i;

  switch (action) {
    case 'saveGroup': {
      var ng = cleanGroup(p.group || {});
      if (!ng.name) return { ok: false, error: 'empty name' };
      g = ng.id ? findGroup(data, ng.id) : null;
      if (ng.id && !g) return { ok: false, error: 'group not found' };
      if (g) {
        g.type = ng.type; g.category = ng.category; g.name = ng.name; g.fax = ng.fax;
      } else {
        ng.id = newId('g');
        ng.members = [];
        data.groups.push(ng);
      }
      break;
    }

    case 'deleteGroup':
      g = findGroup(data, String(p.id || ''));
      if (!g) return { ok: false, error: 'group not found' };
      data.groups = data.groups.filter(function (x) { return x !== g; });
      break;

    case 'saveMember': {
      g = findGroup(data, String(p.groupId || ''));
      if (!g) return { ok: false, error: 'group not found' };
      var nm = cleanMember(p.member || {});
      if (!nm.name && !nm.position && !nm.ext) return { ok: false, error: 'empty member' };
      // 다른 부서로 옮기는 경우 — 원래 있던 곳에서 뺀다
      var found = null;
      if (nm.id) {
        data.groups.forEach(function (gg) {
          gg.members.forEach(function (mm, idx) {
            if (mm.id === nm.id) found = { group: gg, index: idx };
          });
        });
        if (!found) return { ok: false, error: 'member not found' };
      }
      if (found && found.group === g) {
        g.members[found.index] = nm;
      } else {
        if (found) found.group.members.splice(found.index, 1);
        if (!nm.id) nm.id = newId('m');
        g.members.push(nm);
      }
      break;
    }

    case 'deleteMember':
      g = findGroup(data, String(p.groupId || ''));
      if (!g) return { ok: false, error: 'group not found' };
      var before = g.members.length;
      g.members = g.members.filter(function (x) { return x.id !== p.id; });
      if (g.members.length === before) return { ok: false, error: 'member not found' };
      break;

    case 'moveGroup': {
      // 순서 바꾸기 — dir: -1(위로) / 1(아래로)
      for (i = 0; i < data.groups.length; i++) if (data.groups[i].id === p.id) break;
      if (i >= data.groups.length) return { ok: false, error: 'group not found' };
      var j = i + (p.dir < 0 ? -1 : 1);
      if (j < 0 || j >= data.groups.length) return { ok: true, data: data };
      var tmp = data.groups[i]; data.groups[i] = data.groups[j]; data.groups[j] = tmp;
      break;
    }

    case 'importAll': {
      // 엑셀로 전체 불러오기 — 기존 내용을 모두 바꾼다
      if (!p.groups || !p.groups.length) return { ok: false, error: 'empty import' };
      var fresh = [];
      p.groups.slice(0, 500).forEach(function (raw) {
        var cg = cleanGroup(raw);
        if (!cg.name) return;
        cg.id = newId('g');
        cg.members = [];
        (raw.members || []).slice(0, 300).forEach(function (rm) {
          var cm = cleanMember(rm);
          if (!cm.name && !cm.position && !cm.ext && !cm.duty) return;
          cm.id = newId('m');
          cg.members.push(cm);
        });
        fresh.push(cg);
      });
      if (!fresh.length) return { ok: false, error: 'empty import' };
      data = { groups: fresh };
      break;
    }

    case 'changeEditPassword': {
      var ne = String(p.newPassword || '');
      if (ne.length < MIN_PASSWORD) return { ok: false, error: 'password too short' };
      if (checkPassword(PROP_VIEW, ne)) return { ok: false, error: 'passwords must differ' };
      setPassword(PROP_EDIT, ne);
      return { ok: true };
    }

    case 'changeViewPassword': {
      var nv = String(p.newPassword || '');
      if (nv.length < MIN_PASSWORD) return { ok: false, error: 'password too short' };
      if (checkPassword(PROP_EDIT, nv)) return { ok: false, error: 'passwords must differ' };
      setPassword(PROP_VIEW, nv);
      return { ok: true };
    }

    default:
      return { ok: false, error: 'unknown action' };
  }

  writeData(data);
  return { ok: true, data: data };
}
