/**
 * 문서 작업실 (김재필) — Apps Script 웹앱
 * 실행: 나 / 액세스: 나만. 파일은 재필님 구글 드라이브 「문서 작업방」 폴더에만 저장합니다.
 * 폴더: 문서 작업방/문서 · 문서 작업방/사진 · 시트 「문서 작업방 요청 기록」
 * 만든 대화: [집컴] C.C 집컴 11 (2026-12-17) · 「업무 흐름」 탭: [집컴] C.C 집컴 12 (2026-12-20)
 */
var ROOT_NAME = '문서 작업방';
var SHEET_NAME = '문서 작업방 요청 기록';
var MAX_BYTES = 25 * 1024 * 1024;

function doGet() {
  return HtmlService.createTemplateFromFile('index').evaluate()
    .setTitle('문서 작업실')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 처음 한 번 편집기에서 실행: 폴더·시트를 만들고 주소를 로그에 남김 */
function setup() {
  var root = root_();
  sub_('문서'); sub_('사진');
  var ss = sheet_().getParent();
  Logger.log('폴더: ' + root.getUrl());
  Logger.log('요청 기록 시트: ' + ss.getUrl());
}

function root_() {
  var p = PropertiesService.getScriptProperties();
  var id = p.getProperty('ROOT_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var it = DriveApp.getFoldersByName(ROOT_NAME);
  var f = it.hasNext() ? it.next() : DriveApp.createFolder(ROOT_NAME);
  p.setProperty('ROOT_ID', f.getId());
  return f;
}

function sub_(name) {
  var r = root_();
  var it = r.getFoldersByName(name);
  return it.hasNext() ? it.next() : r.createFolder(name);
}

function sheet_() {
  var p = PropertiesService.getScriptProperties();
  var id = p.getProperty('SHEET_ID');
  var ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) {} }
  if (!ss) {
    ss = SpreadsheetApp.create(SHEET_NAME);
    DriveApp.getFileById(ss.getId()).moveTo(root_());
    p.setProperty('SHEET_ID', ss.getId());
    var sh = ss.getSheets()[0];
    sh.setName('요청');
    sh.appendRow(['요청 시각', '문서', '문서 ID', '요청 내용', '상태', '처리 메모', '처리 시각']);
    sh.setFrozenRows(1);
  }
  return ss.getSheetByName('요청');
}

function fmt_(d) { return Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd HH:mm'); }

function fileInfo_(f) {
  var id = f.getId(), mime = f.getMimeType(), name = f.getName();
  var isGDoc = mime === MimeType.GOOGLE_DOCS;
  var isOffice = /\.(docx?|xlsx?|pptx?)$/i.test(name);
  var edit = isGDoc ? 'https://docs.google.com/document/d/' + id + '/edit'
           : isOffice ? 'https://docs.google.com/document/d/' + id + '/edit?rtpof=true'
           : '';
  return {
    id: id, name: name, mime: mime,
    updated: fmt_(f.getLastUpdated()),
    size: f.getSize(),
    preview: 'https://drive.google.com/file/d/' + id + '/preview',
    open: f.getUrl(),
    edit: edit,
    download: isGDoc ? 'https://docs.google.com/document/d/' + id + '/export?format=docx'
                     : 'https://drive.google.com/uc?export=download&id=' + id,
    pdf: isGDoc ? 'https://docs.google.com/document/d/' + id + '/export?format=pdf' : ''
  };
}

function listDocs() {
  var out = [], it = sub_('문서').getFiles();
  while (it.hasNext()) { var f = it.next(); if (!f.isTrashed()) out.push(fileInfo_(f)); }
  out.sort(function (a, b) { return a.updated < b.updated ? 1 : -1; });
  var counts = {};
  requests_().forEach(function (r) { if (r.status !== '완료') counts[r.docId] = (counts[r.docId] || 0) + 1; });
  out.forEach(function (d) { d.open_requests = counts[d.id] || 0; });
  return out;
}

function listPhotos() {
  var out = [], it = sub_('사진').getFiles();
  while (it.hasNext()) {
    var f = it.next();
    if (f.isTrashed() || f.getMimeType().indexOf('image/') !== 0) continue;
    out.push({ id: f.getId(), name: f.getName(), updated: fmt_(f.getLastUpdated()),
      thumb: 'https://drive.google.com/thumbnail?id=' + f.getId() + '&sz=w480', open: f.getUrl() });
  }
  out.sort(function (a, b) { return a.updated < b.updated ? 1 : -1; });
  return out;
}

function upload(kind, name, mime, b64) {
  var bytes = Utilities.base64Decode(b64);
  if (bytes.length > MAX_BYTES) throw new Error('25MB보다 큰 파일은 올릴 수 없습니다.');
  if (kind === 'photo' && String(mime).indexOf('image/') !== 0) throw new Error('사진 파일만 올릴 수 있습니다.');
  var folder = sub_(kind === 'photo' ? '사진' : '문서');
  var safe = String(name).replace(/[\\/:*?"<>|]/g, '_').slice(0, 120);
  var f = folder.createFile(Utilities.newBlob(bytes, mime || 'application/octet-stream', safe));
  return kind === 'photo' ? { id: f.getId(), name: f.getName() } : fileInfo_(f);
}

function newDoc(title) {
  var t = String(title || '').trim() || ('새 문서 ' + fmt_(new Date()));
  var doc = DocumentApp.create(t);
  DriveApp.getFileById(doc.getId()).moveTo(sub_('문서'));
  return fileInfo_(DriveApp.getFileById(doc.getId()));
}

function requests_() {
  var sh = sheet_(), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 7).getValues().map(function (r, i) {
    return { row: i + 2, at: r[0] instanceof Date ? fmt_(r[0]) : String(r[0]), docName: r[1], docId: r[2],
      text: r[3], status: r[4], memo: r[5], doneAt: r[6] instanceof Date ? fmt_(r[6]) : String(r[6] || '') };
  });
}

function listRequests(docId) {
  return requests_().filter(function (r) { return !docId || r.docId === docId; }).reverse();
}

function addRequest(docId, docName, text) {
  text = String(text || '').trim();
  if (!text) throw new Error('요청 내용을 적어 주세요.');
  sheet_().appendRow([new Date(), docName, docId, text.slice(0, 5000), '대기', '', '']);
  return listRequests(docId);
}

function setRequestStatus(row, status) {
  var sh = sheet_();
  if (row < 2 || row > sh.getLastRow()) throw new Error('없는 요청입니다.');
  sh.getRange(row, 5).setValue(status);
  sh.getRange(row, 7).setValue(status === '완료' ? new Date() : '');
  return true;
}

function sheetUrl() { return sheet_().getParent().getUrl(); }
function folderUrl() { return root_().getUrl(); }

/* ===== 업무 흐름 (CML-WORKROOM-FLOW-20261220) =====
 * 통합 업무보드 「업무전광판」 탭(협업보드에서 자동 계산)을 읽기만 합니다. 시트는 고치지 않습니다.
 */
var BOARD_ID = '1t0GvfNH8YQx4B-CS1hc57roOS_pGLbAdz1wuubc8ZXQ';
var FLOW_TAB = '업무전광판';
var FLOW_GID = 203247488;

function workflow() {
  var sh = SpreadsheetApp.openById(BOARD_ID).getSheetByName(FLOW_TAB);
  if (!sh) throw new Error('업무보드에 「' + FLOW_TAB + '」 탭이 없습니다.');
  return parseFlow_(sh.getDataRange().getDisplayValues());
}

function parseFlow_(v) {
  var cell = function (r, c) { return (v[r] && v[r][c] != null) ? String(v[r][c]).trim() : ''; };
  var find = function (text, from) {
    for (var r = from || 0; r < v.length; r++) if (cell(r, 0) === text) return r;
    return -1;
  };
  var findStart = function (prefix, from) {
    for (var r = from || 0; r < v.length; r++) if (cell(r, 0).indexOf(prefix) === 0) return r;
    return -1;
  };
  var out = { basis: '', summary: [], turns: [], stalled: [],
    url: 'https://docs.google.com/spreadsheets/d/' + BOARD_ID + '/edit#gid=' + FLOW_GID,
    readAt: fmt_(new Date()) };
  for (var r = 0; r < Math.min(v.length, 4); r++) if (cell(r, 0).indexOf('기준') === 0) out.basis = cell(r, 0);

  var s = find('열린 업무');
  if (s >= 0) {
    for (var c = 0; c < v[s].length; c++) if (cell(s, c)) out.summary.push({ label: cell(s, c), value: cell(s + 1, c) });
  }

  var t = findStart('차례별 현황');
  if (t >= 0 && find('차례', t) >= 0) {
    var h = find('차례', t), head = [];
    for (var c2 = 1; c2 < v[h].length; c2++) { if (!cell(h, c2)) break; head.push(cell(h, c2)); }
    for (var r2 = h + 1; r2 < v.length && cell(r2, 0); r2++) {
      var row = { name: cell(r2, 0), cols: [] };
      for (var k = 0; k < head.length; k++) row.cols.push({ label: head[k], value: cell(r2, k + 1) });
      out.turns.push(row);
    }
  }

  var m = findStart('멈춘 업무');
  var mh = m >= 0 ? find('업무 ID', m) : -1;
  if (mh >= 0) {
    for (var r3 = mh + 1; r3 < v.length && cell(r3, 0); r3++) {
      out.stalled.push({ id: cell(r3, 0), turn: cell(r3, 1), status: cell(r3, 2),
        task: cell(r3, 3), updated: cell(r3, 4), days: cell(r3, 5) });
    }
  }
  return out;
}
