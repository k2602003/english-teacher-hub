/**
 * 教員用サイト 本番コア Apps Script（学校Google側に置く）
 *
 * 接続方式（2026-12-17 実地確認済み）
 * - 読み取り: JSONP（fetchはCORSで不可だった）
 * - 書き込み: POST no-cors（応答は読めないため、画面側が読み戻して確認する）
 * - デプロイ: 実行ユーザー=自分 / アクセスできるユーザー=学校ドメイン内のみ
 *
 * セキュリティ
 * - ドメイン確認に加え、合言葉トークン（ACCESS_TOKEN）を読み書き両方で必須にする。
 *   JSONP/no-corsは第三者サイトから学校アカウントのログイン状態で呼ばれる可能性があるため、
 *   URLと合言葉の両方を知らない相手は読み書きできない形にする。
 * - 合言葉はこのコード（学校Google側）と先生の端末内にだけ置く。公開リポジトリには入れない。
 * - 先生ごとのデータは、ログイン中のメールアドレスでサーバー側が振り分ける。
 *   画面から送られたメールアドレスは信用しない。テスト・解答も先生ごとのデータとして本人だけが読める。
 * - 共通データの書き込みは管理者（ADMIN_EMAILS）だけ。未設定の間は共通書き込みを止める。
 * - ALT用は別デプロイ（apps-script/AltCode.gs）で、ルーブリック・単元計画・Can-doリストの3つだけ返す。
 * - 教材ファイルは Drive の「教員用サイト教材」フォルダに保存する。自分だけの教材は登録者本人だけが
 *   取得でき、共通教材は管理者だけが登録できる。Word等とGoogleドキュメント等はPDF変換を試みる。
 *
 * データ保存先
 * - 初回アクセス時にスプレッドシート「教員用サイト データ」を自動作成し、IDをスクリプトプロパティに保存する。
 * - シート common（共通データ）と teachers（先生ごと）に分け、JSONをセル上限対策で分割保存する。
 */

// 学校アカウントのメールアドレスの「@」より後ろに書き換える
var ALLOWED_DOMAIN = 'example.ed.jp';

// 合言葉：10文字以上の推測されにくい文字列に書き換える（画面側にも同じものを入れる）
var ACCESS_TOKEN = 'CHANGE_ME_TO_A_LONG_SECRET';

// 共通データを編集できる管理者のメールアドレス（カンマ区切り）。自分の学校アカウントを入れる
var ADMIN_EMAILS = '';

var COMMON_KEYS = ['unitPlans', 'cando', 'rubrics', 'materialsCommon'];
var TEACHER_KEYS = ['core', 'materialsOwn', 'tests'];
var CHUNK_SIZE = 40000;
var MAX_JSON_LENGTH = 2000000;

function currentEmail_() {
  try { return Session.getActiveUser().getEmail() || ''; } catch (err) { return ''; }
}
function domainOk_(email) {
  return email !== '' && email.toLowerCase().endsWith('@' + ALLOWED_DOMAIN.toLowerCase());
}
function tokenOk_(token) {
  if (!ACCESS_TOKEN || ACCESS_TOKEN === 'CHANGE_ME_TO_A_LONG_SECRET' || ACCESS_TOKEN.length < 10) return false;
  token = String(token || '');
  if (token.length !== ACCESS_TOKEN.length) return false;
  var diff = 0;
  for (var i = 0; i < token.length; i++) diff |= token.charCodeAt(i) ^ ACCESS_TOKEN.charCodeAt(i);
  return diff === 0;
}
function isAdmin_(email) {
  var list = ADMIN_EMAILS.split(',').map(function (s) { return s.trim().toLowerCase(); }).filter(String);
  return list.indexOf(email.toLowerCase()) >= 0;
}
function authError_(email, token) {
  if (!domainOk_(email)) return { ok: false, error: 'domain_not_allowed', emailKnown: email !== '' };
  if (!tokenOk_(token)) return { ok: false, error: 'token_not_allowed' };
  return null;
}

function spreadsheet_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('DATA_SPREADSHEET_ID');
  var ss = null;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); }
    catch (err) {
      /* 保存先が読めないときに黙って新しい空の保存先を作らない（旧データが孤立するため） */
      throw new Error('data_spreadsheet_not_found');
    }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('教員用サイト データ');
    props.setProperty('DATA_SPREADSHEET_ID', ss.getId());
  }
  ensureSheet_(ss, 'common', ['key', 'chunk', 'json', 'updatedBy', 'updatedAt']);
  ensureSheet_(ss, 'teachers', ['email', 'key', 'chunk', 'json', 'updatedAt']);
  return ss;
}
function ensureSheet_(ss, name, header) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, header.length).setValues([header]);
  }
  return sh;
}

/* 書き換え前の1世代控え。対象行を *_backup シートへ移してから書き換え、
   書き換えに失敗したら控えから戻す。 */
function backupAndReplaceRows_(sh, backupName, match, outRows) {
  var values = sh.getDataRange().getValues();
  var header = values.length ? values[0] : [];
  var oldRows = [];
  for (var i = 1; i < values.length; i++) if (match(values[i])) oldRows.push(values[i]);
  var backup = ensureSheet_(spreadsheet_(), backupName, header);
  deleteRows_(backup, match);
  if (oldRows.length) {
    backup.getRange(backup.getLastRow() + 1, 1, oldRows.length, header.length).setValues(oldRows);
  }
  try {
    deleteRows_(sh, match);
    if (outRows.length) {
      var range = sh.getRange(sh.getLastRow() + 1, 1, outRows.length, header.length);
      if (backupName === '週案集計_backup') range.setNumberFormat('@');
      range.setValues(outRows);
    }
  } catch (err) {
    try {
      deleteRows_(sh, match);
      if (oldRows.length) sh.getRange(sh.getLastRow() + 1, 1, oldRows.length, header.length).setValues(oldRows);
    } catch (restoreErr) {}
    throw err;
  }
}

// 共通データ読み書き（key単位、JSON分割）
function readCommon_(key) {
  var sh = spreadsheet_().getSheetByName('common');
  var rows = sh.getDataRange().getValues();
  var chunks = [];
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0] === key) chunks[Number(rows[i][1])] = String(rows[i][2] || '');
  }
  var json = chunks.join('');
  return json ? JSON.parse(json) : null;
}
function writeCommon_(key, value, email) {
  var json = JSON.stringify(value == null ? null : value);
  if (json.length > MAX_JSON_LENGTH) throw new Error('too_large');
  var sh = spreadsheet_().getSheetByName('common');
  var now = new Date().toISOString();
  var out = [];
  for (var i = 0; i * CHUNK_SIZE < json.length; i++) {
    out.push([key, i, json.substr(i * CHUNK_SIZE, CHUNK_SIZE), email, now]);
  }
  backupAndReplaceRows_(sh, 'common_backup', function (row) { return row[0] === key; }, out);
}

// 先生ごとデータ読み書き（メールアドレスはサーバー側で決める）
function readTeacher_(email, key) {
  var sh = spreadsheet_().getSheetByName('teachers');
  var rows = sh.getDataRange().getValues();
  var chunks = [];
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase() === email.toLowerCase() && rows[i][1] === key) {
      chunks[Number(rows[i][2])] = String(rows[i][3] || '');
    }
  }
  var json = chunks.join('');
  return json ? JSON.parse(json) : null;
}
function writeTeacher_(email, key, value) {
  var json = JSON.stringify(value == null ? null : value);
  if (json.length > MAX_JSON_LENGTH) throw new Error('too_large');
  var sh = spreadsheet_().getSheetByName('teachers');
  var now = new Date().toISOString();
  var out = [];
  for (var i = 0; i * CHUNK_SIZE < json.length; i++) {
    out.push([email, key, i, json.substr(i * CHUNK_SIZE, CHUNK_SIZE), now]);
  }
  backupAndReplaceRows_(sh, 'teachers_backup', function (row) {
    return String(row[0]).toLowerCase() === email.toLowerCase() && row[1] === key;
  }, out);
}
function deleteRows_(sh, match) {
  var rows = sh.getDataRange().getValues();
  for (var i = rows.length - 1; i >= 1; i--) {
    if (match(rows[i])) sh.deleteRow(i + 1);
  }
}


// 週案の確定：スプレッドシート「週案集計」に1授業1行で書き、集計できるようにする
var WEEK_CONFIRM_HEADER = ['先生', '週開始', '日付', '曜日', '校時', '学校', '学年', '区分', 'Unit', '実施済み', '教材', 'メモ', '確定日時'];
function weekConfirmSheet_() {
  return ensureSheet_(spreadsheet_(), '週案集計', WEEK_CONFIRM_HEADER);
}
function cellDateStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v == null ? '' : v).slice(0, 10);
}
function confirmWeek_(email, weekStart, rows) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(weekStart)) throw new Error('bad_week_start');
  if (rows.length > 100) throw new Error('too_many_rows');
  var sh = weekConfirmSheet_();
  var now = new Date().toISOString();
  var out = rows.map(function (r) {
    var cells = (Array.isArray(r) ? r : []).slice(0, 11).map(function (v) {
      return String(v == null ? '' : v).slice(0, 500);
    });
    while (cells.length < 11) cells.push('');
    return [email].concat(cells, [now]);
  });
  /* 日付セルが日付型に変換されていても一致するよう、正規化して置き換える（連打・再確定で増えない）。
     置き換え前の行は「週案集計_backup」に1世代残る。 */
  backupAndReplaceRows_(sh, '週案集計_backup', function (row) {
    return String(row[0]).toLowerCase() === email.toLowerCase() && cellDateStr_(row[1]) === weekStart;
  }, out);
}
function weekConfirmStatus_(email, weekStart) {
  var sh = weekConfirmSheet_();
  var rows = sh.getDataRange().getValues();
  var count = 0, at = '';
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase() === email.toLowerCase() && cellDateStr_(rows[i][1]) === weekStart) {
      count++;
      if (String(rows[i][12]) > at) at = String(rows[i][12]);
    }
  }
  return { weekStart: weekStart, count: count, confirmedAt: at };
}
function confirmRows_(email) {
  var sh = weekConfirmSheet_();
  var rows = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase() !== email.toLowerCase()) continue;
    var r = rows[i].slice(0, WEEK_CONFIRM_HEADER.length).map(function (v, j) {
      return (j === 1 || j === 2) ? cellDateStr_(v) : String(v == null ? '' : v);
    });
    out.push(r);
  }
  return out;
}

function doGet(e) {
  var params = (e && e.parameter) || {};
  var action = params.action || 'ping';
  var email = currentEmail_();
  var result;
  try {
    if (action === 'ping') {
      result = { ok: true, action: 'ping', time: new Date().toISOString() };
    } else {
      var err = authError_(email, params.token);
      if (err) {
        result = err; result.action = action;
      } else if (action === 'whoami') {
        result = { ok: true, action: 'whoami', email: email, isAdmin: isAdmin_(email) };
      } else if (action === 'getTeacher') {
        var tk = String(params.key || 'core');
        result = TEACHER_KEYS.indexOf(tk) < 0
          ? { ok: false, action: action, error: 'unknown_key' }
          : { ok: true, action: action, key: tk, value: readTeacher_(email, tk) };
      } else if (action === 'getCommon') {
        var ck = String(params.key || '');
        result = COMMON_KEYS.indexOf(ck) < 0
          ? { ok: false, action: action, error: 'unknown_key' }
          : { ok: true, action: action, key: ck, value: readCommon_(ck) };
      } else if (action === 'getAllCommon') {
        var all = {};
        COMMON_KEYS.forEach(function (k) { all[k] = readCommon_(k); });
        result = { ok: true, action: action, value: all };
      } else if (action === 'getConfirmRows') {
        result = { ok: true, action: action, value: confirmRows_(email) };
      } else if (action === 'getWeekConfirm') {
        result = { ok: true, action: action, value: weekConfirmStatus_(email, String(params.weekStart || '')) };
      } else if (action === 'getAnnualPlan') {
        result = { ok: true, action: action, value: annualPlan_() };
      } else if (action === 'getUploadStatus') {
        var raw = PropertiesService.getScriptProperties().getProperty(uploadStatusKey_(email, params.id));
        result = { ok: true, action: action, value: raw ? JSON.parse(raw) : null };
      } else if (action === 'getMaterialFile') {
        var mf = DriveApp.getFileById(String(params.fileId || ''));
        if (!canReadMaterial_(email, mf)) {
          result = { ok: false, action: action, error: 'not_owner' };
        } else {
          var mb = mf.getBlob();
          result = { ok: true, action: action, value: {
            name: mf.getName(), mime: mb.getContentType(),
            base64: Utilities.base64Encode(mb.getBytes()) } };
        }
      } else {
        result = { ok: false, action: action, error: 'unknown_action' };
      }
    }
  } catch (ex) {
    result = { ok: false, action: action, error: String(ex && ex.message || ex) };
  }
  return output_(result, params.callback);
}

function doPost(e) {
  var email = currentEmail_();
  var body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { body = {}; }
  var action = String(body.action || '');
  var result;
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var err = authError_(email, body.token);
    if (err) {
      result = err; result.action = action;
    } else if (action === 'setTeacher') {
      var tk = String(body.key || 'core');
      if (TEACHER_KEYS.indexOf(tk) < 0) {
        result = { ok: false, action: action, error: 'unknown_key' };
      } else if (tk === 'core' && body.expectedRevision != null &&
          (function () {
            var cur = readTeacher_(email, tk);
            return !!cur && Number(cur.revision || 0) !== Number(body.expectedRevision || 0);
          })()) {
        /* 古い画面からの上書きを止める。画面は読み戻しで競合と分かる。 */
        result = { ok: false, action: action, error: 'revision_conflict' };
      } else {
        writeTeacher_(email, tk, body.value);
        result = { ok: true, action: action, key: tk, revision: body.value && body.value.revision || null };
      }
    } else if (action === 'confirmWeek') {
      confirmWeek_(email, String(body.weekStart || ''), Array.isArray(body.rows) ? body.rows : []);
      result = { ok: true, action: action };
    } else if (action === 'uploadMaterial') {
      try { uploadMaterial_(email, body); }
      catch (exUp) { setUploadStatus_(email, String(body.id || ''), { ok: false, error: String(exUp && exUp.message || exUp) }); }
      result = { ok: true, action: action };
    } else if (action === 'convertLinkMaterial') {
      try { convertLinkMaterial_(email, body); }
      catch (exCv) { setUploadStatus_(email, String(body.id || ''), { ok: false, error: String(exCv && exCv.message || exCv) }); }
      result = { ok: true, action: action };
    } else if (action === 'trashMaterial') {
      [body.fileId, body.pdfFileId].forEach(function (fid) {
        if (!fid) return;
        var f = DriveApp.getFileById(String(fid));
        var meta = materialMeta_(f);
        if (meta.scope === 'common' ? isAdmin_(email) : canReadMaterial_(email, f)) f.setTrashed(true);
      });
      result = { ok: true, action: action };
    } else if (action === 'setCommon') {
      var ck = String(body.key || '');
      if (COMMON_KEYS.indexOf(ck) < 0) {
        result = { ok: false, action: action, error: 'unknown_key' };
      } else if (!ADMIN_EMAILS.trim()) {
        result = { ok: false, action: action, error: 'admin_not_set' };
      } else if (!isAdmin_(email)) {
        result = { ok: false, action: action, error: 'not_admin' };
      } else {
        writeCommon_(ck, body.value, email);
        result = { ok: true, action: action, key: ck };
      }
    } else {
      result = { ok: false, action: action, error: 'unknown_action' };
    }
  } catch (ex) {
    result = { ok: false, action: action, error: String(ex && ex.message || ex) };
  } finally {
    try { lock.releaseLock(); } catch (ex2) {}
  }
  return output_(result, null);
}

function output_(obj, callback) {
  var json = JSON.stringify(obj);
  if (callback && /^[A-Za-z_$][A-Za-z0-9_$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/* 教材ファイル（学校Google側 Drive に保存。公開リポジトリには入れない）
 * - 自分だけの教材は、登録した先生本人だけが取得できる（ファイル説明に所有者を記録して照合）。
 * - 共通教材は管理者だけが登録でき、ドメイン内の先生が取得できる。
 * - Word/Excel/PowerPoint 等は Drive API で Google形式に変換してPDF化を試みる。
 *   Googleドキュメント/スプレッドシート/スライドのリンクもPDF化を試みる。
 *   変換できない場合は原本のまま保存し、convertNote で知らせる。
 * - 書き込みは no-cors で応答が読めないため、結果はスクリプトプロパティに残し、
 *   画面が getUploadStatus（JSONP）で読み戻して確認する。
 */
var MATERIAL_FOLDER_NAME = '教員用サイト教材';
var MAX_MATERIAL_BYTES = 10 * 1024 * 1024;

function materialFolder_() {
  var it = DriveApp.getFoldersByName(MATERIAL_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(MATERIAL_FOLDER_NAME);
}
function uploadStatusKey_(email, id) {
  return 'upload_' + Utilities.base64EncodeWebSafe(email).substr(0, 40) + '_' + String(id).replace(/[^A-Za-z0-9_-]/g, '');
}
function setUploadStatus_(email, id, value) {
  PropertiesService.getScriptProperties().setProperty(uploadStatusKey_(email, id), JSON.stringify(value));
}
function materialMeta_(file) {
  try { return JSON.parse(file.getDescription() || '{}'); } catch (err) { return {}; }
}
function stampMaterial_(file, email, id, scope) {
  file.setDescription(JSON.stringify({ owner: email, materialId: id, scope: scope }));
}
function googleMimeFor_(name, mime) {
  var lower = String(name || '').toLowerCase();
  if (mime === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' || /\.docx$/.test(lower) ||
      mime === 'application/msword' || /\.doc$/.test(lower) || /\.odt$/.test(lower) || /\.rtf$/.test(lower))
    return 'application/vnd.google-apps.document';
  if (mime === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' || /\.xlsx$/.test(lower) ||
      /\.xls$/.test(lower) || /\.ods$/.test(lower) || /\.csv$/.test(lower))
    return 'application/vnd.google-apps.spreadsheet';
  if (mime === 'application/vnd.openxmlformats-officedocument.presentationml.presentation' || /\.pptx$/.test(lower) ||
      /\.ppt$/.test(lower) || /\.odp$/.test(lower))
    return 'application/vnd.google-apps.presentation';
  return '';
}
/* Drive API で Google形式に変換し、PDFを作ってフォルダに保存する。失敗したら '' */
function convertToPdf_(blob, name, mime, email, id, scope) {
  var googleMime = googleMimeFor_(name, mime);
  if (!googleMime) return '';
  var boundary = 'teacherhub' + Date.now();
  var metadata = JSON.stringify({ name: name + '（変換用）', mimeType: googleMime });
  var payload = Utilities.newBlob(
    '--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + metadata +
    '\r\n--' + boundary + '\r\nContent-Type: ' + (mime || 'application/octet-stream') + '\r\n\r\n'
  ).getBytes().concat(blob.getBytes()).concat(
    Utilities.newBlob('\r\n--' + boundary + '--').getBytes());
  var res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', {
    method: 'post',
    contentType: 'multipart/related; boundary=' + boundary,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    payload: payload,
    muteHttpExceptions: true
  });
  if (res.getResponseCode() >= 300) throw new Error('convert_http_' + res.getResponseCode());
  var converted = JSON.parse(res.getContentText());
  var convertedFile = DriveApp.getFileById(converted.id);
  try {
    var pdfBlob = convertedFile.getAs('application/pdf').setName(name.replace(/\.[^.]+$/, '') + '.pdf');
    var pdfFile = materialFolder_().createFile(pdfBlob);
    stampMaterial_(pdfFile, email, id, scope);
    return pdfFile.getId();
  } finally {
    convertedFile.setTrashed(true);
  }
}
function uploadMaterial_(email, body) {
  var id = String(body.id || '');
  var scope = body.scope === 'common' ? 'common' : 'own';
  if (scope === 'common' && !isAdmin_(email)) {
    setUploadStatus_(email, id, { ok: false, error: 'not_admin' });
    return;
  }
  var bytes = Utilities.base64Decode(String(body.base64 || ''));
  if (bytes.length > MAX_MATERIAL_BYTES) {
    setUploadStatus_(email, id, { ok: false, error: 'too_large_10mb' });
    return;
  }
  var name = String(body.name || '教材');
  var mime = String(body.mime || 'application/octet-stream');
  var blob = Utilities.newBlob(bytes, mime, name);
  var file = materialFolder_().createFile(blob);
  stampMaterial_(file, email, id, scope);
  var pdfFileId = '', convertNote = '';
  if (mime === 'application/pdf' || /\.pdf$/i.test(name)) {
    pdfFileId = file.getId();
  } else {
    try {
      pdfFileId = convertToPdf_(Utilities.newBlob(bytes, mime, name), name, mime, email, id, scope);
      if (!pdfFileId) convertNote = 'この形式はPDF変換の対象外です（原本のまま保存）';
    } catch (err) {
      convertNote = 'PDF変換はできませんでした（原本のまま保存）';
    }
  }
  setUploadStatus_(email, id, { ok: true, fileId: file.getId(), pdfFileId: pdfFileId, convertNote: convertNote });
}
function convertLinkMaterial_(email, body) {
  var id = String(body.id || '');
  var scope = body.scope === 'common' ? 'common' : 'own';
  if (scope === 'common' && !isAdmin_(email)) {
    setUploadStatus_(email, id, { ok: false, error: 'not_admin' });
    return;
  }
  var m = /\/d\/([A-Za-z0-9_-]+)/.exec(String(body.url || ''));
  if (!m) { setUploadStatus_(email, id, { ok: false, error: 'bad_url' }); return; }
  var src = DriveApp.getFileById(m[1]);
  if (!canConvertLinkMaterial_(email, src)) {
    setUploadStatus_(email, id, { ok: false, error: 'not_owner_or_editor' });
    return;
  }
  var pdfBlob = src.getAs('application/pdf').setName(src.getName() + '.pdf');
  var pdfFile = materialFolder_().createFile(pdfBlob);
  stampMaterial_(pdfFile, email, id, scope);
  setUploadStatus_(email, id, { ok: true, fileId: '', pdfFileId: pdfFile.getId(), convertNote: '' });
}
/* リンク教材のPDF化は、自分が所有しているか編集できるファイルだけ。
   他人の非公開ドキュメントを、読めるというだけでPDF化して取得できないようにする。 */
function canConvertLinkMaterial_(email, file) {
  var me = String(email || '').toLowerCase();
  try {
    var owner = file.getOwner();
    if (owner && String(owner.getEmail() || '').toLowerCase() === me) return true;
  } catch (err) {}
  try {
    var editors = file.getEditors() || [];
    for (var i = 0; i < editors.length; i++) {
      if (String(editors[i].getEmail() || '').toLowerCase() === me) return true;
    }
  } catch (err2) {}
  return false;
}
function canReadMaterial_(email, file) {
  var meta = materialMeta_(file);
  if (meta.scope === 'common') return true;
  return String(meta.owner || '').toLowerCase() === email.toLowerCase();
}

/** 単元計画：子供サイトと同じスプレッドシート【年間】外国語単元計画5・6年を読む。
 *  シート上で変更したら、サイトで読み直すと反映される。
 *  3・4年も同じ形式（1行目に学年とUnit名、その下に各時間のめあて）のシートがあれば読み取る。 */
var ANNUAL_PLAN_ID = '1e-jv5eU4RU2vBPpPoyZ0d-6cWQQaVuyPf63PuSMv2BQ';
function annualPlan_() {
  var ss = SpreadsheetApp.openById(ANNUAL_PLAN_ID);
  var plan = {};
  ss.getSheets().forEach(function (sheet) {
    var values = sheet.getDataRange().getValues();
    if (!values.length) return;
    var title = String(values[0][0] || '').normalize('NFKC');
    var m = /([3-6])\s*年/.exec(title);
    var grade = m ? m[1] : '';
    if (!grade) {
      for (var g = 3; g <= 6; g++) if (title.indexOf(String(g)) >= 0) { grade = String(g); break; }
    }
    if (!grade) return;
    plan[grade] = plan[grade] || {};
    for (var c = 1; c < values[0].length; c++) {
      var unit = String(values[0][c] || '').normalize('NFKC').replace(/\s/g, '').replace(/^U(\d)/, 'Unit$1');
      if (!/^Unit\d+$/.test(unit)) continue;
      var lessons = [];
      for (var r = 1; r <= 8 && r < values.length; r++) {
        var ja = String(values[r][c] || '').replace(/\s+/g, '');
        if (ja) lessons.push(ja);
      }
      if (lessons.length) plan[grade][unit] = lessons;
    }
  });
  return plan;
}
