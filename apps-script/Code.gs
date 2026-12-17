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
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (err) { ss = null; } }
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
  deleteRows_(sh, function (row) { return row[0] === key; });
  var now = new Date().toISOString();
  var out = [];
  for (var i = 0; i * CHUNK_SIZE < json.length; i++) {
    out.push([key, i, json.substr(i * CHUNK_SIZE, CHUNK_SIZE), email, now]);
  }
  if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, 5).setValues(out);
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
  deleteRows_(sh, function (row) {
    return String(row[0]).toLowerCase() === email.toLowerCase() && row[1] === key;
  });
  var now = new Date().toISOString();
  var out = [];
  for (var i = 0; i * CHUNK_SIZE < json.length; i++) {
    out.push([email, key, i, json.substr(i * CHUNK_SIZE, CHUNK_SIZE), now]);
  }
  if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, 5).setValues(out);
}
function deleteRows_(sh, match) {
  var rows = sh.getDataRange().getValues();
  for (var i = rows.length - 1; i >= 1; i--) {
    if (match(rows[i])) sh.deleteRow(i + 1);
  }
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
      } else {
        writeTeacher_(email, tk, body.value);
        result = { ok: true, action: action, key: tk, revision: body.value && body.value.revision || null };
      }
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
