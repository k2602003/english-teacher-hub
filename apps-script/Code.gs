/**
 * 教員用サイト 接続テスト用 Apps Script（学校Google側に置く）
 *
 * - 実データは一切返さない。ログイン中の学校アカウント確認と、
 *   書き込みテスト用の文字列1件の保存・読み戻しのみ。
 * - デプロイ設定: 実行ユーザー=自分 / アクセスできるユーザー=学校ドメイン内のみ
 * - 本番では、この入口に「共通データ / 先生ごとのデータ」の読み書きを足し、
 *   サーバー側で必ず本人確認と権限確認をしてから返す。
 * - ALT用は別デプロイとし、ルーブリック・単元計画・Can-doリストの3つだけを返す。
 */

// 学校アカウントのメールアドレスの「@」より後ろに書き換える
var ALLOWED_DOMAIN = 'example.ed.jp';

// 書き込みテスト用の保存キー（実データ用ではない）
var TEST_VALUE_KEY = 'connectionTestValue';

function currentEmail_() {
  try { return Session.getActiveUser().getEmail() || ''; } catch (err) { return ''; }
}

function domainOk_(email) {
  return email !== '' && email.toLowerCase().endsWith('@' + ALLOWED_DOMAIN.toLowerCase());
}

function doGet(e) {
  var params = (e && e.parameter) || {};
  var action = params.action || 'ping';
  var email = currentEmail_();
  var ok = domainOk_(email);

  var result;
  if (action === 'whoami') {
    result = ok
      ? { ok: true, action: 'whoami', email: email }
      : { ok: false, action: 'whoami', error: 'domain_not_allowed', emailKnown: email !== '' };
  } else if (action === 'readTest') {
    // テストDの読み戻し：保存済みのテスト用文字列を返す
    result = ok
      ? { ok: true, action: 'readTest', value: PropertiesService.getScriptProperties().getProperty(TEST_VALUE_KEY) || '' }
      : { ok: false, action: 'readTest', error: 'domain_not_allowed', emailKnown: email !== '' };
  } else {
    result = { ok: true, action: 'ping', time: new Date().toISOString() };
  }
  return output_(result, params.callback);
}

function doPost(e) {
  // テストD：書き込み経路の検証。テスト用文字列の保存だけを受け付け、
  // 実データの書き込みはまだ受け付けない。
  var email = currentEmail_();
  if (!domainOk_(email)) {
    return output_({ ok: false, action: 'writeTest', error: 'domain_not_allowed', emailKnown: email !== '' }, null);
  }
  var body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { body = {}; }
  if (body.action !== 'writeTest') {
    return output_({ ok: false, error: 'not_enabled' }, null);
  }
  var value = String(body.value || '');
  if (!/^test-[A-Za-z0-9-]{1,64}$/.test(value)) {
    return output_({ ok: false, action: 'writeTest', error: 'invalid_value' }, null);
  }
  PropertiesService.getScriptProperties().setProperty(TEST_VALUE_KEY, value);
  return output_({ ok: true, action: 'writeTest' }, null);
}

function output_(obj, callback) {
  var json = JSON.stringify(obj);
  if (callback && /^[A-Za-z_$][A-Za-z0-9_$]*$/.test(callback)) {
    return ContentService
      .createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}
