/**
 * 教員用サイト 接続テスト用 Apps Script（学校Google側に置く）
 *
 * - 実データは一切返さない。ログイン中の学校アカウント確認のみ。
 * - デプロイ設定: 実行ユーザー=自分 / アクセスできるユーザー=学校ドメイン内のみ
 * - 本番では、この入口に「共通データ / 先生ごとのデータ」の読み書きを足し、
 *   サーバー側で必ず本人確認と権限確認をしてから返す。
 * - ALT用は別デプロイとし、ルーブリック・単元計画・Can-doリストの3つだけを返す。
 */

// 学校アカウントのメールアドレスの「@」より後ろに書き換える
var ALLOWED_DOMAIN = 'example.ed.jp';

function doGet(e) {
  var params = (e && e.parameter) || {};
  var action = params.action || 'ping';
  var email = '';
  try { email = Session.getActiveUser().getEmail() || ''; } catch (err) { email = ''; }
  var domainOk = email !== '' && email.toLowerCase().endsWith('@' + ALLOWED_DOMAIN.toLowerCase());

  var result;
  if (action === 'whoami') {
    result = domainOk
      ? { ok: true, action: 'whoami', email: email }
      : { ok: false, action: 'whoami', error: 'domain_not_allowed', emailKnown: email !== '' };
  } else {
    result = { ok: true, action: 'ping', time: new Date().toISOString() };
  }
  return output_(result, params.callback);
}

function doPost(e) {
  // 接続テスト段階では書き込みを受け付けない
  return output_({ ok: false, error: 'not_enabled' }, null);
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
