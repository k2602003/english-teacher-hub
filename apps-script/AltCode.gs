/**
 * ALT用 別デプロイ（設計メモ／第二段階で実装）
 *
 * - 学校アカウントのないALT向けに、先生用とは別のApps Scriptプロジェクトとしてデプロイする。
 * - 返すのはルーブリック・単元計画・Can-doリストの3つだけ。
 *   予定・進度・人数・教材・テスト・解答は、画面・印刷・サーバー返却のいずれでも返さない。
 * - 認証: 管理者が発行するランダム英数8桁ID＋パスワード（10文字以上）。
 *   パスワードはハッシュ保存、試行回数制限、無効化・有効期限・再設定・削除を管理側で操作できる形にする。
 * - データは先生用と同じスプレッドシートの common シートから、許可キーだけを読む。
 *   （共通データの保存先IDは、先生用プロジェクトのスクリプトプロパティ DATA_SPREADSHEET_ID を
 *     ALT用プロジェクト側にも設定して共有する想定）
 *
 * 現時点では未実装。先生用コア（Code.gs）の実データ確認後に着手する。
 */
var ALT_ALLOWED_KEYS = ['rubrics', 'unitPlans', 'cando'];

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({ ok: false, error: 'not_enabled' }))
    .setMimeType(ContentService.MimeType.JSON);
}
