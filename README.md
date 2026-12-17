# english-teacher-hub（教員用サイト）

児童用サイト（english-class-hub）とは完全に別の、先生専用サイトの画面置き場です。

## 構成
- 画面（HTML/CSS/JavaScript）：このリポジトリ → GitHub Pages
- 実データ：学校Google側（スプレッドシート／Drive、Apps Script）で保護。**このリポジトリには入れない**
- ALTに見せるのはルーブリック・単元計画・Can-doリストの3つだけ（別経路）
- AI生成はサイト内で行わない。Gemini / ChatGPT / Muse で作ったものを貼り付け・取り込みし、下書きを確認・修正してから反映する

## 入れてはいけないもの
- 実データ（予定・人数・進度など）
- 教材ファイル・テスト・解答
- ALTのID・パスワード等の認証情報
- 児童・保護者・職員の個人データ（氏名・成績など）

## 現在の段階
接続テスト用の最小画面（index.html）と、学校Google側に置くApps Scriptの雛形（apps-script/Code.gs）、手順書（SETUP.md）のみ。
学校Googleとの接続方式が確認できてから、本画面を作り込む。
