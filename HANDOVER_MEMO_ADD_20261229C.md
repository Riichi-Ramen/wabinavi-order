# HANDOVER_MEMO_ADD_20261229C — KOMUNIKAT 双方向化（GAS v10.90 / panel v2.7.0 / manual v8.70）

## 概要
- 送信：ホール・店主・キッチンのどこからでも。宛先＝Sala / Właściciel / Kuchnia / Wszyscy（勤務外を含む）。
- 一覧：Data / 日付 | Temat / 見出し | Od / 発信者（新しい順、フィルタ すべて/自分宛/送信）。行タップで本文＋返信。
- 全員宛：Personel シートD列のメールへ個別にプレーンテキスト送信（mailSend_経由、最大30件、非表示者と不正アドレスは除外）。
- 勤務外の従業員：メールのリンク `komunikat.html#id=…` → スタッフPW入力 → 閲覧・返信（宛先「全員」のみ表示）。
- 返信 problem/urgent は送信者側にもバナー表示（problem は点滅なし、urgent は点滅）。自分が送った連絡は自分で点滅しない。
- v1の不具合修正：15秒ポーリングで入力中コメントが消える → データ署名が変わった時だけ再描画＋入力退避/復元。

## シート変更（自動）
- 📢 Komunikaty：K列 Temat / 見出し、L列 Do / 宛先 を自動追加（旧行は宛先=Sala、見出し=本文冒頭40字）。
- 👥 従業員 / Personel：D1 に「E-mail (Komunikat / 連絡事項メール用)」を自動追加。D3以降にアドレスを入力。

## 変更ファイル
- GAS: src/50_Komunikat.gs（v2全面）, src/01_Router.gs（version v10.90-komunikat2-20261229）
- HTML: komunikat.js（?v=20261229b）, komunikat.html（新規）, reservations.html（v2.7.0）, kitchen.html
- マニュアル原本 instrukcja-obsluga-7f3a9c2e.html v8.70（更新はここだけ）

## セキュリティ
- パスワードはPOST本文のみ。メール・URLには載せない。メールはプレーンテキスト、画面挿入は全てHTMLエスケープ。
- komunikat.html は CSP（connect-src は script.google.com 系のみ）と noindex。「この端末に記憶」は初期OFF。
- スタッフPWは共有なので、退職者が出たら変更。メール送信はGmail日次上限の対象（宛先最大30）。
- 新しいGoogle権限は不要（既存 mailSend_ を利用）。

## テスト（Codex到達不可のためClaudeが実装・検証）
- GAS Nodeモック：送信/宛先正規化/メール対象抽出/失敗カウント/旧シート移行/14日フィルタ 全て合格。
- Playwright：パネル・キッチン・勤務外ページ 全項目合格（一覧ヘッダ、フィルタ件数、双方向送信、バナー規則、コメント保持、深いリンク等）。
- 実機（実シート・実メール）は未確認 → 下記を店で確認。

## 店での確認
1. Ctrl+Shift+R。
2. Personel D列に従業員のメールを入力。
3. 自分宛て「Wszyscy」でテスト送信 → メール到着、リンクをスマホで開いてPW入力→返信。
4. キッチン→ホール、ホール→店主の送信も試す。
5. 音は画面を一度タップした後に鳴る。
