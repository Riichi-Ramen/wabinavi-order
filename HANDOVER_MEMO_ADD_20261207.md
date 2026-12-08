# HANDOVER_MEMO_ADD_20261207 — HACCP記入ページ + SANEPIDボタン

## 概要
- 新規 `haccp.html`（v1.0-haccp-20261207）：Karta wycofania produktu（食品回収・返品記録）と Monitoring magazynowania CCP-2（保管温度）をスタッフがスマホから記入。
- `reservations.html`（v1.9-sanepid-20261207）：メニュー一覧に「🌡 HACCP zapisy」追加。今週のコード帯の右横に「🏛 SANEPID-Kontroli」ボタン（検査用スプレッドシートを新タブで開く）。
- GAS `45_Haccp.gs`（新規）／`01_Router.gs`（version v10.61-haccp-20261207、doPost: haccpAddRecall / haccpAddMonitoring、staffRead: haccpLists）／`11_StaffSheet.gs`（staffSheetLinks に sanepid、メニューに haccpDiag）。
- マニュアル原本 `instrukcja-obsluga-7f3a9c2e.html` に HACCP 節を追加（v8.41）。

## 設計
- 記入先は別スプレッドシート（ID は 45_Haccp.gs の HACCP_SHEET_ID_、非公開GASリポジトリ内）。`SpreadsheetApp.openById` で書込み。
- シートURLは公開ページに書かない。staffSheetLinks がパスワード確認後に返し、クライアント openSheet_('sanepid') が docs.google.com/spreadsheets/d/ で始まるか検証。
- パスワードは POST 本文のみ（localStorage wabi_staff_pw を共用）。
- 数式インジェクション対策：文字セルは書式 "@"。温度は数値のみ（-60〜100、正規表現で検証）。
- LockService(ScriptLock)で空き行探索〜書込みを直列化。同日・同内容は status:"confirm" → クライアントが force:true で再送。
- 仕入先の「Dostawca N」仮名は一覧から除外。装置名が仮名のままの行は「Urządzenie nr N」表示。16〜19番は「Rezerwa」。
- 温度の規制上限値などは入れていない（数値範囲チェックのみ）。

## 検証
- GAS：結合構文チェック + モックSpreadsheetApp 43/43 合格。
- 画面：Playwright(モックGAS) 24/24 合格（PC/スマホ幅、確認フロー、±ボタン、XSS文字列が文字表示、未ログイン時ログイン画面、誤パスワード非保存、CSP違反なし）。

## 店主の確認事項（重要）
1. **初回承認**：デプロイ後、スプレッドシートのメニュー「🍜 Wabi Navi → ⚙️ Ustawienia → 🧾 HACCP: sprawdź połączenie」（またはエディタで haccpDiag）を一度実行して新しい権限（他スプレッドシートへのアクセス）を承認。未承認だとHACCP記入が失敗、場合により承認までWebアプリ全体がエラーになる可能性あり。定休日（月曜）に実施推奨。
2. 検査用シートは**非公開（店主のみ）**。SANEPIDボタンはシートにアクセス権のあるGoogleアカウントでのみ開ける。フォーム記入は誰でも可（GASが店主権限で書込み）。
3. シートA2が「Rok: 2025」のまま。
4. CCP-2シート3行目の装置名・「Listy wyboru」の仕入先は仮名のまま → 実名を入力。
5. 手書き署名の代わりに担当者名を記録（検査官がこれで足りるかはSanepid確認）。
6. 保存済みの記録の訂正はスプレッドシート上で行う。

## 印刷判断
印刷不要（マニュアルはHACCP節の追加のみ。厨房掲示用の頁は変更なし）。

## 追記（同日・v10.62 / haccp.html v1.1 / マニュアル v8.42）
- 品名：入力欄に候補（datalist）＋手入力可。候補は 45_Haccp.gs の HACCP_ITEMS_（Jajka, Kiełki fasoli, Pak choi, Imbir, Czosnek, Tofu, Wieprzowina – karkówka/mielone/porcja, Piwo, Pepsi）。haccpLists が items で返す。増やすときはここを直す。
- 数量：数字欄＋単位（kg / szt. / opak.）→「3.5 szt.」の文字で保存。
- 日付：フォームは今日が自動入力、日付欄のカレンダーで変更可（変更なし）。
- シート側：新メニュー「HACCP: przygotuj arkusz」（haccpSetupSheet）を一度実行すると、Karta wycofania の B列＝日付カレンダー、D列＝品名の候補（手入力も可）になる。**要・店主の実行**。シートを開いた時に日付を自動で入れる機能は無い（スクリプトがこのシートに紐づいていないため）。日付の自動入力は記入フォーム側。
- v10.63：シートの E列（Ilość）も対応。数字を入れるとそのセルに「3 kg / 3 szt. / 3 opak.」の選択肢が出る。実装＝インストール型トリガー haccpOnEditQty（別スプレッドシートの編集を拾う）。haccpSetupSheet を実行すると登録される（権限の再承認が出る場合あり）。フォーム経由の書込みはトリガーを通らないが、フォームは最初から「数字＋単位」の文字で書く。

---

## 追加（v10.64 / haccp v1.2 / manual v8.43）CCP-2 の日付・時刻・担当者を自動入力

- 時刻枠を **11:00 / 19:00** に変更（haccp.html のボタン・既定、シートのB列ドロップダウン、B3見出し）。
- 新規 `src/46_HaccpAuto.gs`（接頭辞 haccpAuto* / HACCP_AUTO_*）:
  - 8・11・13・19・23時台の時間トリガー（1日5回） `haccpAutoFill` が、今日と過去2日分の CCP-2 行（11:00・19:00）を自動作成。
  - A列＝Grafik（ID 193b-3XzN…）当月タブの2行目の日付。休みの日（勤務者なし）は作らない。
  - C列＝11:00は「その日最初の Wejście」、19:00は「最後の Wyjście」（全員入店済みで在店者なし、または過去日の場合のみ）。打刻が無い過去日は Grafik の予定時刻で補う。既入力は上書きしない。
  - 打刻は WABI NAVI打刻ログ（ID 1C_dCx…）の「Rejestracja」C〜F列。
  - Web フォームで先に同じ枠を送ると自動作成行を再利用（二重行にならない）。
- メニュー「🧾 HACCP: CCP-2 uzupełnij teraz」で手動実行・結果確認。
- 要初回操作: メニュー「🧾 HACCP: przygotuj arkusz」を1回実行（新しい権限の承認＋トリガー設置）。
- 前提（要現場確認）: タブ名 `Grafik<月>`、B1=年・C1=月、2行目=日付、5〜14行=名前(A列)、打刻ログのC〜F列。
- **未実装**: D列以降の温度の自動転記（別スプレッドシートのリンク・列対応・転記タイミング待ち）。

### 追記（v10.65）実行頻度を1日5回に変更
- 30分おき → **8・11・13・19・23時台**の1日5回（`HACCP_AUTO_RUN_HOURS_`、ワルシャワ時間）。各時刻はその1時間のどこかで動く。
- 反映には店主がメニュー「🧾 HACCP: przygotuj arkusz」をもう一度実行（古いトリガーを消して5本に作り直す）。

### 追記（v10.66）温度の自動転記（WABI-TEMPERATURE → CCP-2）
- 温度シート ID `1pRpU7zL…`（`HACCP_AUTO_TEMP_ID_`）。1行目=見出し、2行目=2026-12-08の11:00、3行目=同日19:00、以後1日2行ずつ（休業日も連続）。基準日は `HACCP_AUTO_TEMP_BASE_`。
- 日付(A)・時刻(B)は haccpAutoFill が今日と過去2日分を自動で入れる（空のときだけ。違う日付が入っていれば触らずに報告）。
- 列の対応：見出しの「…nr N」で自動判定（見つからなければ D〜V＝装置1〜19）。
- 転記：CCP-2 の行に担当者(C)が入った後に、その行の温度(D〜V)を写す。空セルだけ・数値(-60〜100)だけ。数字でない値は無視。担当者が入る前は写さない。
- **要・共有**：このシートの所有者は rseg0320@gmail.com。GAS を実行しているアカウント（打刻ログ・Grafik を読めているアカウント）に「編集者」で共有すること。開けない場合、「CCP-2 uzupełnij teraz」の結果に「温度シートを開けません」と出る。
- 反映後、メニュー「🧾 HACCP: przygotuj arkusz」を再実行（権限の再承認）。
- マニュアル v8.44。シミュレーション：見出し判定・日付自動入力・転記・二重実行で変更なし、すべて確認。

### 追記（v10.67・12/8）Grafik の年・月セルの位置を実物に合わせて修正
- 実際の勤務表は **A1＝年(2026)、C1＝月(12)**、2行目＝日付（B2は 2026-12-01、以降は「12-02」形式）。初版は B1＝年と決め打ちしていたため「Grafik に該当の日の列なし」になった。→ A1／B1のどちらかが年、C1が月でよい。名前が「Grafik<月>」に合わなくても、「Grafik」で始まる全タブを探す。
- 見つからないときは、結果にタブ名も出す（原因調べ用）。
- 共有まわりの教訓：**HACCP記録用シート／WABI-TEMPERATURE は、GASの実行アカウント wabinavi@gmail.com に「編集者」で共有が必要**（メニュー実行は、その時ブラウザで開いているアカウントの権限で動く）。
- 12/8 午前の実行で温度シートの日付・時刻（2・3行目）の自動入力は確認済み。
- GAS のバージョン数が197/200に近い。Historia projektu で古い版を削除すること（反映のたびに1増える）。
