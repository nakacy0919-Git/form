# FormPalette v0.3.0 — TimePalette 体験会
2026年12月12日。Vercel・Supabase不要。GitHub Pagesを入口にし、回答画面と保存処理はGoogle Apps Script HTML Serviceで実行します。

## 手順
1. https://script.google.com/home/projects/create から新規プロジェクトを作成。google-apps-script/Code.gs の全内容を既存のコードに上書きして保存（HTMLも同梱済み）。
2. エディタの関数選択から setupWorkshop を選び実行。自分のGoogleアカウントで権限を許可。20項目のフォームと回答用スプレッドシートを生成します。実行ログに編集URLとスプレッドシートURLが表示されます。既存フォームは上書きしません。
3. 「デプロイ」→「新しいデプロイ」→「ウェブアプリ」。実行ユーザー「自分」、アクセス「全員（匿名を含む）」を選びデプロイ。組織ポリシーで選択できない場合は管理者に確認。
4. ウェブアプリURL（https://script.google.com/macros/s/.../exec）をコピー。ブラウザのシークレットウィンドウで開き、実際に回答を送信し、Googleフォームの回答一覧とスプレッドシートを確認してください。直接このURLを配布しても利用できます。
5. GitHub Settings → Pages → Deploy from a branch → main / (root) → Save。form-config.js に上記の公開 /exec URL を設定すると GitHub Pages の入口から GAS に遷移します。秘密値は不要です。公開URLは https://nakacy0919-git.github.io/form/ です（Pages有効化後）。
6. 体験会終了後はGoogleフォームの回答受付を停止。Apps Scriptのデプロイも不要になればアーカイブしてください。

## 実装済み
4モード選択、選択したモード別に星評価・面白かった点・自由記述、全体評価、進捗、大型タッチボタン、効果音、紙吹雪。8〜20問。未選択モードの回答はサーバー側で拒否します。
GitHub PagesのURLが未設定の場合は保存しないプレビュー。GAS接続中にエラーの場合は再試行を表示し、プレビューへの自動切替は行いません。
標準Googleフォーム画面ではモード別質問はすべて任意で表示されます。条件表示はFormPalette独自機能です。
旧 api/form.js は旧Vercel版のファイルで、本構成では使用しません。
## 注意
公開匿名アンケートです。名前・メールは収集しません。個人情報の自由記述は避けてください。重複回答防止やレート制限は未実装です。実際の認可・デプロイ・実機の回答保存テストが必要です。Apps Scriptの実行上限にも注意してください。
