
# Monja Cloud Explorer

Microsoft Teams、SharePoint、OneDrive のファイルとフォルダーを横断して閲覧・検索する無料の Web アプリです。Microsoft 365 の既存のアクセス権に従い、Microsoft の公式画面を別タブで開きます。利用には対応する Microsoft アカウントと、組織で必要な Microsoft 365 ライセンスが必要です。

## クイックスタート

- [テスト仕様と結果](TESTING.md)のモック手順で、認証情報を入力せずに操作を確認できます。
- 本番では以下の Entra ID 設定を済ませ、公開用 ZIP を展開して対象のサブディレクトリへ配置します。
- HTML、CSS、JavaScript を静的配信します。アクセス数は既存の共通カウンター API で取得します。

## Microsoft Entra ID の設定

1. Microsoft Entra 管理センターで **Entra ID → アプリの登録 → 新規登録** を開き、名前を「Monja Cloud Explorer」にします。
2. 法人・学校と個人 OneDrive を両方有効にする場合は「任意の組織ディレクトリ内のアカウントと個人用 Microsoft アカウント」を選択します。法人・学校専用の場合は「任意の組織ディレクトリ内のアカウント」を選び、`config.js` の `allowPersonal` を `false` にします。法人・学校は `organizations`、個人は `consumers` を使用します。
3. **認証 → リダイレクト URI を追加 → シングルページ アプリケーション**で `https://first-success.com/portfolio/cloud-explorer/auth.html` を登録します。開発の実認証が必要なら、検証用登録へ実際に使うループバックの URI を追加してください。本体ページの URL と `auth.html` は別です。同じ URI をログアウト後にも使用します。ログインとログアウトは同じタブで処理します。
4. 暗黙的な許可のチェックは外した状態にします。クライアントシークレットや証明書は不要です。SPA の認証コードフローと PKCE は MSAL が実行します。
5. **API のアクセス許可 → アクセス許可の追加 → Microsoft Graph → 委任されたアクセス許可**で下表のスコープを登録します。初期登録に不要な `User.Read` が入っている場合は削除できます。画面のユーザー名は ID トークン由来です。
6. **概要**の「アプリケーション (クライアント) ID」を、展開したファイルの `config.js` の `clientId` に設定します。これは公開識別子です。GUID が空または無効な場合、どちらのログインボタンからも設定案内を確認できます。ログインリンクは `sign-in.html` を開きます。MSAL の読み込みや登録内容に関するエラーはその画面に表示されます。
7. 利用企業でユーザー同意が拒否される場合は、テナント管理者にこのアプリと権限を確認してもらい、各利用テナントのエンタープライズ アプリケーションで管理者同意を付与します。自社テナントで付与した同意は他のテナントには適用されません。発行元未確認のアプリを制限している企業向けには、**アプリ登録 → ブランド化とプロパティ**で発行元ドメインを設定し、Microsoft AI Cloud Partner Program の関連付けと発行元確認を進めます。

公式手順：[アプリ登録](https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app)・[SPA リダイレクト URI](https://learn.microsoft.com/en-us/entra/identity-platform/how-to-add-redirect-uri)・[同意のトラブルシューティング](https://learn.microsoft.com/en-us/troubleshoot/entra/entra-id/app-integration/troubleshoot-consent-issues)・[発行元ドメイン](https://learn.microsoft.com/en-us/entra/identity-platform/howto-configure-publisher-domain)・[発行元の確認](https://learn.microsoft.com/en-us/entra/identity-platform/mark-app-as-publisher-verified)

## 取引先の Teams・SharePoint

- 取引先の組織に B2B ゲストとして招待され、対象チームやサイトへのアクセス権を得ていることを確認します。ログイン画面から「取引先の組織にゲストとしてログイン」を選び、取引先の Microsoft Entra テナント ID（GUID）を入力します。自社と取引先のセッションはアカウント切り替えで切り替え、新しいアクセス権はアプリから付与されません。
- Teams ではファイル画面から「SharePoint で開く」を選び、ブラウザーのアドレスバーの URL を手動追加に貼り付けます。SharePoint のサイト URL（`/sites/名前` または `/teams/名前`）と、サイトのパスが分かるライブラリ・ページ・共有 URL に対応します。Teams のチャネル用リンクとパスが分からない共有リンクの場合は、SharePoint 側で開いてサイトの URL を確認してください。手動追加は SharePoint サイトとして登録します。
- 取引先でのアプリ同意、条件付きアクセス、ゲストポリシーは取引先が管理します。Teams の所属一覧には参加しているチームが出ます。外部の共有チャネルだけに参加している場合、ホストチームが一覧に現れないことがあります。

公式資料：[B2B のテナント指定](https://learn.microsoft.com/en-us/entra/architecture/authenticate-applications-and-users)・[Teams 所属一覧](https://learn.microsoft.com/en-us/graph/api/user-list-joinedteams?view=graph-rest-1.0)

## Microsoft Graph のアクセス許可

Graph v1.0 の委任された読み取り権限です。ログイン時に、そのアカウント種別に必要なスコープをまとめて要求します。その後のサービスやフォルダーの閲覧では同じ権限セットでトークンをサイレントに取得・更新します。既定の OIDC スコープは MSAL が管理します。

| スコープ | アカウント | 用途 |
| --- | --- | --- |
| `Team.ReadBasic.All` | 法人・学校 | 所属チーム一覧 |
| `Channel.ReadBasic.All` | 法人・学校 | 標準・プライベート・共有チャネルのメタデータ |
| `Sites.Read.All` | 法人・学校 | サイト検索・フォロー、URL での取得、ライブラリ一覧 |
| `Files.Read` | 個人 | 自分の OneDrive、個人用 DriveItem 検索 |
| `Files.Read.All` | 法人・学校 | チャネル保存先の解決、OneDrive と他のドライブの項目、Microsoft Search の検索 |

`Files.Read.All` はサービス上では本人がアクセスできるファイル本体の読み取りも可能です。このアプリはメタデータのエンドポイントを使用し、ファイル本体、サムネイル、一時ダウンロード URL を要求しません。`Sites.Read.All` はサイト検出・フォロー API が必要とする権限で、同意済みの同じスコープをライブラリの取得にも再利用します。

公式仕様：[アクセス許可](https://learn.microsoft.com/en-us/graph/permissions-reference)・[所属チーム](https://learn.microsoft.com/en-us/graph/api/user-list-joinedteams?view=graph-rest-1.0)・[全チャネル](https://learn.microsoft.com/en-us/graph/api/team-list-allchannels?view=graph-rest-1.0)・[チャネル保存先](https://learn.microsoft.com/en-us/graph/api/channel-get-filesfolder?view=graph-rest-1.0)・[サイト検索](https://learn.microsoft.com/en-us/graph/api/site-search?view=graph-rest-1.0)・[フォロー中のサイト](https://learn.microsoft.com/en-us/graph/api/sites-list-followed?view=graph-rest-1.0)・[サイトパス](https://learn.microsoft.com/en-us/graph/api/site-getbypath?view=graph-rest-1.0)・[ライブラリ](https://learn.microsoft.com/en-us/graph/api/drive-list?view=graph-rest-1.0)・[子項目](https://learn.microsoft.com/en-us/graph/api/driveitem-list-children?view=graph-rest-1.0)

## 操作とサービス上の制約

- **閲覧** — ツリーの矢印は展開・折りたたみ、名前はその場所の表示です。API のページ単位で並べ替え、前後に移動できます。スマートフォンでは「フォルダー」ボタンでメニューを開けます。ファイル名と ↗ は Microsoft で開き、⧉ は公式 URL をコピーします。
- **Teams** — 所属チーム下のアクセス可能なチャネルを取得します。共有チャネルは返された参照からホストチームを識別します。別テナントで所属外のチャネル、プロビジョニング前の保存先、一部の特殊名のチャネルは Graph で取得できない場合があります。チャネルの検索範囲はこのセッションで開いたチャネルの保存先です。「すべて」や「SharePoint」では Microsoft Search が返した Teams のファイルも見つかる場合があります。
- **SharePoint** — フォロー中のサイト、名前によるサイト検索、サイト URL の手動登録を利用できます。サイトの自動検出には、検索インデックス、利用者の権限、組織の設定による制約があります。手動追加には `https://組織.sharepoint.com/sites/サイト名` のようなサイト URL、またはサイトのパスが分かるライブラリ・ページ URL を使います。フォルダーを手動一覧へ追加するには、目的のフォルダーを開き「現在のフォルダーを追加」を選択します。
- **OneDrive** — 法人・学校では、OneDrive 範囲に自分のドライブの URL を使用します。個人アカウントでは OneDrive の閲覧と DriveItem 検索を提供します。「OneDrive（共有を含む）」は DriveItem 検索が返す共有候補も表示します。Microsoft Search の候補や既存の OneDrive ショートカットからも、実際にアクセスできる範囲で開けます。既存ショートカットの対象を開く際は対象の Drive ID と Item ID を使用します。専用の共有一覧には、廃止対象の `sharedWithMe` と書き込み権限を求める Shares API の制約があります。必要に応じて OneDrive 公式画面の「共有」を利用してください。
- **検索** — 法人は Microsoft Search の KeyQL、個人 OneDrive は DriveItem 検索を使用します。部分一致・完全一致、種類、拡張子、更新日の範囲は、取得した候補の項目情報でも確認します。部分一致は任意の文字列が全件ヒットする保証がなく、検索インデックスへの反映にも時間差があります。本文を含む検索の一致判定は Microsoft が行い、一致条件は画面で無効になります。更新日の範囲は UTC で両端を含みます。フィルターで全件が除外されたページも、次ページがあれば移動できます。
- **検索結果から復元** — 対象の親を ID で逆にたどります。SharePoint サイト、ライブラリ、自分の OneDrive、確認済みの Teams チャネルを使用して経路を復元します。検索結果に Teams と SharePoint の経路が判明しているときは、追加の Teams 経路ボタンが表示されます。権限不足などで上位を特定できない場合は、実際に取得できた部分と公式 URL を案内します。結果の名前・サイト名・パスの表示は Graph から返るメタデータに依存します。
- **保存** — お気に入り・最近閲覧・手動追加は初期設定ではメモリのみです。「設定」で利用者が保存を有効にすると、そのアカウントに限って ID と表示名をブラウザーに保存します。保存項目を開くたび Graph に問い合わせます。同じアカウントで再ログインすると、前回展開していたツリーと選択中のフォルダーを、同じブラウザーで復元します。展開状態はパスを識別するキー、ページ位置、選択中のキーで保存し、一覧は Graph から再取得します。検索から一時的に復元した場所、検索語で絞り込んだサイト一覧、移動や権限変更で取得できない場所は復元されない場合があります。設定では保存した一覧と展開状態を一括削除でき、外観を端末設定・ライト・ダークから選べます。

公式仕様：[Microsoft Search のファイル検索](https://learn.microsoft.com/en-us/graph/search-concept-files)・[KeyQL](https://learn.microsoft.com/en-us/sharepoint/dev/general-development/keyword-query-language-kql-syntax-reference)・[DriveItem 検索](https://learn.microsoft.com/en-us/graph/api/driveitem-search?view=graph-rest-1.0)・[共有一覧 API の廃止](https://learn.microsoft.com/en-us/graph/api/drive-sharedwithme?view=graph-rest-1.0)・[Shares API のアクセス許可](https://learn.microsoft.com/en-us/graph/api/shares-get?view=graph-rest-1.0)

## セキュリティと構成

- `graph.js` のサービスアダプターと `app.js` の表示を分離しています。アダプターは階層、ページカーソル、項目メタデータを返します。将来のストレージ追加時にはアダプターを注入できます。
- カウンターと Microsoft Graph は別々のクライアント処理です。カウンターは固定の `app` クエリだけを送信し、本文・認証ヘッダー・Cookie・参照元を送信しません。Graph の情報を参照せず、失敗時は再試行せずに閲覧画面を維持します。
- MSAL Browser 4.27.0 を同梱し、読み込み時に SRI で照合します。既存の `C:/codex/m365url/dist/vendor` から取得し、同梱ライセンスを保持しています。同じタブで Microsoft から戻るため、MSAL 管理下のセッションストレージを使用します。アプリ独自のトークン保存や `localStorage` へのトークン保存は行いません。ログアウトとアカウント切り替えで MSAL のセッションを消去します。セッション失効や追加の本人確認が必要な場合は、アカウント切り替えから再ログインしてください。
- Graph のリクエストはブラウザーから Microsoft に直接送られます。ライブラリの配信とカウンター以外にアプリのサーバーを使用しません。Graph の URL とページリンクは HTTPS の Graph v1.0 に限定し、リダイレクトを拒否します。検索の POST は読み取り専用の `/search/query` です。
- ファイル名などは `textContent` で描画します。外部リンクは許可した Microsoft ドメインの HTTPS に限定し、`noopener noreferrer` を付与します。CSP でスクリプトは同一オリジンに、通信とフレームは必要な宛先に制限し、本文スニペットは画面状態・保存対象から除外します。標準の Microsoft 商用クラウドのドメインを対象としています。
- 取得済み一覧のキャッシュはアカウント識別子と階層・ページを含むキーで管理します。有効期間は 60 秒、LRU 上限は 100 ページです。ページ取得の重複を抑止し、更新時に現在の階層を無効化します。展開中の表示と経路復元に必要なメタデータはメモリに保持します。ログアウト、切り替え、ページ終了で画面状態とキャッシュを破棄します。
- Graph 応答の待機は 15 秒でタイムアウトします。401 はトークン更新を一度試し、429 と一時的な 5xx では最大 3 回の呼び出しに制限します。429 の `Retry-After` が 15 秒を超える場合は自動再試行を行わず、待機を案内します。

公式資料：[MSAL と認証コードフロー](https://learn.microsoft.com/en-us/entra/identity-platform/msal-authentication-flows)・[MSAL Browser 変更履歴](https://github.com/AzureAD/microsoft-authentication-library-for-js/blob/dev/lib/msal-browser/CHANGELOG.md)・[Graph ページ処理](https://learn.microsoft.com/en-us/graph/paging)・[Graph のスロットリング](https://learn.microsoft.com/en-us/graph/throttling)

## さくらのレンタルサーバーへの公開

1. 公開用 `Monja-Cloud-Explorer-1.0.10.zip` を手元で解凍します。新規設置では Entra ID 設定後に展開物の `config.js` を編集します。更新時は既存の Client ID と `allowPersonal` を引き継ぐため、公開中の `config.js` を保持し、ZIP 内の空の設定で上書きしないでください。
2. サーバーコントロールパネルで `first-success.com` の既存の公開フォルダーを確認します。その直下の `portfolio/cloud-explorer/` に展開物を SFTP またはファイルマネージャーで配置します。既存の WordPress ルートや他のアプリのファイルを上書きせず、今回のディレクトリだけを対象にします。
入口は `index.html` です。互換用の `index.htm` を以前の版で配置した場合は、今回のアプリのディレクトリから取り除いてください。

3. 前版の専用 `counter.php` をすでに配置した場合は、今回のアプリのディレクトリから当該ファイルを取り除きます。共通 API のファイルはそのまま使用します。
4. HTTPS で配置先を開き、JS/CSS、ログインとログアウト、Graph 権限、アクセス数を確認します。アプリの公開ページをロードしたときに一度だけ共通 API へ POST します。認証の戻り先 `auth.html` と、認証直後のアプリへの復帰では加算しません。現行の共通 API は `cloud-explorer` の試験 POST を受理し、HTTP 200 と件数を返しました。現時点で共通 API 側の追加設定は不要です。カウントを取得できない場合は `ACCESS: --` と表示されます。
5. 本番の疎通確認は [実環境での受け入れ項目](TESTING.md)に従って行います。アプリの公開予定先は [Monja Cloud Explorer](https://first-success.com/portfolio/cloud-explorer/) です。

公式手順：[さくらの基本仕様](https://help.sakura.ad.jp/rs/2251/?article_page=1)・[ファイルマネージャー](https://help.sakura.ad.jp/rs/2195/)

## 既存 Monja シリーズの参照

`C:/codex/copilot-url/index.html`（もんじゃ生成AIプロンプト共有サイト）と `C:/codex/portfolio-top-page/index.html`（ポートフォリオトップ）の共通カウンターを参照しました。既存仕様に従い、`https://first-success.com/api/counter.php?app=cloud-explorer` に本文なしで POST します。`Content-Type` の指定はありません。応答 JSON の `count` が非負の安全な整数で、任意項目の `app` が存在する場合は `cloud-explorer` と一致すると、その件数を現在の言語の桁区切りで表示します。加算は共通 API 側で行います。

## 開発

開発時のみ Node.js 22 以降と Python 3.9 以降を使用します。依存パッケージのインストールなしでモックを起動できます。

```powershell
npm.cmd test
python tests/preview.py
python tests/package.py
```

`tests/package.py` は公開対象を許可リストで選び、ZIP を生成・検査します。Git に入れるのはソースとドキュメントです。ブラウザーのデータ、開発用ファイル、テスト、ZIP、SQLite、設定済み Client ID を外部へ含めないように管理してください。

