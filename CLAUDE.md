# Tools28 - Revit Add-in 開発ガイド (Claude Code用)

> 現在の作業状況 → **STATUS.md** / TODOリスト → **TASKS.md** / 開発知見 → **Docs/DEVLOG.md**
> 開発体制（Claude／CI／ローカル自動ビルドの分担）の仕様 → **Docs/DEV-ENVIRONMENT.md**

## コミットメッセージのルール
- **コミットメッセージは必ず日本語で書くこと**
- 1行目: 変更内容の要約（日本語、50文字以内目安）
- 例: `通知メッセージを日本語化`, `梁天端色分け機能を追加`, `ビルドスクリプトの権限エラーを修正`

## ⚠️ 多言語化ルール（必須）
- **新機能の追加・既存機能の改善時は、必ず3言語（JP/US/CN）を同時に対応すること**
- UI上に表示される全ての文字列（ボタン名、ツールチップ、ダイアログテキスト、エラーメッセージ、TaskDialog等）は `Loc.S("Key")` を使用し、ハードコードされた日本語文字列を書かない
- 翻訳エントリは `Localization/StringsJP.cs`, `StringsEN.cs`, `StringsCN.cs` の3ファイルに同じキーで同時追加
- リボンボタン追加時は `_buttonTextKeys` / `_buttonTipKeys` へのマッピング追加も忘れないこと
- 詳細は「新機能追加手順 > 2. 多言語リソースの追加」を参照

## ⚠️ 文字列の3分類（多言語化する / しない の判断基準）

**多言語化の前に必ずこの分類を確認すること。** 分類を誤ると、モデル内の既存要素を
見つけられなくなり、重複作成や更新失敗といった実害が出る。

| 分類 | 定義 | 扱い | 例 |
|--|--|--|--|
| **A. UI 表示のみ** | アドインの画面に出るだけで、モデルには残らない | `Loc.S(key)`（アドインの言語設定に追従） | ボタン名、ダイアログ、ツールチップ、エラーメッセージ、**トランザクション名** |
| **B. モデルに保存されるが検索キーではない** | モデルに残り他者も見るが、再実行時に名前で探さない | `Loc.S(key, RevitUiLanguage.Resolve(...))`（**Revit 本体の UI 言語**に追従） | 新規シート名、中央同期のコメント |
| **C. モデルに保存され、検索キーになる** | 再実行時に「この名前の要素があるか」を探すのに使う | **絶対に多言語化しない（日本語固定）** | フィルタ名、凡例ビュー名、共有パラメータ名、集計表/シート名、ワークセット名、Excel ヘッダー |

### B を Revit 本体の言語に合わせる理由
カテゴリ名・既定ビュー名など、モデル内で Revit 自身が生成する文字列は Revit の UI 言語に従う。
アドインが作る「モデルに残る名前」もそれに揃えないと、同じモデル内で言語が混在する。
`Localization/RevitUiLanguage.cs` の `Resolve()` で `LanguageType` → JP/US/CN に変換する。

```csharp
// シート名など、モデルに保存される文字列
string modelLang = RevitUiLanguage.Resolve(commandData.Application);
string sheetName = string.Format(Loc.S("Sheet.NewSheetName", modelLang), sheetNumber);
```

### C に該当する既存の定数（多言語化禁止）
これらは `FindXxxByName` 等で既存要素を検索するキーになっている。変更・多言語化すると
別言語環境で再実行したときに既存要素を発見できず、重複作成や削除漏れを起こす。

- `Commands/BeamTopLevel/`, `Commands/BeamUnderLevel/` — `ParameterManager.Param*`（共有パラメータ名）、
  `FilterManager.FilterPrefix` / `ErrorFilterName`、`LegendManager.LegendViewName`（階ごとの凡例名 `GetLegendViewName()` = `梁天端色分け凡例_<表記する文字>`。凡例ビュー／旧版は製図ビュー）、
  `FilterManager.ColorTypePrefix`（`梁天端色_` / `梁下端色_`：レベル差ごとの色を保存する塗潰し領域タイプ。`Commands/BeamCommon/BeamLevelColors.cs`）
- `Commands/FormworkCalculator/` — `FormworkParameterManager.Param*` / `*Label`、
  `ScheduleCreator.ScheduleName`、`FormworkSheetCreator.SheetName`、`FormworkVisualizer.AnalysisViewName` 系、
  ワークセット名 `28Tools_型枠`、非表示フィルタ `FormworkVisualizer.HideAllFilterName`（`28T_型枠_全非表示`）、
  型枠パネルのファミリ名・パラメータ名 `FormworkPanelFamily.*`（`28T_型枠パネル_鉛直` / `28T_型枠パネル_水平` /
  `28T_型枠_幅` / `28T_型枠_高さ` / `28T_型枠_奥行`）、面キー・手動編集の印 `FormworkParameterManager.ParamFaceKey` / `ParamEdited`
- `Commands/FireProtection/` — `LegendManager.LegendViewName`、`FilledRegionCreator.TypePrefix`
- `Commands/Room3DColor/` — `RoomColorLegendManager.TypePrefix`、DirectShape の識別マーカー、
  `RoomSolidGenerator.DefaultViewName` / `DefaultWorksetName` / `LegendViewName`（既定のビュー名・ワークセット名・凡例名）
- `Commands/ExcelExportImport/` — `ExportSettingsExcelReader` の `"要素ID"` / `"カテゴリ"`、
  `ParameterHeaderMarker.*`（書き出した Excel を読み戻すときの目印）、
  `ParameterIdSheet.SheetName`（`Tools28_ParamIds`：列→パラメータ識別番号の隠しシート）とその見出し
- `Commands/GenericModelMerge/` — 生成した DirectShape の識別マーカー
  `ApplicationId = "Tools28"` / `ApplicationDataId = "GenericModelMerge"`
- `Commands/PrintHiddenText/` — `PrintHiddenTextService.Keyword`（`非表示`：印刷・PDF で隠すテキスト・寸法のタイプ名／詳細線分の線種名を見分ける文字列）、
  `PrintHiddenTextService.PanelParamName`（`幅数値表示`：出力の間だけ 0 にするカーテンパネルのタイプパラメータ名）
- `Commands/FloorSeam/` — `FloorSeamLineService.LineStyleName`（`28T_床境目消し`：旧方式（v2.9 開発中）で境目に重ねた白い詳細線の線種名。
  残っている線を見つけて削除するために使う）

**新しく C に該当する定数を追加する場合は、この一覧にも追記すること。**

## プロジェクト概要
- **名前**: Tools28
- **種類**: Autodesk Revit アドイン (C# / .NET Framework 4.8)
- **対応バージョン**: Revit 2021, 2022, 2023, 2024, 2025, 2026
- **名前空間**: `Tools28`
- **アセンブリ名**: `Tools28`
- **プロジェクトファイル**: `Tools28.csproj` (SDK-style, マルチバージョン対応)

## リポジトリ構成

```
Revit-Add-ins/
├── Application.cs              # メインアプリ (IExternalApplication) - リボンUI構築
├── Tools28.csproj              # SDK-style マルチバージョン対応プロジェクトファイル
├── dev-config.json             # 開発設定（開発用Revitバージョン指定）
├── .claude/
│   └── settings.json           # Claude Code設定 (push前自動rebase hook等)
├── Commands/                   # 機能コマンド群
│   ├── GridBubble/             # 通り芯・レベルの符号表示切替
│   ├── SheetCreation/          # シート一括作成 (WPFダイアログ付き)
│   ├── ViewCopy/               # 3Dビュー視点合わせ（ViewSettingMatchCommandBase: ビュー設定の「〜合わせ」1ボタン化の共通部分）
│   ├── SectionBoxCopy/         # 切断ボックス合わせ
│   ├── ViewportPosition/       # ビューポート位置合わせ (MA と同じ操作・自動マッチング)
│   ├── CropBoxCopy/            # トリミング領域合わせ
│   ├── BeamTopLevel/           # 梁天端レベル色分け (平面ビュー)
│   └── LanguageSwitch/         # 言語切替・バージョン情報・マニュアル
├── Localization/               # 多言語リソース
│   ├── Loc.cs                  # 多言語マネージャー (静的クラス)
│   ├── StringsJP.cs            # 日本語文字列辞書
│   ├── StringsEN.cs            # 英語文字列辞書
│   └── StringsCN.cs            # 中国語（簡体字）文字列辞書
├── Resources/Icons/            # 32x32アイコン (12個)
├── Properties/                 # AssemblyInfo.cs
├── Packages/                   # .addin マニフェスト (バージョン別)
│   └── 2021/ ~ 2026/28Tools/Tools28.addin
├── Installer/
│   └── 28Tools.iss             # 全バージョン一括インストーラ定義 (Inno Setup 6)
├── .github/workflows/          # GitHub Actions
│   ├── build-and-release.yml   #   タグ push or 手動実行でインストーラ exe 生成
│   ├── auto-merge-claude.yml   #   claude/* ブランチの自動PR・マージ
│   └── deploy-pages.yml        #   Docs/ を GitHub Pages にデプロイ
├── Dist/                       # インストーラ出力先 (git管理外)
├── QuickBuild.ps1              # 高速ビルド＆デプロイ（開発用）
├── BuildAll.ps1                # 全バージョン一括ビルド（リリース用）
├── GenerateAddins.ps1          # .addinマニフェスト生成
├── CreatePackages.ps1          # インストーラ作成 (ローカル, ISCC 使用)
├── Renderer/                   # リアルタイムレンダリングの描画プログラム（C++ / Vulkan レイトレーシング、別 exe。README.md 参照）
├── Docs/                       # GitHub Pages (ワークフロー図等)
│   ├── workflow-diagram.html   #   開発ワークフロー図
│   └── icons/workflow/         #   ワークフロー図用アイコン
├── Deploy-For-Testing.ps1      # テスト用デプロイ（手動）
├── DEVELOPMENT.md              # 開発者ガイド（詳細手順）
└── CLAUDE.md                   # このファイル
```

## ビルド

### ターゲットフレームワーク (SDK-style csproj)
- **Revit 2021-2024**: `net48` (.NET Framework 4.8)
- **Revit 2025-2026**: `net8.0-windows` (.NET 8)

### 条件付きコンパイルシンボル
`REVIT2021`, `REVIT2022`, `REVIT2023`, `REVIT2024`, `REVIT2025`, `REVIT2026`

### ビルドコマンド
```powershell
# 全バージョン
.\BuildAll.ps1

# 特定バージョン
msbuild Tools28.csproj /p:Configuration=Release /p:RevitVersion=2024
```

### 出力先
`bin\Release\Revit{VERSION}\Tools28.dll`

### Claude の開発環境でのコンパイル確認（Linux）
- `scripts/compile-check/run.sh`（引数なしで Revit 2021〜2026 すべて。`run.sh 2022 2024` で指定）。アドイン全体を各版の API でコンパイルする
- dotnet が無ければ `apt-get install dotnet-sdk-8.0`。XAML は `gen_xaml_stub.py` が部品の定義だけを作って補う（XAML 自体の誤りは検査できない）
- **API の有無は版ごとに違うので、push 前に必ず全版で確認する**（2021/2024/2026 だけ試して 2022 で失敗した前例あり）
- ⚠ **WPF と Revit の同名クラスの衝突（`Binding` など）は Linux では見つからない**。WPF 画面を新しく作った・大きく変えたときは
  `build/<名前>` ブランチへ push して Windows CI のビルドも通す（詳細は `Docs/DEVLOG.md#DuplicateInstance`）

## 配布パッケージ

配布物は **全6バージョン入りのインストーラ `28Tools_Setup_v<VERSION>.exe` 1 本**（Inno Setup 6・署名なし）。
v2.6 でバージョン別 ZIP（install.bat / uninstall.bat / README.txt 同梱）から切り替えた。

- 定義: `Installer/28Tools.iss`（UTF-8 BOM 付きで保存すること）
- インストール先: `C:\ProgramData\Autodesk\Revit\Addins\<ver>\Tools28.addin` と `...\<ver>\28Tools\*.dll`
- インストールする Revit は画面のチェックボックスで選ぶ（インストール済みの Revit に既定でチェック）
- Revit 起動中はインストールを止め、終了を求める（再試行／キャンセル）
- アンインストールは Windows の「設定 > アプリ」から（全バージョン分を削除）
- ⚠ `AppId`（GUID）は絶対に変更しない。変えると旧版と別アプリ扱いになり二重登録される
- 中国語の画面は Inno Setup 6.5 以降の `ChineseSimplified.isl` を使う。無いコンパイラでは日英のみで作る
- サイレントインストール: `28Tools_Setup_v2.6.exe /VERYSILENT /TASKS="rvt2024,rvt2025"`

### インストーラ作成手順（ローカル）
```powershell
# 1. 全バージョンをビルド
.\BuildAll.ps1

# 2. インストーラを作成 (Inno Setup 6 の ISCC.exe が必要)
.\CreatePackages.ps1 -Version "2.6"

# 出力先: .\Dist\28Tools_Setup_v2.6.exe
```

リリース物は CI（`build-and-release.yml` の `installer` ジョブ）が作る。
`build/*` ブランチのテストビルドでも exe が Artifacts（`28Tools_Setup`）に出るので、リリース前に実機で試せる。

### ⚠️ リリース時の配布パッケージ更新チェックリスト

**新機能の追加やバージョン番号の変更時は、以下のファイルを必ず更新すること：**

1. **`Localization/StringsJP.cs`, `StringsEN.cs`, `StringsCN.cs`** (3ファイル同時)
   - 新機能のUI文字列（ボタン名、ツールチップ、ダイアログ文字列、エラーメッセージ等）
   - 3ファイル全てに同じキーを追加（キー不一致は禁止）

2. **`Docs/features.json`**（Release body は**自動生成**）
   - Release body の「⭐新機能」「全機能一覧」は `scripts/generate-release-body.py` が
     `Docs/features.json` から生成する。**workflow ファイルを手で編集する必要はない**
   - 新機能のエントリに `added_in` をそのリリースバージョンで入れておくこと（詳細は「6. features.json に追加」）
   - 確認: `python3 scripts/generate-release-body.py --version 2.5 --features Docs/features.json`

3. **`Application.cs`**
   - リボンに新しいボタンを登録
   - `_buttonTextKeys` / `_buttonTipKeys` にマッピングを追加（言語切替時の動的更新用）

### バージョン番号の反映は CI が行う

`Properties/AssemblyInfo.cs` は `GenerateAssemblyInfo=false` のため MSBuild の
`/p:Version` が効かない。そのため **`build-and-release.yml` の `version` ジョブで
バージョンを1回だけ決め、`build` ジョブが `Stamp version into sources` ステップで
AssemblyInfo.cs に書き込む**。インストーラのバージョンは `installer` ジョブが
`ISCC /DAppVersion=<version>` で渡す（`.iss` を書き換える必要はない）。

- リポジトリ上の `AssemblyInfo.cs` の値はローカルビルド用。リリース物には CI の値が入る
- 反映に失敗した場合はビルドが失敗する（取り残し防止のガードあり）
- `scripts/check-expiry.py` が有効期限を検査する。残り30日以下でビルド失敗、180日以下で警告

### 未リリースのまま added_in が進んだ場合

`scripts/generate-release-body.py` は既定では `added_in == --version` の完全一致でしか
⭐新機能を付けない。バージョンを飛ばしてリリースすると途中の機能が本文に載らないため、
`--since <前回リリース>` を渡す（CI は直近のタグから自動判定し、
手動実行時は `since` 入力で上書きできる）。

```bash
# 手元確認: 前回 2.1 → 今回 2.5 の場合
python3 scripts/generate-release-body.py --version 2.5 --since 2.1 --features Docs/features.json
```

## 開発ワークフロー

```powershell
# 日常開発サイクル
.\QuickBuild.ps1  # Revit 2022でビルド→デプロイ → Revit起動してテスト

# リリース準備
.\BuildAll.ps1
.\CreatePackages.ps1 -Version "1.1"
git add .
git commit -m "機能追加"   # ← commit と push は別々の Bash 呼び出しで！
git push -u origin claude/branch-name
```

## 新機能追加手順

### 1. コマンドクラスの作成

```csharp
// Commands/FeatureName/FeatureNameCommand.cs
using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.UI;

namespace Tools28.Commands.FeatureName
{
    [Transaction(TransactionMode.Manual)]
    public class FeatureNameCommand : IExternalCommand
    {
        public Result Execute(
            ExternalCommandData commandData,
            ref string message,
            ElementSet elements)
        {
            // 実装
            return Result.Succeeded;
        }
    }
}
```

### 2. 多言語リソースの追加（必須）

3ファイル全てに同じキーを追加する（キーの不一致は禁止）：

```csharp
// Localization/StringsJP.cs
{ "FeatureName.Title", "機能名タイトル" },
{ "FeatureName.Description", "機能の説明文" },

// Localization/StringsEN.cs
{ "FeatureName.Title", "Feature Name Title" },
{ "FeatureName.Description", "Description of the feature" },

// Localization/StringsCN.cs
{ "FeatureName.Title", "功能名称标题" },
{ "FeatureName.Description", "功能说明" },
```

キー命名規則:
- リボンボタン: `Ribbon.FeatureName.ButtonName` / `Ribbon.FeatureName.ButtonName.Tip`
- パネル名: `Ribbon.Panel.PanelName`
- ダイアログ: `FeatureName.Title`, `FeatureName.LabelX`
- 共通: `Common.OK`, `Common.Cancel` 等は既存を再利用

コード内の文字列は `Loc.S()` で置換:
```csharp
btn.ToolTip = Loc.S("Ribbon.FeatureName.Tip");
TaskDialog.Show(Loc.S("Common.Error"), Loc.S("FeatureName.SelectPrompt"));
```

WPFダイアログがある場合は `ApplyLocalization()` をコンストラクタで呼び出す:
```csharp
private void ApplyLocalization()
{
    this.Title = Loc.S("FeatureName.Title");
    labelX.Text = Loc.S("FeatureName.LabelX");
    btnOK.Content = Loc.S("Common.OK");
    btnCancel.Content = Loc.S("Common.Cancel");
}
```

### 3. リボンへの登録

```csharp
PushButton btn = panel.AddItem(new PushButtonData(
    "FeatureName",
    Loc.S("Ribbon.FeatureName.Button"),
    assemblyPath,
    "Tools28.Commands.FeatureName.FeatureNameCommand"
)) as PushButton;
btn.ToolTip = Loc.S("Ribbon.FeatureName.Button.Tip");

// 言語切替時の動的更新用マッピングに追加
_buttons["FeatureName"] = btn;
_buttonTextKeys["FeatureName"] = "Ribbon.FeatureName.Button";
_buttonTipKeys["FeatureName"] = "Ribbon.FeatureName.Button.Tip";
```

### 4. アイコンの追加（オプション）

```xml
<ItemGroup>
  <Resource Include="Resources\Icons\FeatureName.png" />
</ItemGroup>
```

※ SDK-style csproj のため `.cs` ファイルは自動認識される（`<Compile Include>` は不要）

### 5. マニュアルの作成

`Docs/Features/FeatureName.md` を作成する（日本語）。

- 文章は最小限にし、「どこをクリックすると何ができるか」を**画面のスクショ**で見せる（サイトの方針。文字数は増やさない）
- スクショは `Docs/Features/images/<FeatureName>/` に置き、`![説明](./images/<FeatureName>/01-xxx.png)` と書く。
  撮り方・ファイル名の決まりは `Docs/Features/images/README.md`。画像がまだ無い枠はサイトでは自動で非表示になる

### 6. features.json に追加（必須）

`Docs/features.json` の `features` 配列に1エントリ追加する。**これを忘れると配布サイトのカードが追加されない。**

```json
{
  "id": "FeatureName",
  "category": "structure",
  "icon": "icons/features/feature_name.png",
  "manual": "Features/FeatureName.md",
  "added_in": "2.2",
  "names": {
    "ja": "機能名（日本語）",
    "en": "Feature Name",
    "zh": "功能名称"
  }
}
```

**`added_in` はそのリリースバージョンを入れる（例: `"2.2"`）。**  
これにより、そのバージョンのリリース本文に「⭐新機能」として自動掲載される。

**カテゴリ ID 一覧**（追加可能、変更・削除は禁止）:

| ID | 日本語名 |
|--|--|
| `grid` | 通り芯・レベル |
| `sheet` | シート |
| `view` | ビュー |
| `annotation` | 注釈・詳細 |
| `structure` | 構造 |
| `data` | データ連携 |
| `settings` | 設定 |

## 外部参照

- **マニュアル**: https://28tools.com/addins.html
- **配布サイト**: https://28yu.github.io/28tools-download/
- **リポジトリ**: https://github.com/28yu/Revit-Add-ins

## CI/CD (GitHub Actions)

### 自動リリース
- `release/v*` ブランチ push → 全6バージョンビルド → インストーラ exe 作成 → GitHub Releases
- ⚠️ Release は **下書き（Draft）** で作られる。exe を実機でダウンロードして SmartScreen の警告を確認し、
  誤検知なら Microsoft に報告（https://www.microsoft.com/wdsi/filesubmission）してから、
  **Revit-Add-ins と 28tools-download の両方**のリリース画面で「Publish release」を押して公開する。
  サイトのボタンは公開済みの最新リリースを読むため、公開するまでサイトには反映されない
- **公開は Claude からもできる**（`publish-release.yml`）: ユーザーが実機確認を終えて「公開して」と言ったら、
  `git push origin origin/main:refs/heads/publish/v<VERSION>` を実行する。ワークフローが両リポジトリの下書きと
  exe の有無を確認してから両方を公開し、合図のブランチを削除する（Claude はリリース編集 API が 403 のため代行させる）。
  手動なら Actions →「リリースの公開」→ Run workflow。公開後はサイト側の待機ブランチを `claude/*` へ push する
- **改善・修正の説明は `Docs/ReleaseNotes/v<VERSION>.md` に書く**（2026-10-29〜）。下書きを作るときと公開するときに
  `scripts/insert-release-notes.py` が本文の「… 対応」の行の下へ自動で差し込む（公開時は最新の内容で置き換える）。
  **運営者が GitHub の画面で本文を編集する必要はない**。自動生成の本文は `features.json` の新機能しか載せないので、改善・修正は必ずここに書く
- **パッチ版（例: 2.7.1）も同じ手順**で出せる（`release/v2.7.1` → `publish/v2.7.1`）。修正内容は上の `Docs/ReleaseNotes/v2.7.1.md` に書く
- タグ push (`v*`) でも同様
- GitHub → Actions → "Build and Release" → Run workflow で手動実行可能

### 自動マージ (`claude/**` ブランチ)
- `claude/` で始まるブランチを push → main へ squash merge → ブランチ削除（PR不要）
- push 前の rebase は PreToolUse hook で自動実行（`.claude/settings.json`）
- **⚠️ commit と push は必ず別の Bash 呼び出しで実行すること**

### テストビルド
- `build/test2` ブランチを push → ビルドのみ、リリースなし（`build/test` は 403 になるため `test2` を使う）

### AutoBuild（バックグラウンド自動ビルド）
- **起動方法**: `StartAutoBuild.vbs` をダブルクリック → UAC「はい」
- **動作**: 30秒間隔で `origin/main` を監視 → 変更検知 → pull → ビルド → デプロイ → 通知
- **ファイル構成**: `StartAutoBuild.vbs`（管理者昇格）/ `AutoBuild.ps1`（監視ループ）/ `AutoBuild.log`
- **再起動**: `powershell -ExecutionPolicy Bypass -File .\RestartAutoBuild.ps1`（UAC で「はい」）
  - ⚠️ **リポジトリのフォルダで実行すること**（`.\` は現在のフォルダを指すため）
  - ⚠️ 既知の問題: 「停止だけして起動に失敗」しても画面に残らず気づけないことがある。
    実行後は AutoBuild が生きているか確認する（詳細は `Docs/DEVLOG.md#AutoBuild 開発知見`）
  - 停止＋再起動を1コマンドで実行。手動の場合はタスクマネージャーで `powershell.exe` を終了 → `StartAutoBuild.vbs` を再実行
  - **⚠️ `AutoBuild.ps1` 自体を変更した場合は、この再起動をしないと新ロジックが反映されない**（起動中プロセスは旧スクリプトをメモリ実行中のため）

#### Revit 起動中でもビルドは通る（Revit 再起動で反映）
- デプロイ先の DLL は起動中の Revit がロックしているが、**旧 DLL を `*.old` にリネームして退避 →
  新 DLL を配置**するため、デプロイは失敗しない。**Revit を再起動すれば反映される**
- 実装は `DeployHelpers.ps1`（`QuickBuild.ps1` / `AutoBuild.ps1` から dot-source）
- **全バージョン（2021〜2026）共通**。配置先・保留先はバージョン別に分かれており、
  起動判定も `Test-RevitRunning -RevitVersion 20XX`（プロセスの実行ファイルパスで判別）で
  バージョン単位に行うため、他バージョンの Revit が開いていても影響を受けない
- リネームもできなかった場合は `%ProgramData%\Tools28\PendingDeploy\{ver}\` に保留され、
  Revit を終了したタイミングで `AutoBuild.ps1` が自動適用する
- 通知メッセージは状態に応じて出し分ける（`AutoBuild.messages.json`）:
  - そのまま反映済み / Revit を再起動してください / Revit 終了後に自動適用されます
- ⚠️ `QuickBuild.ps1` が出す `DEPLOY_STATUS=` マーカーは **`Write-Output`** で出すこと
  （`Write-Host` は情報ストリームなので呼び出し元で拾えない）

#### AutoBuild の対象 Revit バージョン
- **デフォルト**: `dev-config.json` の `defaultRevitVersion`（通常 **2022**）。指示がなければ常にこれでビルドする
- **一時的にバージョンを指定する方法**: コミットの **1行目（件名）** に `[build:XXXX]` マーカーを入れる。
  そのコミットのビルドだけ指定バージョンになり、次回以降はデフォルト（2022）に自動で戻る
  - `[build:2024]` → Revit 2024
  - `[build:2024,2025]` → Revit 2024 と 2025
  - `[build:all]` → 全バージョン（2021〜2026）
- **⚠️ マーカーは必ずコミット件名（1行目）に書くこと**。`claude/**` の自動マージは squash 時に
  **件名のみ**を `main` に残すため（`auto-merge-claude.yml`）、本文に書くと `main` に伝わらず無効になる
- **Claude への運用ルール**: ユーザーが「今回は Revit20XX でオートビルドして」等と指示したら、
  **その回の最後のコミットの件名末尾**に対応するマーカーを付ける（例: `エクスポート改善　[build:2024]`）。
  複数コミットを積む場合、`origin/main` に反映されるのは push の HEAD コミット件名なので、
  **HEAD となる最後のコミット件名**にマーカーを入れること。指示がなければマーカーは付けない

### ⚠️ ローカルでの pull 失敗に注意
- ローカルに未コミット変更があると `git pull` がエラーで中止される
- pull 後は `git log --oneline -3` で期待するコミットが反映されたか確認する
- 対処: `git stash` → `git pull origin main` → `git stash pop`

## GitHub Pages (Docs/)

- **URL**: `https://28yu.github.io/Revit-Add-ins/`
- **ワークフロー図**: `Docs/workflow-diagram.html`

## 注意事項

- Revit API は NuGet パッケージ経由で取得 (`Nice3point.Revit.Api.RevitAPI` / `RevitAPIUI`)
- トランザクションは `TransactionMode.Manual` を使用
- デバッグログは `C:\temp\Tools28_debug.txt` に出力
- WPFダイアログを使用するコマンドは XAML + コードビハインドで構成
- **モデルを開いていなくても使うボタン**（設定系など）は `PushButtonData.AvailabilityClassName = AlwaysAvailable.ClassName` を指定する。
  指定しないと Revit がモデル未オープン時にボタンを無効にする。モデルを使うコマンドには付けない（`CommandAvailability.cs`）

## Revit API の既知の制限事項

- **ラインワークツール (Linework Tool) のオーバーライドは API で取得・設定不可**（`PostCommand` での起動だけ可。画面操作で自動化する試作が `Commands/FloorSeam/LineworkClicker.cs`）— 詳細は `DEVELOPMENT.md` 参照

## 実装済み機能

| 機能 | コード構成 | 詳細設計 |
|------|----------|---------|
| BeamUnderLevel（梁下端色分け） | `Commands/BeamUnderLevel/` | `Docs/DEVLOG.md#BeamUnderLevel` |
| BeamTopLevel（梁天端色分け） | `Commands/BeamTopLevel/` | `Docs/DEVLOG.md#BeamTopLevel` |
| RoomTagCreator（部屋タグ自動配置） | `Commands/RoomTagCreator/` | `Docs/DEVLOG.md#RoomTagCreator` |
| Room3DColor（部屋3D色分け） | `Commands/Room3DColor/` | `Docs/DEVLOG.md#Room3DColor` |
| FilledRegionSplitMerge（塗潰し領域分割統合） | `Commands/FilledRegionSplitMerge/` | `Docs/DEVLOG.md#FilledRegionSplitMerge` |
| FillPatternIO（塗潰しパターン入出力/.pat） | `Commands/FillPatternIO/` | `Docs/DEVLOG.md#FillPatternIO` |
| LineMerge（直線まとめ/同一直線上の詳細線・モデル線を1本に。離れた線もつなぐ・線種は問わない・角度のある線はつながない。いちばん長い線を伸ばして残し他を削除。CAD は分解後の線のみ） | `Commands/LineMerge/` | `Docs/Features/LineMerge.md` |
| ExcelExportImport（Excel連携） | `Commands/ExcelExportImport/` | `Docs/DEVLOG.md#ExcelExportImport` |
| FireProtection（耐火被覆色分け） | `Commands/FireProtection/` | `Docs/DEVLOG.md#FireProtection` |
| FormworkCalculator（型枠数量算出） | `Commands/FormworkCalculator/` | `Docs/DEVLOG.md#FormworkCalculator` |
| ParameterCleanup（パラメータ整理/未使用削除） | `Commands/ParameterCleanup/` | `Docs/DEVLOG.md#ParameterCleanup` |
| ParameterValueReplace（パラメータ値の一括置換/値の削除） | `Commands/ParameterValueReplace/` | `Docs/Features/ParameterValueReplace.md` |
| ParameterValueMove（同名でグループ違いのパラメータ間の値の移動） | `Commands/ParameterValueReplace/`（Move 系） | `Docs/Features/ParameterValueMove.md` |
| FilterManagement（フィルタ整理/使用ビュー確認・名前変更・削除） | `Commands/FilterManagement/` | `Docs/Features/FilterManagement.md` |
| ViewTemplateManagement（テンプレート整理/使用ビュー確認・名前変更・削除） | `Commands/ViewTemplateManagement/` | `Docs/Features/ViewTemplateManagement.md` |
| DwgLayerTransfer（DWGレイヤ表示設定の移行/モデル間直接コピー） | `Commands/DwgLayerTransfer/` | `Docs/Features/DwgLayerTransfer.md` |
| LanguageSwitch / Localization（多言語UI） | `Commands/LanguageSwitch/` + `Localization/` | `Docs/DEVLOG.md#LocSystem` |
| AutoBackup（自動バックアップ/定期ローカル保存・クラウド同期） | `Commands/AutoBackup/` | `Docs/Features/AutoBackup.md` |
| GenericModelMerge（一般モデル化/複数要素の形状を1つにまとめる） | `Commands/GenericModelMerge/` | `Docs/Features/GenericModelMerge.md` |
| DuplicateInstance（重複要素整理/警告「同じ場所に同一のインスタンス」の要素を比較・削除） | `Commands/DuplicateInstance/` | `Docs/DEVLOG.md#DuplicateInstance`, `Docs/Features/DuplicateInstance.md` |
| FloorJoin / FloorSeamHide（床の一斉結合・解除／平面ビューで隣り合う床の境目をラインワークの自動クリックで非表示にする・元に戻す【試作】） | `Commands/FloorSeam/` | `Docs/DEVLOG.md#FloorSeam`, `Docs/Features/FloorJoin.md`, `Docs/Features/FloorSeamHide.md` |
| PrintHiddenText（印刷しない注釈/タイプ名に「非表示」を含むテキスト・寸法、線種名に「非表示」を含む詳細線分、カーテンパネルの「幅数値表示」に連動するネスト注釈を印刷・PDF・CAD（DWG/DXF/DGN/SAT）書き出しの間だけ自動で隠す。設定パネルのボタンで ON/OFF・既定 ON） | `Commands/PrintHiddenText/` | `Docs/Features/PrintHiddenText.md`, `Docs/DEVLOG.md#PrintHiddenText` |
| RealtimeRender（リアルタイムレンダリング/GPUレイトレーシング・ライブ同期・画像/360°/ビューア書き出し） | `Commands/RealtimeRender/` + `Renderer/` | `Docs/DEVLOG.md#RealtimeRender`, `Renderer/README.md` |

### リボンパネル構成（左から順）
1. **通り芯・レベル** — 符号表示切替（両方/左/右）
2. **シート** — シート一括作成
3. **ビュー** — ビューポート位置合わせ・トリミング領域合わせ・視点合わせ・切断ボックス合わせ（コピー／ペーストを1ボタンにまとめた「〜合わせ」。MA と同じ感覚の操作）、フィルタ整理（使用ビュー確認・名前変更・削除）、テンプレート整理（使用ビュー確認・名前変更・削除）、DWGレイヤ表示設定の移行（モデル間直接コピー）
4. **注釈・詳細** — 部屋タグ自動配置、部屋3D色分け、塗潰し領域 分割・統合、塗潰しパターン入出力、直線まとめ
5. **構造** — 梁下端色分け、梁天端色分け、耐火被覆色分け、型枠数量算出
6. **モデル** — 一般モデル化（3Dビュー内の複数カテゴリの形状を1つの一般モデル／.rfa にまとめる）、重複要素整理（警告「同じ場所に同一のインスタンスがあります」の要素をパラメータで見比べて不要な方を削除）、床の一斉結合（隣り合う床をまとめて結合・解除）、床の境目消し（平面ビューで境目の線を消す・元に戻す）
7. **レンダリング** — リアルタイムレンダリング（3Dビューを別ウィンドウの Tools28Render.exe で GPU レイトレーシング描画。ライブ同期・画像/360°/ビューア exe の書き出し）
8. **データ** — EXCELエクスポート、EXCELインポート
9. **パラメータ** — パラメータ整理（同名特定・値の有無確認・未使用削除）、値の一括置換（文字パラメータの値をモデル全体で置換・削除）、値の移動（同名でグループ違いのパラメータ間で要素ごとに移動）
10. **設定** — 自動バックアップ（定期ローカル保存・ワークシェア/クラウド中央同期）、言語切替（JP/US/CN）、バージョン情報、マニュアル、印刷非表示 ON/OFF（自動バックアップの右に大きいボタン。言語・バージョン情報・マニュアルは縦3つの小ボタン）

実装: `Application.cs` の `CreateGridLevelPanel()` 等、パネル別メソッドで構築

## 段階的な有償化戦略

| フェーズ | 内容 | 状態 |
|---------|------|------|
| Phase 1 | バージョン有効期限（`Licensing/ExpiryManager.cs`） | 実装済み (v2.1〜) |
| Phase 2 | ライセンスキー方式（`license.dat` + RSA署名） | 有償化時に実装 |
| Phase 3 | 機能の有償化階層（無料/Standard/Pro） | 有償化時に検討 |
| Phase 4 | 旧無料版ユーザーの自然移行（有効期限で解決） | Phase1依存 |

避けるべき対策: 難読化・オンライン認証サーバー・マシンロック（コスト・安定性リスクが大）

### ⚠️ 新バージョンリリース時の作業
1. `Licensing/ExpiryManager.cs` の `ExpiryDate` を **1年後** に更新
2. `Properties/AssemblyInfo.cs` のバージョン番号更新と同時に行う
3. リリースノートに有効期限を明記

## 多言語対応のよくあるバグパターン

### ❌ 最頻出バグ: ローカライゼーションキー名の不一致

**症状**: ダイアログにキー文字列がそのまま表示される（例: `Export.SelectCategory.Header`）

**原因**: `Loc.S("...")` に渡すキー名が辞書に存在しない（フォールバックでキー文字列を返す）

**修正パターン**:
```csharp
// ❌ 辞書にないキー名
grpCategory.Header = Loc.S("Export.SelectCategory.Header");
// ✅ 辞書にあるキー名
grpCategory.Header = Loc.S("Export.Category");
```

**チェック方法**: `ApplyLocalization()` 内の全 `Loc.S("...")` キーが `StringsJP.cs` に存在するか確認
```bash
grep -o '"[^"]*"' YourDialog.xaml.cs | grep Loc.S | while read key; do grep $key Localization/StringsJP.cs; done
```

過去事例一覧: `Docs/DEVLOG.md#多言語バグ過去事例` 参照

### カテゴリ名の表示（ExcelExportImport）
- `CategoryInfo.Name`: Revit が返す実際のカテゴリ名（`Category.Name`）。設定保存・内部使用・Excelシート名・ヘッダー・パラメータ/出力欄の見出しに使用。
- `CategoryInfo.DisplayLabel`: UI表示用。**`Name` をそのまま使う**（`= $"{Name} ({ElementCount})"`）。
- ⚠️ 旧 `CategoryLocalizer`（BuiltInCategory→固定翻訳）は撤去した。固定翻訳は Revit のバージョン/言語で実名とずれ、カテゴリ選択欄だけ別名（例: OST_Site を「敷地」と表示するが実名は「外構」）になる不具合を起こしたため。**カテゴリ名は必ず Revit の `Category.Name` を単一の情報源として使い、二重管理しないこと。**

## Notion 開発ハブ連携

開発タスク・決定事項・リリースは Notion の「28tools 開発ハブ」で一元管理する。
ハブ: <https://www.notion.so/370d9148e29781869c63e60ae9c79b01>

### データソースID
- タスク: bef29460-6e88-46a6-9450-6d61bb235c43
- 決定事項ログ: 13fc83be-9316-46a6-99c7-0ca76edb9bf8
- リリース: 907878c5-9a33-4975-8d3b-e3c185d274ac
- このリポジトリの「対象」値: `アドイン (Revit-Add-ins)`

### セッションの型
1. 開始時: タスクDB（データソース bef29460-6e88-46a6-9450-6d61bb235c43）から
   「対象=アドイン (Revit-Add-ins) かつ ステータス≠完了」を読み、着手分を「進行中」に更新
2. 終了時: 決定事項ログ（13fc83be-9316-46a6-99c7-0ca76edb9bf8）に
   「何を/なぜ変えたか」を追記し、完了タスクを「完了」に更新
3. リリース時: リリースDB（907878c5-9a33-4975-8d3b-e3c185d274ac）に `対象=アドイン (Revit-Add-ins)` で記録。
   サイト告知が必要なら「サイト反映」を未チェックで残し、
   タスクDBに `対象=サイト (28tools-download)` の反映タスクを作る
