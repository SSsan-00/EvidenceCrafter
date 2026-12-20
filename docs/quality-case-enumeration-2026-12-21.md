# 2026-12-21 CASE 列挙と自動配置の回帰検証

基準は `60573a8`（#17）。Windows、SDK 9.0.313、Release。ビルドごとに
`--artifacts-path` を分けた。`TestCategory!=ExcelIntegration` は基準250件、
最終252件が全件成功（スキップ0）。最終ビルドは警告・エラーとも0。

## 1. CASE ごとの見出し再走査

500 CASE で OLD 見出しリストの列挙は移動時に501回。既存の多数 CASE 試験に
回数の上限を加え、変更前に失敗、変更後に移動3回以内・プレビュー8回以内を確認した。
レイアウト・配置・CASE 選択の75試験が成功。

同一スナップショットの Side 列は全 CASE 共通なので、`EnumerateCases` で一度だけ解決する。
検証済みの開始行は重複せず昇順で論理末尾以下。各開始行は必ず次の開始行の直前または
論理末尾までの自 CASE 内にある。終端と末尾削除可否の計算は個別解析と共通。
座標・番号・各 Side の列数の検証は維持し、罫線の不一致警告と理由文はそれを返す個別解析だけで作る。

`tools/capture-bench` の `--first-free` と同じ合成入力（A1、逆順の図形 2×(CASE 数−1) 枚）。
一時計測用コードで両版の DLL を別の AssemblyLoadContext に読み、`DOTNET_TieredCompilation=0`、
5組の予熱後、先行する版を交替して31組。表は新旧の時間比（新÷旧）の中央値と新が速い組数。
列挙は `EnumerateCases(...).Take(free).ToArray()`、計画は指紋を含む `AnalyzeSnapshot`。
10 CASE は各組で列挙200回・計画30回、500 CASE の列挙は4回、他は1回。
入力準備と比較は時間外。全8条件で列挙結果と計画の JSON（IncludeFields 有効）がバイト単位で一致。

| CASE | 先頭まで列挙 | 全件列挙 | 先頭の計画 | 末尾の計画 |
|---:|---:|---:|---:|---:|
| 10 | 0.833 (17) | 0.351 (28) | 1.051 (12) | 0.970 (16) |
| 500 | 1.024 (15) | 0.436 (29) | 0.886 (19) | 0.774 (20) |
| 2,500 | 1.012 (15) | 0.213 (28) | 0.972 (16) | 0.918 (22) |
| 5,000 | 0.881 (16) | 0.311 (29) | 0.971 (20) | 0.881 (24) |

表は第1段階の結果。最終版でも同じ31組で全件列挙は各サイズ28～31組、
末尾の計画は21～24組で短縮。5,000 CASE 末尾の計画の時間比は0.789。
先頭はばらつきが大きい。500／5,000 CASE の先頭までの列挙は最終版で1.391／1.145だったが、
DLL 読込順を逆にして各101組（組内20／2回）で再確認すると新が速いのはどちらも50組、
新÷旧の中央値は約1.01／1.01で、悪化は再現しなかった。先頭の高速化は確認できない。
別プロセスの標準ベンチ（基準と第1段階は各2実行、最終版1実行、各21サンプル）では5,000 CASE 末尾の計画の
割当量は約13.82→7.59 MB、先頭は約7.35 MB のまま。Excel 通信・行操作・画面表示は計測外。

## 2. HRESULT の重複処理

`rg 'static int GetAutomationHResult' src/EvidenceCrafter.Excel` で7定義から2定義へ。
同一の6実装だけを ExcelDispatch に集約。呼び出し27か所は変更なし。
通常は TargetInvocationException を1段だけ外し、スナップショット取得だけは従来どおり全段外す。
直接・1段・2段・内部例外なし・他の例外でのラップを探索メッセージで検査。
変更前の探索2試験、変更後の関連28試験が成功。

## 3. 画像の取り消しが未確認の場合（32ab587）

`BatchImageFailure_UnverifiedRollbackPreservesEarlierImagesAndAllInsertedRows` で
NEW／OLD、次 CASE が13／53行、120×80 pt の2～4枚、復旧3状態の計36条件を生成。
最終画像の失敗前に計画の行挿入をすべて適用済みと仮定する。
変更の有無が不明なら補償呼び出し0回、復旧成功は false、先行画像・挿入行・失敗情報を保持。
変更が残っていないと確認できた場合だけ補償を1回呼び、その成功・失敗とエラーを引き継ぐ。

一時コピーだけで未確認時の分岐を除き、修正前のように常に補償すると、
NEW、次 CASE が13行、2枚目失敗で呼び出しが期待0回に対し1回になった。
検査範囲は実際の計画と失敗時の判断・返却値まで。補償は代役で、実際の画像や行の保全は実機試験で確認する。

## 再検証

通常の Windows セッションで `./bootstrap.ps1` を実行し、続いて専用の一時ブックを使う次の試験を実行する。
Codex のサンドボックスは COM 起動不可のため、実 Excel は別途 Windows の通常セッションで確認した。

```powershell
$names = @(
  'SplitCaseNumbering_ResolvesPlacesNavigatesAndReplays'
  'SameSideBackfill_AlignsActualTopsAcrossCases'
  'RowMutationOptimizations_PreserveSafetyAndFingerprints'
  'InsertedImages_VerifyGeometryAndPreserveFailedRollback'
  'InsertedImages_AllowRoundedGeometryAndPreserveFailureRecovery'
  'AutomaticPlacement_AdvancesAfterSafeTailFailureAndPreservesRecoveryGuard'
)
$filter = ($names | ForEach-Object { "Name=$_" }) -join '|'
dotnet test tests/EvidenceCrafter.Tests -c Release --no-build --filter "TestCategory=ExcelIntegration&($filter)"
```

### 実 Excel の結果

Windows の通常セッションと Excel x86 16.0.19127.21032 で合成ブックのみ使用。
3周目の候補で、別行 CASE 番号と空き先選択、画像配置の検証と取り消し失敗からの復旧、安全に削除を見送った後の CASE 移動が成功した。
ペア画像の位置合わせ試験は候補で55秒上限に到達したが、ほかの計測と分離して最終ビルドを再実行すると45秒で成功した。変更前の比較実行は53秒で成功。これは性能比較の数値ではない。
参照ブック、EXE 配布、操作画面の体感速度は未検証。
