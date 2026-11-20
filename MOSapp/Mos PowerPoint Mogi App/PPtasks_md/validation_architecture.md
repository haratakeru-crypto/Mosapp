# 採点チェック・破壊的操作検知の仕組み

このドキュメントでは、MOS模擬試験アプリにおける採点機能と、ユーザーがタスクの指示にない誤った操作（破壊的操作）を行ったかどうかを検知する一連の仕組みについて解説します。

## 全体像（アーキテクチャ / 現行実装）

採点および破壊的操作の検知は、**「試験アプリ側」**と**「PowerPoint VSTOアドイン側」**の2つが連携して動作します。
この2つは、直接通信するのではなく `%TEMP%` フォルダ内に作成された **共有ファイル（テキストファイル）** を介して情報をやり取りしています。

### 主なデータの流れと判定のタイミング

1. **タスク開始時**:
   ユーザーがアプリバーから試験を開始したり、タスクを切り替えたりすると、現在どのタスクを実行中かという情報（免除条件を含む）が共有ファイルに書き込まれます。
   アドイン側はそれを検知し、その時点のプレゼンテーションの「スナップショット（現在の状態）」をファイルに保存します。

2. **操作中（裏側の監視）**:
   ユーザーがタスクの指示に従って操作します。タスクを切り替える（次の問題へ進む）タイミングで、VSTO アドイン側は保存しておいた「開始時のスナップショット（`project-task-attempt` 一致時のみ）」と「移動直前の状態」を比較し、本来変更してはならない部分があれば `PPLogReader.AppendDestructiveErrors` 経由で `mos_ppt_destructive_errors.log` に記録します。
   プロジェクト遷移（`MoveToNextProject`）では破壊的操作ログへ追記しません（Word 方式に合わせ、記録は VSTO 境界と Grader ゲートに一本化）。

3. **採点ボタン押下時（ゲート順）**:
   試験アプリ側は、採点開始時に以下のチェックを行います（Word の `WordGradingGate` と同型）。
   - **① 過去の破壊的操作ログ**: `PPLogReader.HasLoggedDestructiveError(project, task, attempt)`
   - **② 許可外ログ操作**: `PPLogReader.HasDisallowedOperations`
   - **③ スナップショット比較**: `PPSnapshotChecker.CompareAndGetErrors(project, task, attempt, flags)` — 失敗時は `PPLogReader.AppendDestructiveErrors` で記録
   - **④ COM 採点**: `PowerPointChecker1_X`
   - ①〜③の優先順位と短絡は維持する（過去ログありなら②③を追加実行しない、禁止 Op ありなら③を追加実行しない）。
   - 教材 PP ではゲート失敗後も **④ COM 採点を実行**し、要件ミスの詳細理由と破壊的理由を併記する（最終正誤は `!gateFailed && comResult`）。
   - 類題（`PowerPointVariantScoring`）は独自ゲートで早期終了する現行仕様のまま（併記対象外）。

---

## 主要な C# ファイルの役割（現行）

### 1. タスク管理・免除設定
*   **`PPTaskValidationConfig.cs`**
    *   **役割**: 各プロジェクト・各タスクにおいて、**「どの項目の変化を許容する（免除する）か」**を定義する設定ファイルです。
    *   **詳細**: `PPValidationExemptFlags` というフラグ（`SlidesCount`, `ShapesCount`, `TextLength`, `ShapePosition` など）を定義しています。例えば、「文字のみ入力するタスク」では `TextLength` の変化を許可し、それ以外のスライド追加などが行われた場合は不正とみなす、といったルールがプロジェクト単位で記述されています。

### 2. 試験アプリ側のファイル
*   **`Views/UiTestAppBarWindow.xaml.cs`**
    *   **役割**: アプリバーのUI制御。タスクが切り替わった際に `WriteCurrentTaskFile()` を呼び出し、現在のプロジェクト番号、タスク番号、および上記の `PPTaskValidationConfig` から取得した「免除フラグ」をセットで `%TEMP%\mos_ppt_current_task.txt` に書き込み、VSTOアドインにタスク開始を通知します。
*   **`PowerPointGrader.cs`**
    *   **役割**: 「採点」ボタンが押下された際に呼ばれるメインの採点クラスです。
    *   **詳細**: タスクごとのロジック（`PowerPointChecker1_X` など）を呼び出す前に、`PPLogReader.HasLoggedDestructiveError` → `FailsLogChecks` →（未確定時のみ）`PPSnapshotChecker.CompareAndGetErrors` の順でチェックします。スナップショット比較で失敗した場合は `PPLogReader.AppendDestructiveErrors` で記録します。
    *   **採点 ACK**: `StartTaskAndWaitForSnapshot` は `SnapshotGen>0` で VSTO 応答（`mos_ppt_snapshot_ack.txt`）を待ちます。**課題開始時ベースラインはクリアも上書きもしません**。
    *   **`skipFreshSnapshotCompare`**: 互換のため旧名を維持。true は「破壊判定が既に確定済み」（タスク離脱ログ＋開いているタスクの baseline 確定）を意味し、ACK 成否とは独立です。
*   **`Libraries/PPSnapshotChecker.cs`**
    *   **役割**: リアルタイムのスナップショット比較エンジン。
    *   **詳細**: `mos_ppt_snapshot.txt` （**課題開始時ベースライン / SnapshotGen=0**）を読み込み、現在の PowerPoint 上の「スライド数」「図形の数」「スライド単位の文字数」「総テキスト文字数（`TextFrame2`優先）」「アニメーション数」「図形の座標」を取得して比較します。`VariantSetNo`・P/T/A・必要なら `PresentationKey` が一致しない場合は比較をスキップします。免除フラグ（ExemptFlags）に加えて、`PPTaskValidationConfig` / `PPVariantValidationConfig` のタスク別デルタ判定を適用します。
*   **`Libraries/PPSnapshotLifecycle.cs`**
    *   **役割**: ベースライン／ACK 照合の純粋関数（教材・類題共通）。
*   **`Libraries/PPLogReader.cs`**
    *   **役割**: VSTO側が吐き出した各種ログファイルやスナップショット／ACK ファイルのパスを一元管理し、読み込みや削除の機能を提供します。
*   **`PowerPointProjectResetHelper.cs`**
    *   **役割**: プロジェクトのリセット機能。
    *   **詳細**: リセットボタン押下時に、ファイルを初期状態に上書きするだけでなく、`mos_ppt_destructive_errors.log` ・ `mos_ppt_snapshot.txt` ・ `mos_ppt_snapshot_ack.txt` などを確実に削除（`ClearSnapshotArtifacts`）し、新しくクリーンな状態で記録を開始できるようにします。

### 3. VSTOアドイン側（PowerPoint常駐）のファイル
*   **`PowerPointAddIn1/ThisAddIn.cs`**
    *   **役割**: PowerPointの裏で動き続ける監視プログラム。
    *   **詳細**: タイマーを使って `%TEMP%\mos_ppt_current_task.txt` を定期的に監視しています（`TaskFilePollTimer_Tick` / 500ms）。
        *   **採点 ACK（SnapshotGen&gt;0）**: 作業タスク状態も課題開始時ベースラインも変更せず、`mos_ppt_snapshot_ack.txt` だけを書き込んで戻ります。
        *   **タスク遷移の検知（SnapshotGen=0）**: タスク番号の切り替えを検知すると、まず「古いベースライン」と「現在の状態」を比較し、不正操作があれば `mos_ppt_destructive_errors.log` に書き出します（`CheckAndLogDestructiveOperations`）。
        *   **スナップショットの取得**: その後、「新しいタスクの開始時の状態」を `mos_ppt_snapshot.txt` に保存します（`TakeUnifiedSnapshot`）。同一課題・試行への採点後再入場では既存ベースラインを保持し、完成後状態で上書きしません。
        *   **補助ログ監視**: 破壊的操作検知とは別に、印刷設定・グレースケール・音声設定・キオスク設定・レイアウト複製をポーリングし、タスク判定用ログを出力します。

---

## 共有・連携ファイル（%TEMP% フォルダ内）

*   **`mos_ppt_current_task.txt`**
    *   現在実行中のタスク情報をアプリが書き込み、VSTOが読み取るためのファイル。
    *   **フォーマット**: `ProjectId,TaskId,ExemptFlags,AttemptNo,SnapshotGen`（5項目固定）
    *   **SnapshotGen=0**: UI の課題作業／ベースライン取得。**SnapshotGen&gt;0**: 採点 ACK 要求（ベースライン非更新）。
*   **`mos_ppt_snapshot.txt`**
    *   VSTOが**課題開始時**に記録したプレゼン状態のベースライン（常に `SnapshotGen:0`）。
    *   **内容**: VariantSetNo、PresentationKey、スライド数、SlideNames、総文字数、スライドごとの図形数／文字数、AnimationCounts、図形座標など。
*   **`mos_ppt_snapshot_ack.txt`**
    *   採点時の VSTO 応答確認専用。ベースラインとは別ファイル。
    *   **内容**: TaskId、AttemptNo、SnapshotGen、VariantSetNo。
*   **`mos_ppt_destructive_errors.log`**
    *   タスクの切り替え時に、VSTOが検知した「破壊的操作（エラー）」を記録するファイル。
    *   **フォーマット**: `[ProjectId],[TaskId]:エラー詳細1 | エラー詳細2 ...`（類題は `V{set},P,T,A:` プレフィックス）
    *   アプリ側（`PowerPointGrader`）はこのファイル内に現在のタスクの記録が含まれていないかをチェックします。

---

## 破壊的操作（エラー）として検知される内容

本システムでは、以下の項目を「タスク開始時のスナップショット」と「現在の状態」で比較し、**タスクの指示にない変更（= 破壊的操作）**が行われていないかを監視しています。変更が検知された場合、即座に「✖（不合格）」となります。

### 監視対象の項目とエラー内容
1. **スライド数の変化 (`SlidesCount`)**
   *   **エラー内容**: スライドの追加や削除が行われた場合、およびスライドの順序（名前）が入れ替わった場合にエラーとなります。
2. **図形数の変化 (`ShapesCount`)**
   *   **エラー内容**: 各スライドに配置されている図形（プレースホルダー、画像、テキストボックス、SmartArtなど）の追加や削除が行われた場合にエラーとなります。
3. **テキスト文字数の変化 (`TextLength`)**
   *   **エラー内容**: プレゼンテーション全体の総文字数（プレースホルダーやテキストボックス内の文字）が増減した場合にエラーとなります。（例: 不要な文字を入力したり、既存の文字を誤って消してしまった場合）
4. **アニメーション数の減少 (`AnimationRemoved`)**
   *   **エラー内容**: 既存のアニメーションが削除されて数が減った場合にエラーとなります。（追加される分にはこの項目ではエラーになりません）
5. **図形の座標・サイズの反転 (`ShapePosition`)**
   *   **エラー内容**: 各スライドの個別の図形の「左位置(Left)」「上位置(Top)」「幅(Width)」「高さ(Height)」が、元の状態から 0.5 ポイント以上変化した場合にエラーとなります。（誤って図形をドラッグして動かしたり、サイズを変えたりした場合）
6. **リボンコマンドの不正使用 (`RibbonCommand`)**
   *   **エラー内容**: VSTO標準のログ(`mos_ppt_log.txt`)をチェックし、問題の指示と関係ない特定のメニューやボタンが操作されていないかを確認します。

### 免除設定（PPValidationExemptFlags）による例外処理
タスクの中には「新しいスライドを追加する」「文字を入力する」といった、上記の監視項目に引っかかる操作そのものが正解となる場合があります。

そのため、`PPTaskValidationConfig.cs` にてタスクごとに **免除フラグ（例: `PPValidationExemptFlags.TextLength`）** を設定し、「このタスクでは文字数の変化は見逃す（許可する）」といった柔軟な調整を行っています。
また、スライド追加や図形の追加を行うタスクでは、連動して「アニメーションの減少」などの関連エラーも自動的に免除される仕組みを取り入れています。

### 現在の追加制約（免除時の厳格化）
現行実装では、単純な「フラグ免除」だけではなく、以下の制約を併用しています。

1. **図形数のスライド別デルタ制約**
   * `GetAllowedShapesCountDelta` / `IsAllowedShapesCountDelta` により、免除タスクでも「どのスライドで何個まで増減可」を判定します。
   * 例: `3-4` はスライド1で `0` または `+2` を許可、`5-5` はスライド3で `0` または `-2` を許可。

2. **文字数のスライド別デルタ制約**
   * `GetAllowedTextLengthDelta` / `IsAllowedTextLengthDelta` により、免除タスクでも想定外の文字変更を検知します。
   * 例: `1-7` はスライド1で `0` または `+5`、`9-6` はスライド1で `0` または `-57` を許可。

3. **図形位置免除時の既存図形制限**
   * `IsShapePositionExemptForNewShapesOnly` により「新規追加図形のみ免除（既存図形の変更は禁止）」をタスク単位で適用します。
   * `GetAllowedExistingShapePositionChangeCount` により、既存図形の変更を許可する場合でも「変更可能数の上限（例: 1個）」を設定します。

---

## バックアップファイル生成設定

`Views/UiTestAppBarWindow.xaml.cs` の `MoveToNextProject()` では、`App.config` の `EnableProjectBackup` を参照してバックアップ保存を実行します。  
現在の設定は次のとおりです。

* `App.config`
  * `<add key="EnableProjectBackup" value="false" />`

このため、**現状はプロジェクト遷移時の backup ファイル生成は OFF** です。

---

## `[Perf]` デバッグ出力の運用方針

採点処理には、待機・比較タイミングを観測するための `[Perf]` デバッグ出力（`StartTaskAndWaitForSnapshot` や `PPSnapshotChecker` 周辺）を入れています。  
運用方針として、**以下の事象が発生しないことを確認できた場合は、`[Perf]` デバッグ出力を削除する**ものとします。

1. `timeout 2000ms` が1回の採点フロー内で複数回出る
2. `id mismatch` が毎回同じ箇所で再現する
3. 上記に伴って採点結果に実害（誤判定）が見える

### 正誤判定への影響（変更方針）

以前に共有した通り、次のような **「待ちを安定化するだけ」の改善** は、採点条件そのものを変えないため、正誤判定を狂わせるリスクは低いです。

* タイムアウト値を少し延長する
* ポーリング間隔を調整する
* スナップショット一致の連続確認を入れる

一方で、次のような変更は判定精度に悪影響が出る可能性があるため、原則避けます。

* `mismatch` 時に無条件でチェックをスキップする
* タイムアウト時にチェック条件を緩める

### Perfログ削除判断チェックリスト（運用用）

`[Perf]` デバッグ出力を削除する前に、以下を確認します。

1. **再現テスト（複数回）**
   * 同一タスク遷移・同一採点操作を複数回実施し、`timeout 2000ms` 多発が再現しないこと。
   * `id mismatch` が同じ箇所で固定的に再現しないこと。

2. **採点結果の健全性確認**
   * 正解操作で合格、不正操作で不合格となることをサンプルケースで確認。
   * 過去に誤判定が発生したケースがあれば、再実行して再発しないこと。

3. **変更内容の分類確認**
   * 実施した変更が「待機安定化（タイムアウト/ポーリング/一致確認）」の範囲に収まっていること。
   * 判定条件そのものを緩和していないこと（無条件スキップ等が無いこと）。

4. **削除後の最終確認**
   * `[Perf]` 出力を削除しても採点の正誤判定が変わらないこと。
   * 必要最小限のエラーログ（不合格理由の追跡に必要な情報）は維持されていること。
