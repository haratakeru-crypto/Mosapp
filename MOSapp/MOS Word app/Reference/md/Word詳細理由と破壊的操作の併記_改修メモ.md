# Word 詳細理由と破壊的操作の併記 — 改修メモ

作成日: 2026-11-20  
前提: PowerPoint の併記改修と回帰確認が完了したあとに着手する。  
目的: Word でも「要件ミスの詳細理由」と「破壊的操作」を併記し、Excel／改修後 PowerPoint と学生向け表示を揃える。

---

## 0. 結論

`WordScoreExplanation.ResolveFailReason` は既に併記へ対応している。  
現状で併記されない原因は、`WordGradingGate.TryPass` が false の場合に各採点経路が WordChecker を呼ばず終了しているため。

改修の基本は次のとおり。

1. `WordGradingGate.TryPass` は従来どおりチェッカーより先に1回実行する
2. ゲートが失敗しても WordChecker を実行して `Note` を回収する
3. 最終結果を `gatePassed && checkerResult` にする
4. `ResolveFailReason(finalPassed, gateFailed: !gatePassed, gateStudentActions: gateActions)` で理由を組み立てる
5. 教材だけでなく類題も同じ早期終了構造なので、経路ごとに対応する

PowerPoint と異なり、Word は複数の呼び出し元に同じ制御が重複している。  
単純な置換でも実装できるが、経路漏れを防ぐため、可能なら「ゲート＋チェッカー＋理由解決」を小さな共通ヘルパーにまとめる。

---

## 1. 現状

### 1.1 理由の連結機能は実装済み

`Libraries/WordScoreExplanation.cs`

- `ClearCheckerReason()` … 前タスクの理由を消す
- `Note(reason)` … WordChecker が要件ミス理由を記録
- `ResolveFailReason(...)` … チェッカー理由とゲート理由を改行で連結

両方ある場合の現行順序:

```text
チェッカーの詳細理由
破壊的操作の理由
```

この順序は Excel／PowerPoint と揃っており、変更不要。

### 1.2 実際の採点フローはゲート優先で早期終了

現行の代表例:

```text
ClearCheckerReason()
if (!WordGradingGate.TryPass(...)):
    ResolveFailReason(false, gateFailed: true, ...)
    continue / return false

checker.Invoke(...)
ResolveFailReason(checkerResult)
```

ゲート失敗時は WordChecker が実行されないため、`Note` がなく、破壊的理由だけが表示される。

---

## 2. 改修対象の採点経路

### 2.1 教材・画面上の採点

`Views/UiTestAppBarWindow.xaml.cs`

- `WordGradingGate.TryPass` が false なら結果を記録して `continue`
- true の場合だけ `method.Invoke(checkerInstance, null)`
- `CurrentVariantSetNo` を渡しているため、この画面は教材／類題の両方で使われる可能性がある

### 2.2 教材・結果画面からの1問再採点

`Libraries/WordBatchScoring.cs`

- `ScoreSingleTask`
- ゲート失敗時に理由を記録し `return false`
- 成功時のみ `InvokeCheckTask`

### 2.3 教材・一括採点

`Libraries/WordBatchScoring.cs`

- `ScoreProject`
- タスクごとにゲート失敗時 `continue`
- 成功時のみ VSTO 証跡フラッシュと `method.Invoke`

### 2.4 類題

`Libraries/WordVariantScoring.cs`

- `ScoreProject`
- `ScoreSingleTask`
- いずれもゲート失敗時にチェッカーを呼ばず終了

PowerPoint 類題とは異なり、Word 類題は `FailReason` を保持しているため、併記対象にできる。

---

## 3. WordGradingGate の性質

`WordGradingGate.TryPass` は内部で次を確認する。

1. タスク固有の特殊証跡
   - 例: 段落切り取り
   - コメント削除／解決の誤操作
2. 過去に保存された破壊的ログ
3. 許可外 `[Op]`
4. 過去ログがない場合のスナップショット差分

PP の旧 `GradeTask` と違い、Word のゲート内部は複数理由を `studentActions` に集約してから1回だけ戻る。  
したがって、Word 側ではゲート内部の順序や短絡を変更せず、**呼び出し元がゲート失敗後もチェッカーを呼ぶ**だけでよい。

重要:

- ゲートをチェッカー後に再実行しない
- スナップショット比較を別途追加しない
- `TryPass` は1タスクにつき従来どおり1回
- `gateActions` はそのまま `ResolveFailReason` へ渡す

---

## 4. 目標の挙動

| 状況 | 最終結果 | 表示 |
|------|----------|------|
| ゲート○、チェッカー○ | ○ | なし |
| ゲート○、チェッカー× | × | チェッカー詳細理由 |
| ゲート×、チェッカー○ | × | 破壊的理由 |
| ゲート×、チェッカー× | × | チェッカー詳細理由＋破壊的理由 |
| ゲート×、チェッカー例外 | × | 「確認できませんでした」＋破壊的理由 |

最終結果:

```text
finalPassed = gatePassed && checkerResult
```

`checkerResult` が true でも、ゲート失敗なら必ず ×。

---

## 5. 推奨する制御フロー

```text
ClearCheckerReason()

gatePassed = WordGradingGate.TryPass(..., out gateActions, variantSetNo)

try:
    必要なら VSTO 証跡をフラッシュ
    checkerResult = WordChecker を実行
catch:
    WordScoreExplanation.Note(UnavailableText)
    checkerResult = false

finalPassed = gatePassed && checkerResult
failReason = WordScoreExplanation.ResolveFailReason(
    finalPassed,
    gateFailed: !gatePassed,
    gateStudentActions: gateActions)

結果を保存
```

### 5.1 例外時に `unavailable: true` を直接使わない理由

`ResolveFailReason(..., unavailable: true)` は `UnavailableText` を即返すため、破壊的理由を連結しない。

ゲート失敗とチェッカー例外を併記する場合は:

```text
WordScoreExplanation.Note(WordScoreExplanation.UnavailableText)
ResolveFailReason(false, gateFailed: true, gateStudentActions: gateActions)
```

とする。

ゲート成功時も同じ形で「この課題は確認できませんでした。」のみになるため、例外処理を統一できる。

---

## 6. 経路別の実装注意点

### 6.1 `UiTestAppBarWindow.xaml.cs`

現行のゲート失敗 `continue` をやめる。

- `gatePassed` と `gateActions` を保持
- 常に `method.Invoke`
- `taskResult` ではなく `finalPassed` を `taskResults` / `ScoreResultStore` / `passedCount` に使う
- 例外時に `ClearCheckerReason` してしまうと、例外前にチェッカーが書いた理由とゲート理由が消える
  - 例外時は理由をクリアせず `UnavailableText` を Note して解決する

### 6.2 `WordBatchScoring.ScoreSingleTask`

現行のゲート失敗 `return false` をやめ、`InvokeCheckTask` まで進む。

- `InvokeCheckTask` は内部で VSTO 証跡フラッシュを行う
- `bool?` が null の場合は未実装／呼び出し失敗
- null とゲート失敗が同時の場合も、必要なら unavailable＋破壊的を記録してから null または false を返す
- 呼び出し元が null をエラー表示に使うため、戻り値仕様を変える場合は結果画面への影響を確認する

### 6.3 `WordBatchScoring.ScoreProject`

現行のゲート失敗 `continue` をやめる。

- `RequestVstoEvidenceFlushIfNeeded` をゲート成否にかかわらずチェッカー前に実行する
- `taskResult` と `gatePassed` から `finalPassed` を作る
- `results`、Perfログ、Debugログには `finalPassed` を記録する
- Perfログには `gatePassed` と `checkerResult` を分けて残すと調査しやすい

### 6.4 `WordVariantScoring`

教材経路より注意が必要。

- `ScoreProject` / `ScoreSingleTask` は、現状ゲート前に `ClearCheckerReason` していない
- `TryScoreTask` 内では Clear するが、ゲート失敗時は `TryScoreTask` へ進まない
- 改修後は各タスクの**ゲート前**に必ず `ClearCheckerReason` する
- 合格時も `ResolveFailReason(finalPassed, ...)` を呼び、`TakeCheckerReason` を確実に消費する
  - 現状は `passed == false` のときだけ Resolve する箇所があり、予期せぬ Note が次タスクへ残る余地がある
- `variantSetNo` を `TryPass` へ渡す処理は維持する

---

## 7. 共通化案

経路漏れを防ぐため、次の責務を持つ共通ヘルパーを `Libraries` に追加する案が安全。

### 7.1 ヘルパーの責務

- `ClearCheckerReason`
- `WordGradingGate.TryPass`
- チェッカー呼び出し
- 例外時の `UnavailableText` Note
- `finalPassed` の計算
- `ResolveFailReason`

入力イメージ:

```text
groupId, projectId, taskId, attemptNo, variantSetNo
Func<bool?> checker
```

出力イメージ:

```text
bool? checkerAvailable
bool finalPassed
bool gatePassed
string failReason
```

### 7.2 共通化時の注意

- WordChecker は Reflection 呼び出しが多く、`TargetInvocationException` の内部例外もログに残す
- 「メソッドなし」と「チェッカー実行中の例外」を区別する
- VSTO 証跡フラッシュのタイミングは経路ごとに異なるため、ヘルパーの外で行うか、コールバックで渡す
- OpenXML セッション（`WordOpenXmlSession.Begin/End`）の所有権は既存呼び出し元に残す
- Word 文書の開閉・再利用処理は共通ヘルパーへ移さない

最初の改修では各経路を個別修正し、回帰確認後に共通化してもよい。  
一度に共通化すると変更範囲が広がるため、段階的な方が安全。

---

## 8. 繊細な点・回帰リスク

| 項目 | 注意点 |
|------|--------|
| 最終正誤 | 必ず `gatePassed && checkerResult`。チェッカー結果だけを保存しない |
| 理由消費 | 各タスクのゲート前に Clear、結果確定時は合否にかかわらず Resolve |
| 例外 | `unavailable:true` はゲート理由を捨てる。併記時は Unavailable を Note する |
| VSTO証跡 | ゲート失敗後もチェッカーが必要とする証跡をフラッシュする |
| OpenXML | UI 採点の Begin/End セッションを壊さない |
| Reflection | `TargetInvocationException` でも gateActions を失わない |
| `bool?` | null（未実装／利用不能）と false（採点結果×）の意味を維持する |
| 類題 | `variantSetNo`、類題用設定、ScoreResultStore のキーを維持する |
| 性能 | ゲート失敗後もチェッカーを実行するため、一括採点時間が増える可能性がある |
| 破壊後の文書 | 破壊状態によってチェッカーが例外になる可能性がある。採点全体を止めず unavailable＋破壊的にする |

---

## 9. テスト観点

### 9.1 共通4パターン

1. ゲート○＋チェッカー○ → ○、理由なし
2. ゲート○＋チェッカー× → ×、詳細理由のみ
3. ゲート×＋チェッカー○ → ×、破壊的理由のみ
4. ゲート×＋チェッカー× → ×、詳細理由＋破壊的理由

### 9.2 追加確認

5. ゲート×＋チェッカー例外 → unavailable＋破壊的、採点継続
6. 過去の破壊的ログ経路
7. 許可外 `[Op]` 経路
8. 今回のスナップショット差分経路
9. タスク固有ゲート
   - P2-1 段落切り取り
   - P4-3 コメント削除／解決
10. 単体採点
11. 教材一括採点
12. 結果画面からの1問再採点
13. 類題一括採点
14. 類題1問再採点
15. 正答タスクの合格数・結果保存に変化がないこと
16. 前タスクの理由が次タスクへ持ち越されないこと

---

## 10. 推奨実装順

1. PowerPoint の併記改修・回帰確認を完了
2. Word 教材の `WordBatchScoring.ScoreSingleTask`
3. Word 教材の `WordBatchScoring.ScoreProject`
4. `UiTestAppBarWindow` の画面採点
5. Word 類題 `WordVariantScoring`
6. 全経路の手動確認
7. 必要なら共通ヘルパー化
8. 文書・アーキテクチャ資料を更新

コミットは PowerPoint 改修と分ける。例:

```text
Word採点で要件ミスと破壊的操作の理由を併記する。
```

---

## 11. 参照ファイル

- `Libraries/WordScoreExplanation.cs`
- `Libraries/WordBatchScoring.cs`
- `Libraries/WordVariantScoring.cs`
- `Views/UiTestAppBarWindow.xaml.cs`
- `Libraries/LogReader.cs`
- `Libraries/WordSnapshotChecker.cs`
- `Libraries/WordTaskValidationConfig.cs`
- `Libraries/WordVariantValidationConfig.cs`
- （前段）`Mos PowerPoint Mogi App/PPtasks_md/PP詳細理由と破壊的操作の併記_改修メモ.md`
