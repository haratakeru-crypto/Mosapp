# PP 詳細理由と破壊的操作の併記 — 改修メモ

作成日: 2026-11-20  
対象: 教材 PowerPoint 採点（`pp-fail-reason-textbook` 付近の作業メモ）  
目的: Excel と同様に「要件ミスの詳細理由」と「破壊的操作」を併記できるようにする改修の前提・方針・注意点を残す。

---

## 0. レビュー結果

結論: **教材 PowerPoint に限れば改修可能。中心は `PowerPointGrader.GradeTask` の制御フローで、UI や理由組み立ての大改修は不要。**

ただし、初版メモのまま単純に3つの早期 `return false` をすべて外す案は採用しない。  
それを行うと、現在は最初のゲート違反で止まっている処理が、禁止 Op・スナップショット差分まで続けて検査するようになり、表示される破壊的理由の範囲まで変わるため。

安全な方針は次のとおり。

1. **破壊的ゲート内の優先順位・短絡は維持する**
   - 過去の破壊的ログあり → その理由を採用し、後続の禁止 Op／スナップショット比較は行わない
   - 過去ログなしで禁止 Op あり → その理由を採用し、スナップショット比較は行わない
   - 上記なし → 必要な場合だけスナップショット比較
2. ゲート失敗が確定しても、**COM チェッカーだけは実行して `Note` を回収する**
3. 最終結果は必ず `!gateFailed && comResult`

また、コード確認の結果、**Word も現行の主要採点経路では `WordGradingGate.TryPass` が失敗するとチェッカーを呼ばず早期終了する**。  
`WordScoreExplanation` 自体は併記可能だが、実際のフローは PowerPoint と同様。したがって、本改修は「Excel の挙動に揃える」が正確で、Word の併記対応は別課題。

---

## 1. 現状の結論（体感と実装の対応）

| 科目 | 学生向け表示 |
|------|----------------|
| Excel | 要件ミス（チェッカー理由）と破壊的操作を **改行で併記** できる |
| Word | 理由組み立ては併記対応済みだが、主要採点経路はゲート失敗時にチェッカーを呼ばないため、通常は破壊的側のみ |
| PowerPoint | 破壊的操作があると **破壊的側だけ** が出ることが多い |

PP でも `PowerPointScoreExplanation.ResolveFailReason` は併記に対応済み。  
差は **理由組み立てではなく、`PowerPointGrader.GradeTask` が破壊的検出時に COM チェッカーへ進まず早期 return する**点。

---

## 2. 関連コード

### 2.1 併記ロジック（既にある）

`Libraries/PowerPointScoreExplanation.cs`

- `Note` … チェッカーが要件ミス理由を記録
- `ResolveFailReason(passed, gateFailed, gateStudentActions)`  
  - `checkerText` と `gateText` が両方あるとき `checkerText + NewLine + gateText`
  - コメントでも「ゲート失敗とチェッカー失敗が両方あるときは改行でつなぐ」と明記

呼び出し例: `Views/UiTestAppBarWindow.xaml.cs`（単体採点・再採点）で  
`GradeTask(..., out gateFailed, out gateActions)` → `ResolveFailReason(passed, gateFailed, gateActions)`。

### 2.2 早期 return（併記が起きない主因）

`PowerPointGrader.GradeTask`（`PowerPointGrader.cs`）

破壊的／禁止操作を検出すると `gateFailed = true` にしたうえで **COM チェッカーを呼ばず** `return false` する箇所が複数ある。

1. **過去の破壊的ログ**  
   `PPLogReader.HasLoggedDestructiveError` → `gateFailed` → **return false**（COM なし）
2. **禁止 Op ログ**  
   `CollectDisallowedOperationTypes` → `gateFailed` → **return false**（COM なし）
3. **スナップショット差分**  
   `PPSnapshotChecker.CompareAndGetErrors` でエラー → ログ追記 → `gateFailed` → **return false**（COM なし）

このとき `Note` は一度も書かれないため、`ResolveFailReason` 側は `gateText` のみになる。

### 2.3 Excel 側（参考）

`mos_xaml_app/Libraries/ExcelScoreExplanation.cs` の `Apply` / `ApplyCore`

- 先にチェッカー結果・理由を取り、破壊的違反があれば  
  - チェッカー × → `checkerText + NewLine + destructiveText`  
  - チェッカー ○ でも破壊的あり → 破壊的のみで ×  
- **正誤は破壊的優先、理由は併記可能**

### 2.4 Word 側（比較上の注意）

`WordScoreExplanation.ResolveFailReason` はゲート＋チェッカー理由の連結に対応している。  
ただし、少なくとも次の主要経路では `WordGradingGate.TryPass` が false のときチェッカーを呼ばずに終了している。

- `MOS Word app/Views/UiTestAppBarWindow.xaml.cs`
- `MOS Word app/Libraries/WordBatchScoring.cs`

そのため、現状の Word を「実際に併記される実装」として PP 改修の基準にはしない。  
Word も併記させる場合は、PP と同様に別途ゲート後のチェッカー実行が必要。

---

## 3. 望ましい挙動（目標）

Excel の挙動に揃える（Word の現行フローは別課題）。

| 状況 | 正誤 | 詳細理由 |
|------|------|----------|
| 破壊的のみ（要件は満たしている） | × | 破壊的のみ |
| 要件ミスのみ | × | チェッカー `Note` のみ |
| 破壊的 ＋ 要件ミス | × | **チェッカー理由 → 改行 → 破壊的理由**（現行 `ResolveFailReason` の順） |
| どちらもなし | ○ | （空） |

破壊的がある限り、チェッカーが ○ でも ×（Excel と同じ）。

---

## 4. 改修方針（案）

**主変更は `PowerPointGrader.GradeTask` の制御フローのみ。**  
`ResolveFailReason` や UI の大幅変更は原則不要。

### 4.1 やること

1. 破壊的ゲート3経路の**現在の優先順位を維持**する。
   - 過去の破壊的ログがあれば、禁止 Op とスナップショット比較を追加実行しない
   - 過去ログがなく禁止 Op があれば、スナップショット比較を追加実行しない
   - どちらもなければ、従来どおり必要に応じてスナップショット比較を行う
2. どのゲート経路で失敗しても、そこで `GradeTask` から return せず、**COM チェッカーの実行まで進む**。
3. 最終戻り値は:

   ```text
   return !gateFailed && comResult;
   ```

   （`gateFailed` なら必ず false。`comResult` が true でも破壊的があれば ×。）
4. スナップショットで破壊的が出た場合も、ロック内で `AppendDestructiveErrors` したあと **同じロック内で** `RunComChecker` を実行する（閉じる処理との競合回避は現状どおり）。
5. `skipFreshSnapshotCompare == true` は「比較済みなので再比較不要」を意味するだけで、**破壊的違反ありを意味しない**。  
   `gateFailed` は過去ログ／禁止 Op／今回の差分からのみ決める。`skipFreshSnapshotCompare` だけで × にしない。
6. 過去の破壊的ログが見つかった場合は、その時点で差分比較済みなので、再度スナップショット比較しない。COM チェッカーのみ追加で実行する。

### 4.2 やらなくてよいこと（原則）

- `PowerPointScoreExplanation` の併記順の再設計（現状で Excel に近い）
- 各 `PowerPointChecker1_*.cs` の ○／× 条件変更
- ScoreResult UI の特別分岐（改行付き文字列を既に表示できる前提）

### 4.3 疑似フロー（改修後）

```text
gateFailed = false
gateActions = []

if HasLoggedDestructiveError:
    gateFailed = true; gateActions に載せる
    // 後続ゲートは検査せず、COM へ
else:
    if disallowed Ops:
        gateFailed = true; gateActions に載せる
        // スナップショット比較はせず、COM へ
    else:
        gateFailed はまだ false

lock (COM):
    if not gateFailed and not skipFreshSnapshotCompare:
        errors = CompareAndGetErrors(...)
        if errors:
            AppendDestructiveErrors(...)
            gateFailed = true; gateActions に載せる
    comResult = RunComChecker(...)   // Note がここに入る

return !gateFailed && comResult
```

呼び出し側は従来どおり `ResolveFailReason(passed, gateFailed, gateActions)`。

---

## 5. 繊細な点・回帰リスク

改修自体の行数は多くないが、次を踏み外すと表示や正誤がおかしくなる。

| 項目 | 内容 |
|------|------|
| 戻り値 | `gateFailed && comResult==true` のとき **必ず false**。ここを `comResult` だけ返すと破壊的なのに ○ になる |
| ゲート優先順位 | 単純に early return だけ外すと、従来は検査していなかった後続ゲートまで走り、破壊的理由が増える。`if / else` または `gateFailed` ガードで現在の短絡を維持する |
| `skipFreshSnapshotCompare` | true は「比較済み」であって「違反あり」ではない。この値だけで `gateFailed=true` にすると、正常タスクまで × になる |
| 過去ログ後の再比較 | `HasLoggedDestructiveError` が true のときは既に違反が永続化済み。スナップショット再比較は重複ログや古い baseline 比較を招くため行わない |
| 早期 return の取りこぼし | ログ破壊・禁止 Op・スナップショットの **3経路すべて** で、ゲート失敗後も COM へ進むこと |
| COM 例外 | `RunComChecker` の外側 catch は現在 `comResult=false` にするだけで、`UnavailableText` を Note しない。チェッカー側が Note を残していなければ、表示は汎用の `RequirementMissText`＋破壊的になる。これは既存挙動であり、同時改修するなら別判断にする |
| 性能 | 破壊的確定後も COM を回すため、一括採点はわずかに重くなる（許容範囲か要確認） |
| `ClearCheckerReason` | 教材の単体・一括・再採点では GradeTask 前に Clear 済み。今後別の呼び出し元を追加する場合も必須 |
| 類題 | `PowerPointVariantScoring` は `PowerPointGrader.GradeTask` を使わず、独自ゲートで早期終了し、失敗理由も `null` で記録する。本改修の対象外。類題の併記は別改修 |
| バッチ採点 | `batchScoring` / `SetGradingContext` 付きの呼び出しも同じ `GradeTask` を通るか確認 |
| ログ文言 | `early exit (COM not run)` などの Debug／Perf ログは意味が変わるので更新する |

---

## 6. テスト観点（最低限）

1. **破壊的のみ**（禁止操作後に元の正答状態へ戻すなど、COM チェッカー上は正答の状態）  
   → ×、破壊的理由のみ。`comResult=true` でも最終結果が false であること。
2. **要件ミスのみ**（破壊なし）  
   → ×、詳細理由のみ（現状維持）。
3. **破壊的 ＋ 要件ミス**（例: P5-5 で無関係な図形削除後、グループ未完了）  
   → ×、詳細理由と破壊的が **両方** 表示。
4. **正答のみ**  
   → ○、理由空。
5. **一度破壊がログに載ったあと再採点**（`HasLoggedDestructiveError` 経路）  
   → 引き続き ×、詳細理由も付く。スナップショット再比較や破壊ログの重複追記をしないこと。
6. **禁止 Op 経路**  
   → 詳細理由と禁止操作理由を併記し、スナップショット比較は追加実行しないこと。
7. **今回のスナップショット差分経路**  
   → 差分をログへ1回追記し、COM 理由と併記すること。
8. **`skipFreshSnapshotCompare=true` かつ破壊ログなし**  
   → ゲート失敗扱いにせず、COM の結果だけで正誤が決まること。
9. **一括採点・再採点・MainViewModel 経路**で上記が崩れないこと。
10. **類題**は挙動が変わらないこと（今回の対象外）。

---

## 7. 実装時の推奨手順

1. 本メモを前提に Agent／実装ブランチで、まず `GradeTask` のみ変更。
2. Debug ログの「COM not run」文言を実態に合わせて修正。
3. 過去ログ・禁止 Op・今回差分の3ゲート経路を個別に確認。
4. 上記テスト観点を手動確認（特に P5-5／P3-6／P3-7 のデルタ緩和タスク）。
5. 必要なら `validation_architecture.md` に「教材 PP はゲート失敗後も COM 採点し理由併記」と一文追記。
6. コミットは ScoreExplanation タスク実装とは分離（例: 「PP 採点で破壊的と詳細理由を併記する」）。

---

## 8. 見送り時のメモ

併記を急がない場合でも、受講者向けには「破壊的が出たら詳細理由は出ない」と分かっていれば運用可能。  
ただし Excel と説明が食い違うため、教材横断のヘルプや口頭説明では差に触れる必要がある。Word も現状はゲート優先である。

---

## 9. 参照ファイル一覧

- `Libraries/PowerPointScoreExplanation.cs` … 併記組み立て
- `PowerPointGrader.cs` … `GradeTask` 早期 return（改修の中心）
- `Views/UiTestAppBarWindow.xaml.cs` … `ResolveFailReason` 呼び出し
- `Libraries/PPSnapshotChecker.cs` / `PPLogReader.cs` … 破壊的検出・ログ
- （参考）`mos_xaml_app/Libraries/ExcelScoreExplanation.cs` … Excel の併記
- （参考）`MOS Word app/Libraries/WordScoreExplanation.cs` … Word の理由連結機能
- （参考）`MOS Word app/Libraries/WordBatchScoring.cs` / `Views/UiTestAppBarWindow.xaml.cs` … Word のゲート早期終了
- `Libraries/PowerPointVariantScoring.cs` … 類題の独自ゲート（今回の対象外）
