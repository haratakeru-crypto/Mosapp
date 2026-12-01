# Snapshot Baseline / ACK 手動確認チェックリスト

教材・類題の両方で、採点時に課題開始時ベースラインが上書きされないことを確認する。

## 事前

1. PowerPoint VSTO（開発用）を有効化し、アプリを起動する。
2. `%TEMP%\mos_ppt_snapshot.txt` / `mos_ppt_snapshot_ack.txt` / `mos_ppt_destructive_errors.log` を確認できる状態にする。

## 教材 P3-4（再現バグ）

1. プロジェクト3をリセットし、タスク4を開く（この時点の `mos_ppt_snapshot.txt` を控える。`SnapshotGen:0`、3D未挿入）。
2. 虫眼鏡3Dを挿入し、幅2.5cm・楕円内に配置する。
3. 採点する。
4. **確認**: `mos_ppt_snapshot.txt` の ShapePositions が採点前と同じ（3Dが既存として追加されていない）。`mos_ppt_snapshot_ack.txt` だけが更新されている。
5. 採点後に虫眼鏡を少し動かして再採点する。
6. **確認**: `指示外の既存図形(ID:3)` が出ない。楕円など開始時からある図形を動かすと破壊ログに出る。

## 教材 NewShapesOnly 代表

- P3-1 / P3-3 / P5-3: 新規追加物の移動は可、既存図形の移動は不可。
- 採点後に同じタスクへ戻っても、開始時ベースラインが完成後状態に置き換わらないこと。

## 類題セット1

1. 類題モードで任意プロジェクトを開き、1タスク作業→採点。
2. **確認**: `VariantSetNo:1` がベースライン／ACK に載る。教材の厳格 `NewShapesOnly` が類題に誤適用されない（既存緩和ルール維持）。

## 経路別

| 経路 | 確認点 |
|------|--------|
| 一括採点 | ACK タイムアウトでも破壊確定済みなら採点継続。ベースラインは消えない |
| 現在プロジェクト採点（MainViewModel） | `ClearSnapshot` しない。開いているタスクの破壊がログへ出る |
| 結果画面再採点 | 開いているタスクは確定済みスキップ、ベースライン維持 |
| プロジェクトリセット | snapshot / ack / destructive が消える |
| ACK タイムアウト | デバッグに timeout ログ。誤って「新鮮スナップショット」扱いにならない |

## 自動スモーク

```powershell
msbuild "MOSapp\Mos PowerPoint Mogi App\Libraries\Tests\PPSnapshotLifecycle.Smoke\PPSnapshotLifecycle.Smoke.csproj" /p:Configuration=Debug
& "MOSapp\Mos PowerPoint Mogi App\Libraries\Tests\PPSnapshotLifecycle.Smoke\bin\Debug\PPSnapshotLifecycle.Smoke.exe"
```
