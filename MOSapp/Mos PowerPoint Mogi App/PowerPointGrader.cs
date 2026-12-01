using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Office.Interop.PowerPoint;
using Libraries;
using Libraries.Group1;

namespace MOS_PowerPoint_app
{
    /// <summary>
    /// 起動中の PowerPoint に接続し、MOS 模擬試験のタスクごとの採点を行うクラス。
    /// 採点ロジックは Libraries.Group1 の PowerPointChecker1_X に委譲する。
    /// </summary>
    public sealed class PowerPointGrader : IDisposable
    {
        private Application _app;
        private Presentation _activePresentation;
        private bool _disposed;

        /// <summary>
        /// 現在起動している PowerPoint インスタンスに接続する。
        /// </summary>
        /// <returns>接続に成功した場合は true、PowerPoint が起動していない等で失敗した場合は false。</returns>
        public bool Connect()
        {
            lock (PowerPointCheckerCommon.PowerPointComInteropSync)
            {
                try
                {
                    if (_app == null)
                    {
                        _app = (Application)Marshal.GetActiveObject("PowerPoint.Application");
                        if (_app == null)
                            return false;
                    }

                    // プレゼンを閉じて別ファイルを開いた直後など、古い Presentation 参照は無効になる。
                    // 毎回 ActivePresentation を取り直す（全プロジェクト連続採点で必須）。
                    if (_activePresentation != null)
                    {
                        try { Marshal.ReleaseComObject(_activePresentation); } catch { }
                        _activePresentation = null;
                    }

                    try
                    {
                        _activePresentation = _app.ActivePresentation;
                    }
                    catch
                    {
                        _activePresentation = null;
                    }

                    return _activePresentation != null;
                }
                catch (COMException)
                {
                    _app = null;
                    _activePresentation = null;
                    return false;
                }
            }
        }

        /// <summary>
        /// 指定したプロジェクト・タスクの採点を行う。
        /// ログに余計な操作や許可されない座標変化があれば不合格。続けて COM による結果判定を行う。
        /// </summary>
        /// <param name="projectId">プロジェクト ID（1～11）。</param>
        /// <param name="taskId">タスク ID。</param>
        /// <returns>合格なら true、不合格または未実装・範囲外なら false。</returns>
        public void StartTask(int projectId, int taskId, int attemptNo = 1, int snapshotGen = 0)
        {
            try
            {
                var flags = Libraries.PPVariantValidationConfig.ResolveExemptFlags(projectId, taskId);
                Libraries.PPLogReader.WriteCurrentTaskFile(projectId, taskId, (int)flags, attemptNo, snapshotGen);
            }
            catch { }
        }

        /// <summary>
        /// StartTask の書き込み後、VSTO が採点 ACK（%TEMP%\mos_ppt_snapshot_ack.txt）を返すまで短時間待機する。
        /// 課題開始時ベースライン（mos_ppt_snapshot.txt）はクリアも上書きもしない。
        /// タイムアウトしても採点は継続できるが、ACK 成否と破壊判定確定は呼び出し側で別管理する。
        /// </summary>
        public bool StartTaskAndWaitForSnapshot(int projectId, int taskId, int timeoutMs = 2000, int pollIntervalMs = 50)
        {
            return StartTaskAndWaitForSnapshot(projectId, taskId, 1, timeoutMs, pollIntervalMs);
        }

        public bool StartTaskAndWaitForSnapshot(int projectId, int taskId, int attemptNo, int timeoutMs = 2000, int pollIntervalMs = 50)
        {
            var swTotal = Stopwatch.StartNew();
            Libraries.PPLogReader.ClearSnapshotAck();
            int expectedGen = Libraries.PPLogReader.AllocateSnapshotGeneration();
            int variantSetNo = Libraries.PPVariantValidationConfig.ActiveVariantSetNo();
            StartTask(projectId, taskId, attemptNo, expectedGen);

            // VSTO は current_task の SnapshotGen>0 を ACK 要求として扱い、ベースラインは触らない。
            var swWait = Stopwatch.StartNew();
            while (swWait.ElapsedMilliseconds < timeoutMs)
            {
                try
                {
                    if (Libraries.PPLogReader.TryReadSnapshotAckMeta(
                            out int ackProjectId, out int ackTaskId, out int ackAttemptNo, out int ackGen, out int ackVariant)
                        && Libraries.PPSnapshotLifecycle.IsMatchingAck(
                            projectId, taskId, attemptNo, expectedGen, variantSetNo,
                            ackProjectId, ackTaskId, ackAttemptNo, ackGen, ackVariant))
                    {
                        PPGradingPerf.Log("StartTaskAndWaitForSnapshot.wait", swWait.ElapsedMilliseconds, $"P{projectId}-T{taskId} ackGen={expectedGen}");
                        PPGradingPerf.Log("StartTaskAndWaitForSnapshot.total", swTotal.ElapsedMilliseconds, $"P{projectId}-T{taskId}");
                        return true;
                    }
                }
                catch { }
                Thread.Sleep(pollIntervalMs);
            }
            PPGradingPerf.Log("StartTaskAndWaitForSnapshot.wait", swWait.ElapsedMilliseconds, $"P{projectId}-T{taskId} ackGen={expectedGen} timeout {timeoutMs}ms");
            PPGradingPerf.Log("StartTaskAndWaitForSnapshot.total", swTotal.ElapsedMilliseconds, $"P{projectId}-T{taskId}");
            return false;
        }

        /// <summary>
        /// その場採点の開始時に、いま開いているタスクだけ離脱時と同じ破壊的比較を1回行う。
        /// 採点用の世代番号（0以外）や別タスクの基準は比べない。
        /// </summary>
        public bool LogOpenTaskBaselineDiffOnce(int projectId)
        {
            try
            {
                if (!Libraries.PPLogReader.TryReadCurrentTaskFile(out int curProjectId, out int curTaskId, out _, out int attemptNo, out int snapshotGen))
                    return false;
                if (curProjectId != projectId || curTaskId <= 0 || snapshotGen != 0)
                    return false;

                string snapshotPath = Libraries.PPLogReader.GetSnapshotPath();
                if (!Libraries.PPLogReader.TryReadSnapshotMeta(
                        snapshotPath,
                        out int snapProjectId,
                        out int snapTaskId,
                        out int snapAttemptNo,
                        out int snapGen,
                        out int snapVariant))
                    return false;

                int variantSetNo = Libraries.PPVariantValidationConfig.ActiveVariantSetNo();
                if (!Libraries.PPSnapshotLifecycle.IsMatchingEntryBaseline(
                        curProjectId, curTaskId, attemptNo, variantSetNo,
                        snapProjectId, snapTaskId, snapAttemptNo, snapGen, snapVariant))
                    return false;

                var exempt = Libraries.PPVariantValidationConfig.ResolveExemptFlags(variantSetNo, curProjectId, curTaskId);
                List<string> errors;
                lock (PowerPointCheckerCommon.PowerPointComInteropSync)
                {
                    errors = Libraries.PPSnapshotChecker.CompareAndGetErrors(
                        curProjectId, curTaskId, attemptNo, exempt, variantSetNo);
                }
                if (errors != null && errors.Count > 0)
                {
                    Libraries.PPLogReader.AppendDestructiveErrors(
                        curProjectId, curTaskId, attemptNo, errors, variantSetNo);
                }
                return true;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("[LogOpenTaskBaselineDiffOnce] " + ex.Message);
                return false;
            }
        }
        /// <summary>
        /// 指定したプロジェクト・タスクの採点を行う。
        /// ログに余計な操作や許可されない座標変化があれば不合格。続けて COM による結果判定を行う。
        /// </summary>
        /// <param name="projectId">プロジェクト ID（1～10）。</param>
        /// <param name="taskId">タスク ID。</param>
        /// <returns>合格なら true、不合格または未実装・範囲外なら false。</returns>
        public bool GradeTask(int projectId, int taskId)
        {
            return GradeTask(projectId, taskId, 1);
        }

        /// <param name="skipFreshSnapshotCompare">
        /// 互換のため旧名を維持。true のとき課題開始時ベースライン再比較をスキップする（比較済みであり、単独ではゲート失敗を意味しない）。
        /// </param>
        public bool GradeTask(int projectId, int taskId, int attemptNo, bool batchScoring = false, bool skipFreshSnapshotCompare = false)
        {
            return GradeTask(
                projectId, taskId, attemptNo, batchScoring, skipFreshSnapshotCompare,
                out _, out _);
        }

        /// <summary>
        /// 採点し、ゲート失敗時は学生向け動作名を gateStudentActions に載せる。
        /// ゲート優先順位（過去ログ → 禁止 Op → スナップショット）と短絡は維持しつつ、
        /// ゲート失敗後も COM チェッカーを実行して詳細理由を回収する。
        /// skipFreshSnapshotCompare=true は再比較不要（比較済み）を意味し、単独ではゲート失敗にしない。
        /// 最終結果は !gateFailed &amp;&amp; comResult。
        /// </summary>
        public bool GradeTask(
            int projectId,
            int taskId,
            int attemptNo,
            bool batchScoring,
            bool skipFreshSnapshotCompare,
            out bool gateFailed,
            out List<string> gateStudentActions)
        {
            gateFailed = false;
            gateStudentActions = new List<string>();
            var swGradeTotal = Stopwatch.StartNew();
            if (_activePresentation == null)
                return false;

            var sw = Stopwatch.StartNew();
            int variantSetNo = Libraries.PPVariantValidationConfig.ActiveVariantSetNo();
            // 1. 過去の破壊的操作ログ（教材 / 類題をキー分離）。ヒット時は後続ゲートを検査せず COM へ進む。
            if (PPLogReader.HasLoggedDestructiveError(projectId, taskId, attemptNo, variantSetNo))
            {
                foreach (string token in PPLogReader.GetLoggedDestructiveErrorTokens(
                    projectId, taskId, attemptNo, variantSetNo))
                {
                    AddGateAction(gateStudentActions, PowerPointScoreExplanation.DescribeSnapshotOrGateToken(token));
                }
                gateFailed = true;
                System.Diagnostics.Debug.WriteLine($"[Grader] Task {projectId}-{taskId} gate FAILED (logged destructive); continuing to COM for detail reason.");
                if (projectId == 1 && taskId == 1)
                    Debug.WriteLine("[Task1-1] GradeTask: gate FAIL (logged destructive), continuing to COM");
                PPGradingPerf.Log("GradeTask.HasLoggedDestructiveError", sw.ElapsedMilliseconds, $"P{projectId}-T{taskId} gateFailed");
            }
            else
            {
                PPGradingPerf.Log("GradeTask.HasLoggedDestructiveError", sw.ElapsedMilliseconds, $"P{projectId}-T{taskId}");

                // 2. 禁止 Op。ヒット時はスナップショット比較をせず COM へ進む。
                sw.Restart();
                var allowed = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "RibbonCommand" };
                var disallowedOps = PPLogReader.CollectDisallowedOperationTypes(projectId, taskId, attemptNo, allowed);
                if (disallowedOps.Count > 0)
                {
                    foreach (string opType in disallowedOps)
                        AddGateAction(gateStudentActions, PowerPointScoreExplanation.DescribeOperationType(opType));
                    gateFailed = true;
                    if (projectId == 1 && taskId == 1)
                        Debug.WriteLine("[Task1-1] GradeTask: gate FAIL (disallowed ops), continuing to COM");
                    PPGradingPerf.Log("GradeTask.FailsLogChecks", sw.ElapsedMilliseconds, $"P{projectId}-T{taskId} gateFailed");
                }
                else
                {
                    PPGradingPerf.Log("GradeTask.FailsLogChecks", sw.ElapsedMilliseconds, $"P{projectId}-T{taskId}");
                }
            }

            // 3. スナップショット比較と COM 採点を同一ロックで実行（閉じる処理とスナップショット COM の間に割り込まれないようにする）
            sw.Restart();
            var exemptFlags = Libraries.PPVariantValidationConfig.ResolveExemptFlags(variantSetNo, projectId, taskId);
            bool comResult = false;
            lock (PowerPointCheckerCommon.PowerPointComInteropSync)
            {
                // ゲート既失敗、または比較済みスキップ指定のときだけ再比較しない。
                bool skipDestructiveCompare = gateFailed || skipFreshSnapshotCompare;
                if (skipDestructiveCompare)
                {
                    string skipReason = gateFailed
                        ? "gateAlreadyFailed"
                        : "compareAlreadyDone";
                    PPGradingPerf.Log("GradeTask.PPSnapshotCompareSkipped", sw.ElapsedMilliseconds, $"P{projectId}-T{taskId} {skipReason}");
                }
                else
                {
                    var destructiveErrors = Libraries.PPSnapshotChecker.CompareAndGetErrors(
                        projectId, taskId, attemptNo, exemptFlags, variantSetNo);
                    PPGradingPerf.Log("GradeTask.PPSnapshotCompare", sw.ElapsedMilliseconds, $"P{projectId}-T{taskId}");
                    if (projectId == 1 && taskId == 1)
                    {
                        LogTask1_1SnapshotContext(destructiveErrors);
                    }
                    if (destructiveErrors.Count > 0)
                    {
                        foreach (var err in destructiveErrors)
                        {
                            System.Diagnostics.Debug.WriteLine($"[Validation] Project{projectId} Task{taskId}: {err}");
                            AddGateAction(gateStudentActions, PowerPointScoreExplanation.DescribeSnapshotOrGateToken(err));
                        }
                        PPLogReader.AppendDestructiveErrors(projectId, taskId, attemptNo, destructiveErrors, variantSetNo);
                        gateFailed = true;
                        if (projectId == 1 && taskId == 1)
                        {
                            Debug.WriteLine($"[Task1-1] GradeTask: gate FAIL (snapshot errors={destructiveErrors.Count}), continuing to COM");
                        }
                    }
                    else if (projectId == 1 && taskId == 1)
                    {
                        Debug.WriteLine("[Task1-1] GradeTask: snapshot OK, reaching COM checker");
                    }
                }

                sw.Restart();
                try
                {
                    PPLogReader.SetGradingContext(projectId, taskId, attemptNo, batchScoring);
                    comResult = RunComChecker(projectId, taskId);
                }
                catch
                {
                    comResult = false;
                }
                finally
                {
                    PPLogReader.ClearGradingContext();
                }
                PPGradingPerf.Log("GradeTask.ComChecker", sw.ElapsedMilliseconds, $"P{projectId}-T{taskId} pass={comResult} gateFailed={gateFailed}");
                if (projectId == 1 && taskId == 1)
                    Debug.WriteLine($"[Task1-1] GradeTask: COM result={(comResult ? "PASS" : "FAIL")} gateFailed={gateFailed}");
            }

            bool finalPassed = !gateFailed && comResult;
            PPGradingPerf.Log(
                "GradeTask.total",
                swGradeTotal.ElapsedMilliseconds,
                $"P{projectId}-T{taskId} pass={finalPassed} gateFailed={gateFailed} com={comResult}");
            return finalPassed;
        }

        private static void AddGateAction(List<string> actions, string action)
        {
            if (actions == null || string.IsNullOrWhiteSpace(action))
                return;
            string line = action.Trim();
            if (!actions.Contains(line))
                actions.Add(line);
        }

        private static void LogTask1_1SnapshotContext(List<string> destructiveErrors)
        {
            PPLogReader.PPTaskSnapshotData snap;
            bool hasSnap = PPLogReader.TryLoadTaskSnapshot(1, 1, out snap);
            string snapInfo = hasSnap
                ? $"SlidesCount={snap.SlidesCount} SlideNames={snap.SlideNames?.Count ?? 0}"
                : "not loaded or ID mismatch";
            Debug.WriteLine($"[Task1-1] GradeTask: snapshot context ({snapInfo}, errors={destructiveErrors.Count})");
            foreach (string err in destructiveErrors)
                Debug.WriteLine($"[Task1-1] GradeTask: snapshot error: {err}");
        }

        /// <summary>プロジェクト別の COM 採点のみ（計測用に分離）。</summary>
        private static bool RunComChecker(int projectId, int taskId)
        {
            switch (projectId)
            {
                case 1:
                    var c1 = new PowerPointChecker1_1();
                    switch (taskId)
                    {
                        case 1: return c1.CheckTask_1_1_01();
                        case 2: return c1.CheckTask_1_1_02();
                        case 3: return c1.CheckTask_1_1_03();
                        case 4: return c1.CheckTask_1_1_04();
                        case 5: return c1.CheckTask_1_1_05();
                        case 6: return c1.CheckTask_1_1_06();
                        case 7: return c1.CheckTask_1_1_07();
                        case 8: return c1.CheckTask_1_1_08();
                        default: return false;
                    }
                case 2:
                    var c2 = new PowerPointChecker1_2();
                    switch (taskId)
                    {
                        case 1: return c2.CheckTask_1_2_01();
                        case 2: return c2.CheckTask_1_2_02();
                        case 3: return c2.CheckTask_1_2_03();
                        case 4: return c2.CheckTask_1_2_04();
                        case 5: return c2.CheckTask_1_2_05();
                        case 6: return c2.CheckTask_1_2_06();
                        case 7: return c2.CheckTask_1_2_07();
                        case 8: return c2.CheckTask_1_2_08();
                        default: return false;
                    }
                case 3:
                    var c3 = new PowerPointChecker1_3();
                    switch (taskId)
                    {
                        case 1: return c3.CheckTask_1_3_01();
                        case 2: return c3.CheckTask_1_3_02();
                        case 3: return c3.CheckTask_1_3_03();
                        case 4: return c3.CheckTask_1_3_04();
                        case 5: return c3.CheckTask_1_3_05();
                        case 6: return c3.CheckTask_1_3_06();
                        case 7: return c3.CheckTask_1_3_07();
                        default: return false;
                    }
                case 4:
                    var c4 = new PowerPointChecker1_4();
                    switch (taskId)
                    {
                        case 1: return c4.CheckTask_1_4_01();
                        case 2: return c4.CheckTask_1_4_02();
                        case 3: return c4.CheckTask_1_4_03();
                        case 4: return c4.CheckTask_1_4_04();
                        case 5: return c4.CheckTask_1_4_05();
                        case 6: return c4.CheckTask_1_4_06();
                        case 7: return c4.CheckTask_1_4_07();
                        case 8: return c4.CheckTask_1_4_08();
                        default: return false;
                    }
                case 5:
                    var c5 = new PowerPointChecker1_5();
                    switch (taskId)
                    {
                        case 1: return c5.CheckTask_1_5_01();
                        case 2: return c5.CheckTask_1_5_02();
                        case 3: return c5.CheckTask_1_5_03();
                        case 4: return c5.CheckTask_1_5_04();
                        case 5: return c5.CheckTask_1_5_05();
                        case 6: return c5.CheckTask_1_5_06();
                        case 7: return c5.CheckTask_1_5_07();
                        default: return false;
                    }
                case 6:
                    var c6 = new PowerPointChecker1_6();
                    switch (taskId)
                    {
                        case 1: return c6.CheckTask_1_6_01();
                        case 2: return c6.CheckTask_1_6_02();
                        case 3: return c6.CheckTask_1_6_03();
                        case 4: return c6.CheckTask_1_6_04();
                        case 5: return c6.CheckTask_1_6_05();
                        case 6: return c6.CheckTask_1_6_06();
                        case 7: return c6.CheckTask_1_6_07();
                        default: return false;
                    }
                case 7:
                    var c7 = new PowerPointChecker1_7();
                    switch (taskId)
                    {
                        case 1: return c7.CheckTask_1_7_01();
                        case 2: return c7.CheckTask_1_7_02();
                        case 3: return c7.CheckTask_1_7_03();
                        case 4: return c7.CheckTask_1_7_04();
                        case 5: return c7.CheckTask_1_7_05();
                        default: return false;
                    }
                case 8:
                    var c8 = new PowerPointChecker1_8();
                    switch (taskId)
                    {
                        case 1: return c8.CheckTask_1_8_01();
                        case 2: return c8.CheckTask_1_8_02();
                        case 3: return c8.CheckTask_1_8_03();
                        case 4: return c8.CheckTask_1_8_04();
                        case 5: return c8.CheckTask_1_8_05();
                        default: return false;
                    }
                case 9:
                    var c9 = new PowerPointChecker1_9();
                    switch (taskId)
                    {
                        case 1: return c9.CheckTask_1_9_01();
                        case 2: return c9.CheckTask_1_9_02();
                        case 3: return c9.CheckTask_1_9_03();
                        case 4: return c9.CheckTask_1_9_04();
                        case 5: return c9.CheckTask_1_9_05();
                        default: return false;
                    }
                case 10:
                    var c10 = new PowerPointChecker1_10();
                    switch (taskId)
                    {
                        case 1: return c10.CheckTask_1_10_01();
                        case 2: return c10.CheckTask_1_10_02();
                        case 3: return c10.CheckTask_1_10_03();
                        case 4: return c10.CheckTask_1_10_04();
                        case 5: return c10.CheckTask_1_10_05();
                        case 6: return c10.CheckTask_1_10_06();
                        case 7: return c10.CheckTask_1_10_07();
                        case 8: return c10.CheckTask_1_10_08();
                        default: return false;
                    }
                default:
                    return false;
            }
        }

        public void Dispose()
        {
            Dispose(true);
            GC.SuppressFinalize(this);
        }

        private void Dispose(bool disposing)
        {
            if (_disposed)
                return;
            if (disposing)
            {
                lock (PowerPointCheckerCommon.PowerPointComInteropSync)
                {
                    try
                    {
                        if (_activePresentation != null)
                        {
                            Marshal.ReleaseComObject(_activePresentation);
                            _activePresentation = null;
                        }
                    }
                    catch { }
                    try
                    {
                        if (_app != null)
                        {
                            Marshal.ReleaseComObject(_app);
                            _app = null;
                        }
                    }
                    catch { }
                }
            }
            _disposed = true;
        }
    }
}
