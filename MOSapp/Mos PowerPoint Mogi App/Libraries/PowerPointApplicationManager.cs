using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Libraries.Group1;
using PowerPointApp = Microsoft.Office.Interop.PowerPoint.Application;
using PowerPointPresentation = Microsoft.Office.Interop.PowerPoint.Presentation;

namespace Libraries
{
    /// <summary>
    /// PowerPoint 取得と試験終了時のクリーンアップ。
    /// WordApplicationManager 相当: PID／世代付きシャットダウンと Task 合流。
    /// </summary>
    public static class PowerPointApplicationManager
    {
        /// <summary>Excel/Word と同様、Quit 後は十分待ってから Kill する。</summary>
        private const int PowerPointQuitWaitMs = 10000;
        private const int PowerPointKillWaitMs = 5000;
        private const int PowerPointShutdownGateWaitMs = 12000;
        /// <summary>結果に戻るなど同期 Wait の上限。</summary>
        private const int SyncShutdownWaitMs = PowerPointQuitWaitMs + PowerPointKillWaitMs + 2000;

        /// <summary>一括採点後などの終了処理完了シグナル。初期は完了済み。</summary>
        private static readonly ManualResetEventSlim PowerPointShutdownFinished = new ManualResetEventSlim(true);

        /// <summary>進行中の終了 Task（ScoreAll と EndExam の二重起動を防ぐ）。</summary>
        private static readonly object ShutdownTaskGate = new object();
        private static Task _shutdownInFlightTask;

        /// <summary>試験で開いている PowerPoint の PID（Excel _examExcelPid / Word CurrentExamPid 相当）。</summary>
        private static int _currentExamPid;

        /// <summary>新規オープンのたびに進める。終了スレッドが新セッションを誤 Quit しないため。</summary>
        private static int _pptSessionGeneration;

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        /// <summary>試験セッション開始を記録する（オープン成功後）。</summary>
        public static void NoteExamSession(PowerPointApp app)
        {
            int pid = TryGetPowerPointProcessId(app);
            if (pid <= 0)
                pid = TryGetFirstPowerPointProcessId();
            Interlocked.Exchange(ref _currentExamPid, pid);
            int gen = Interlocked.Increment(ref _pptSessionGeneration);
            PowerPointLifecycleDiag.Log("NoteExamSession", $"pid={pid} gen={gen}");
        }

        public static int CurrentExamPid => Volatile.Read(ref _currentExamPid);

        public static int CurrentSessionGeneration => Volatile.Read(ref _pptSessionGeneration);

        /// <summary>
        /// 模試アプリ終了時: 試験 PID があれば PID／世代付きシャットダウンに委譲する。
        /// 全 POWERPNT 一括 Kill はしない。
        /// </summary>
        public static void ClosePowerPointApplicationForAppExit()
        {
            EnsureExamPidFromRotIfMissing();
            try
            {
                BeginShutdownPowerPointForEndExam("AppExit").Wait(SyncShutdownWaitMs);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("[ClosePowerPointApplicationForAppExit] Wait: " + ex.Message);
            }
        }

        /// <summary>
        /// 結果画面に戻るとき用: BeginShutdown に委譲（短い同期 Wait）。
        /// </summary>
        public static void ClosePowerPointForReturnToResult()
        {
            EnsureExamPidFromRotIfMissing();
            try
            {
                BeginShutdownPowerPointForEndExam("ReturnToResult").Wait(SyncShutdownWaitMs);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("[ClosePowerPointForReturnToResult] Wait: " + ex.Message);
            }
        }

        /// <summary>
        /// 終了処理開始前に PowerPoint を隠す（閉じる直後の白紙フラッシュ抑制）。
        /// </summary>
        public static void TryHideActivePowerPointApplication()
        {
            try
            {
                lock (PowerPointCheckerCommon.PowerPointComInteropSync)
                {
                    PowerPointApp app = TryGetActivePowerPointApplication();
                    if (app == null)
                        return;
                    try
                    {
                        app.Visible = Microsoft.Office.Core.MsoTriState.msoFalse;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine("[TryHideActivePowerPointApplication] " + ex.Message);
                    }
                    finally
                    {
                        try { Marshal.ReleaseComObject(app); } catch { /* ignore */ }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("[TryHideActivePowerPointApplication] " + ex.Message);
            }
        }

        /// <summary>
        /// 試験終了／一括採点後（Word BeginShutdownWordForEndExam 相当）: STA で保存→Quit→退出待ち。UI は待たない。
        /// 開始時点の試験 PID／世代だけを対象にし、新規オープンした PowerPoint は Quit しない。
        /// ScoreAll と EndExam の二重起動は進行中 Task に合流する。
        /// </summary>
        public static Task BeginShutdownPowerPointForEndExam(string logContext = "EndExam")
        {
            int knownPid = Interlocked.Exchange(ref _currentExamPid, 0);
            int generationAtStart = Volatile.Read(ref _pptSessionGeneration);

            lock (ShutdownTaskGate)
            {
                // PID を既に先発スレッドが持っている → 二発目は合流のみ（knownPid=0 の誤 Quit を防ぐ）
                if (knownPid <= 0
                    && _shutdownInFlightTask != null
                    && !_shutdownInFlightTask.IsCompleted)
                {
                    PowerPointLifecycleDiag.Log(
                        "BeginShutdownPowerPointForEndExam",
                        $"join-inflight ctx={logContext} gen={generationAtStart}");
                    return _shutdownInFlightTask;
                }

                PowerPointShutdownFinished.Reset();
                PowerPointLifecycleDiag.Log(
                    "BeginShutdownPowerPointForEndExam",
                    $"begin knownPid={knownPid} gen={generationAtStart} ctx={logContext}");

                var tcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                var thread = new Thread(() =>
                {
                    try
                    {
                        ShutdownPowerPointOnCurrentSta(logContext, knownPid, generationAtStart);
                        tcs.TrySetResult(true);
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine(
                            "[PowerPointApplicationManager] BeginShutdownPowerPointForEndExam: " + ex.Message);
                        tcs.TrySetResult(false);
                    }
                    finally
                    {
                        PowerPointShutdownFinished.Set();
                        PowerPointLifecycleDiag.Log(
                            "BeginShutdownPowerPointForEndExam",
                            "end knownPid=" + knownPid);
                    }
                })
                {
                    IsBackground = true,
                    Name = "PowerPointEndExamShutdown"
                };
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
                _shutdownInFlightTask = tcs.Task;
                return tcs.Task;
            }
        }

        /// <summary>
        /// 前の PowerPoint 終了処理が完了するまで待つ。タイムアウト時は false。
        /// </summary>
        public static bool WaitForPowerPointShutdownToCompleteBeforeOpening(
            int timeoutMs = PowerPointShutdownGateWaitMs)
        {
            if (PowerPointShutdownFinished.Wait(0))
                return true;

            Debug.WriteLine(
                $"[PowerPointApplicationManager] Waiting for previous PowerPoint shutdown (timeout={timeoutMs}ms)");
            return PowerPointShutdownFinished.Wait(timeoutMs);
        }

        /// <summary>
        /// Quit 後も同一 PID が残る場合に待機してから必要なら Kill する。
        /// Word EnsureWordProcessExited / Excel EnsureExcelProcessExited 相当。全 POWERPNT 一括 Kill はしない。
        /// </summary>
        public static void EnsurePowerPointProcessExited(
            int pid,
            int waitAfterQuitMs = PowerPointQuitWaitMs,
            int waitAfterKillMs = PowerPointKillWaitMs,
            string logContext = null)
        {
            string ctx = string.IsNullOrEmpty(logContext) ? nameof(EnsurePowerPointProcessExited) : logContext;
            if (pid <= 0)
            {
                var swUnknown = Stopwatch.StartNew();
                while (swUnknown.ElapsedMilliseconds < Math.Min(waitAfterQuitMs, 3000))
                {
                    if (Process.GetProcessesByName("POWERPNT").Length == 0)
                    {
                        Debug.WriteLine(
                            $"[{ctx}] PowerPoint exit ok (no pid, all gone) {swUnknown.ElapsedMilliseconds}ms");
                        return;
                    }
                    Thread.Sleep(200);
                }
                Debug.WriteLine(
                    $"[{ctx}] PowerPoint pid unknown; skip force-kill (remaining={Process.GetProcessesByName("POWERPNT").Length})");
                return;
            }

            var sw = Stopwatch.StartNew();
            Debug.WriteLine(
                $"[{ctx}] ppt-exit begin pid={pid} waitQuitMs={waitAfterQuitMs} waitKillMs={waitAfterKillMs}");

            if (WaitForProcessExitById(pid, waitAfterQuitMs))
            {
                Debug.WriteLine(
                    $"[{ctx}] ppt-exit ok how=wait-after-quit pid={pid} elapsed={sw.ElapsedMilliseconds}ms");
                return;
            }

            Debug.WriteLine(
                $"[{ctx}] PowerPoint PID {pid} still running after Quit; forcing kill.");
            bool killOk = TryKillProcessById(pid);
            bool exitedAfterKill = WaitForProcessExitById(pid, waitAfterKillMs);
            Debug.WriteLine(
                $"[{ctx}] ppt-exit {(exitedAfterKill ? "ok" : "FAILED")} how=kill killOk={(killOk ? "1" : "0")} pid={pid} elapsed={sw.ElapsedMilliseconds}ms");
        }

        /// <summary>PowerPoint.Application のプロセス ID（HWND 経由）。</summary>
        public static int TryGetPowerPointProcessId(PowerPointApp app)
        {
            if (app == null)
                return -1;

            IntPtr hwnd = IntPtr.Zero;
            try
            {
                hwnd = new IntPtr(app.HWND);
            }
            catch
            {
                return TryGetFirstPowerPointProcessId();
            }

            if (hwnd == IntPtr.Zero)
                return TryGetFirstPowerPointProcessId();

            try
            {
                GetWindowThreadProcessId(hwnd, out uint pid);
                if (pid != 0)
                    return (int)pid;
            }
            catch
            {
                /* ignore */
            }

            return TryGetFirstPowerPointProcessId();
        }

        /// <summary>
        /// 現在の STA 上で PowerPoint を保存終了する。knownPid と世代で試験インスタンスだけを対象にする。
        /// knownPid が無いときは ROT 上の PowerPoint を Quit しない（新セッション誤終了防止）。
        /// </summary>
        private static void ShutdownPowerPointOnCurrentSta(
            string logContext,
            int knownExamPid,
            int generationAtStart)
        {
            string ctx = string.IsNullOrEmpty(logContext) ? "ShutdownPowerPoint" : logContext;

            int genNow = Volatile.Read(ref _pptSessionGeneration);
            if (generationAtStart > 0 && genNow != generationAtStart)
            {
                PowerPointLifecycleDiag.Log(
                    ctx,
                    $"skip-Quit (session advanced) startGen={generationAtStart} nowGen={genNow} knownPid={knownExamPid}");
                if (knownExamPid > 0)
                    EnsurePowerPointProcessExited(
                        knownExamPid,
                        PowerPointQuitWaitMs,
                        PowerPointKillWaitMs,
                        ctx + ".oldPid");
                return;
            }

            if (knownExamPid <= 0)
            {
                PowerPointLifecycleDiag.Log(ctx, "skip-Quit (no knownPid)");
                return;
            }

            lock (PowerPointCheckerCommon.PowerPointComInteropSync)
            {
                PowerPointApp app = TryGetActivePowerPointApplication();
                int rotPid = -1;
                if (app != null)
                {
                    rotPid = TryGetPowerPointProcessId(app);
                    if (rotPid <= 0)
                        rotPid = TryGetFirstPowerPointProcessId();
                }

                bool isExamProcess = rotPid == knownExamPid;
                PowerPointLifecycleDiag.Log(
                    ctx,
                    $"rotPid={rotPid} knownPid={knownExamPid} isExam={isExamProcess} gen={generationAtStart}");

                if (app != null && isExamProcess)
                {
                    int pid = knownExamPid;
                    try
                    {
                        // Quit 前後に白紙ウィンドウが見えないよう先に隠す（閉じる／一括採点共通）。
                        try
                        {
                            app.Visible = Microsoft.Office.Core.MsoTriState.msoFalse;
                        }
                        catch { /* ignore */ }

                        try
                        {
                            app.DisplayAlerts =
                                Microsoft.Office.Interop.PowerPoint.PpAlertLevel.ppAlertsNone;
                        }
                        catch { /* ignore */ }

                        CloseOpenPresentationsSafe(app, ctx);

                        // 最後のファイルを閉じた直後に出る未保存の白紙を追加で閉じる。
                        for (int pass = 0; pass < 3; pass++)
                        {
                            CloseUnsavedBlankPresentations(app, ctx);
                            if (GetPresentationCountSafe(app) == 0)
                                break;
                            Thread.Sleep(150);
                        }

                        try
                        {
                            app.Quit();
                            Debug.WriteLine($"[{ctx}] Quit requested pid={pid}");
                        }
                        catch (NullReferenceException nre)
                        {
                            Debug.WriteLine($"[{ctx}] Quit NRE pid={pid}: {nre.Message}");
                        }
                        catch (Exception ex)
                        {
                            Debug.WriteLine($"[{ctx}] Quit failed pid={pid}: {ex.Message}");
                        }
                    }
                    finally
                    {
                        try { Marshal.ReleaseComObject(app); } catch { /* ignore */ }
                    }

                    EnsurePowerPointProcessExited(pid, PowerPointQuitWaitMs, PowerPointKillWaitMs, ctx);
                    return;
                }

                if (app != null)
                {
                    try { Marshal.ReleaseComObject(app); } catch { /* ignore */ }
                    PowerPointLifecycleDiag.Log(
                        ctx,
                        $"skip-Quit (not exam process) rotPid={rotPid} knownPid={knownExamPid}");
                }
                else
                {
                    PowerPointLifecycleDiag.Log(ctx, "no-rot knownPid=" + knownExamPid);
                }
            }

            EnsurePowerPointProcessExited(
                knownExamPid,
                PowerPointQuitWaitMs,
                PowerPointKillWaitMs,
                ctx + ".knownPid");
        }

        private static void CloseOpenPresentationsSafe(PowerPointApp pptApp, string ctx)
        {
            if (pptApp == null)
                return;

            const int maxAttempts = 25;
            int prevCount = GetPresentationCountSafe(pptApp);
            for (int attempt = 0; attempt < maxAttempts && GetPresentationCountSafe(pptApp) > 0; attempt++)
            {
                PowerPointPresentation openPres = null;
                try
                {
                    openPres = pptApp.Presentations[1];
                    try { openPres.Save(); } catch { /* ignore */ }
                    try { openPres.Close(); } catch { /* ignore */ }

                    int newCount = GetPresentationCountSafe(pptApp);
                    if (newCount >= prevCount)
                        break;
                    prevCount = newCount;
                }
                catch (COMException)
                {
                    break;
                }
                catch (NullReferenceException)
                {
                    break;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"[{ctx}] close presentation: {ex.Message}");
                    break;
                }
                finally
                {
                    if (openPres != null)
                    {
                        try { Marshal.ReleaseComObject(openPres); } catch { /* ignore */ }
                    }
                }
            }
        }

        /// <summary>
        /// パス無し／未保存の白紙プレゼンを閉じる（閉じる・一括採点後の残存対策）。
        /// </summary>
        private static void CloseUnsavedBlankPresentations(PowerPointApp pptApp, string ctx)
        {
            if (pptApp == null)
                return;

            int count = GetPresentationCountSafe(pptApp);
            for (int i = count; i >= 1; i--)
            {
                PowerPointPresentation pres = null;
                try
                {
                    pres = pptApp.Presentations[i];
                    if (!IsUnsavedBlankPresentation(pres))
                        continue;
                    try { pres.Saved = Microsoft.Office.Core.MsoTriState.msoTrue; } catch { /* ignore */ }
                    pres.Close();
                    Debug.WriteLine($"[{ctx}] closed unsaved blank presentation index={i}");
                }
                catch (Exception ex)
                {
                    Debug.WriteLine($"[{ctx}] CloseUnsavedBlankPresentations: {ex.Message}");
                }
                finally
                {
                    if (pres != null)
                    {
                        try { Marshal.ReleaseComObject(pres); } catch { /* ignore */ }
                    }
                }
            }
        }

        private static bool IsUnsavedBlankPresentation(PowerPointPresentation pres)
        {
            string fullName = null;
            try { fullName = pres.FullName; } catch { /* ignore */ }
            if (string.IsNullOrWhiteSpace(fullName))
                return true;
            return fullName.IndexOf("\\", StringComparison.Ordinal) < 0
                && fullName.IndexOf("/", StringComparison.Ordinal) < 0;
        }

        private static void EnsureExamPidFromRotIfMissing()
        {
            if (Volatile.Read(ref _currentExamPid) > 0)
                return;

            PowerPointApp app = null;
            try
            {
                app = TryGetActivePowerPointApplication();
                if (app == null)
                    return;

                int pid = TryGetPowerPointProcessId(app);
                if (pid > 0)
                {
                    Interlocked.Exchange(ref _currentExamPid, pid);
                    PowerPointLifecycleDiag.Log(
                        "EnsureExamPidFromRotIfMissing",
                        "pid=" + pid);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("[EnsureExamPidFromRotIfMissing] " + ex.Message);
            }
            finally
            {
                if (app != null)
                {
                    try { Marshal.ReleaseComObject(app); } catch { /* ignore */ }
                }
            }
        }

        private static int GetPresentationCountSafe(PowerPointApp pptApp)
        {
            try
            {
                return pptApp?.Presentations?.Count ?? 0;
            }
            catch (NullReferenceException)
            {
                return 0;
            }
            catch
            {
                return 0;
            }
        }

        private static PowerPointApp TryGetActivePowerPointApplication()
        {
            try
            {
                return (PowerPointApp)Marshal.GetActiveObject("PowerPoint.Application");
            }
            catch
            {
                return null;
            }
        }

        private static int TryGetFirstPowerPointProcessId()
        {
            try
            {
                foreach (Process p in Process.GetProcessesByName("POWERPNT"))
                {
                    try
                    {
                        if (!p.HasExited)
                            return p.Id;
                    }
                    catch
                    {
                        /* ignore */
                    }
                    finally
                    {
                        try { p.Dispose(); } catch { /* ignore */ }
                    }
                }
            }
            catch
            {
                /* ignore */
            }

            return -1;
        }

        private static bool IsProcessAlive(int pid)
        {
            if (pid <= 0)
                return false;
            try
            {
                using (var p = Process.GetProcessById(pid))
                    return p != null && !p.HasExited;
            }
            catch
            {
                return false;
            }
        }

        private static bool WaitForProcessExitById(int pid, int timeoutMs)
        {
            if (pid <= 0)
                return true;
            if (!IsProcessAlive(pid))
                return true;

            try
            {
                using (var p = Process.GetProcessById(pid))
                {
                    if (p.HasExited)
                        return true;
                    return p.WaitForExit(Math.Max(0, timeoutMs));
                }
            }
            catch
            {
                return !IsProcessAlive(pid);
            }
        }

        private static bool TryKillProcessById(int pid)
        {
            if (pid <= 0)
                return false;
            try
            {
                using (var p = Process.GetProcessById(pid))
                {
                    if (p.HasExited)
                        return true;
                    p.Kill();
                    return true;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[PowerPointApplicationManager] Kill pid={pid}: {ex.Message}");
                return false;
            }
        }
    }
}
