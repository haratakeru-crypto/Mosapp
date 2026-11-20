using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using Libraries;
using Libraries.Group1;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using Office = Microsoft.Office.Core;
using PptShape = Microsoft.Office.Interop.PowerPoint.Shape;

namespace PowerPointAddIn1
{
    public partial class ThisAddIn
    {
        private static readonly string CurrentTaskFilePath = Path.Combine(Path.GetTempPath(), "mos_ppt_current_task.txt");
        private static readonly string EvidenceFlushRequestPath = Path.Combine(Path.GetTempPath(), "mos_ppt_flush_evidence.txt");
        /// <summary>採点 ACK（PPLogReader.GetSnapshotAckPath と同一）。課題開始時ベースラインとは分離。</summary>
        private static readonly string SnapshotAckFilePath = Path.Combine(Path.GetTempPath(), "mos_ppt_snapshot_ack.txt");
        private const int CurrentTaskFieldCount = 5;
        /// <summary>最後に書き込んだ ACK 世代（同一 gen の重複書込を避ける）。</summary>
        private int _lastAckedSnapshotGen;

        /// <summary>
        /// current_task を読み取る（PPLogReader と同一条件: 5項目固定・途中書き込みは無視）。
        /// </summary>
        private static bool TryReadCurrentTaskFromFile(string path, out int projectId, out int taskId, out int exemptFlags, out int attemptNo, out int snapshotGen)
        {
            projectId = taskId = exemptFlags = attemptNo = snapshotGen = 0;
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
                return false;

            string line;
            try
            {
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var sr = new StreamReader(fs, Encoding.UTF8))
                    line = sr.ReadToEnd().Trim();
            }
            catch
            {
                return false;
            }

            if (string.IsNullOrEmpty(line))
                return false;

            string[] parts = line.Split(',');
            if (parts.Length != CurrentTaskFieldCount)
                return false;

            if (!int.TryParse(parts[0].Trim(), out projectId)) return false;
            if (!int.TryParse(parts[1].Trim(), out taskId)) return false;
            if (!int.TryParse(parts[2].Trim(), out exemptFlags)) return false;
            if (!int.TryParse(parts[3].Trim(), out attemptNo)) return false;
            if (!int.TryParse(parts[4].Trim(), out snapshotGen)) return false;
            if (attemptNo < 1) attemptNo = 1;
            if (snapshotGen < 0) snapshotGen = 0;
            return true;
        }

        private Timer _grayscalePollTimer;
        private bool _lastBlackAndWhite;
        /// <summary>8-5: グレースケールへ切り替わった直後の取りこぼしを減らす。既存の 500ms 確認は残す。</summary>
        private Timer _task8_5GrayFastPollTimer;
        private bool _task8_5GrayLogged;
        private bool _task8_5GraySeen;
        private bool _task8_5GrayWasOn;
        private Timer _slideSize8_3PollTimer;
        /// <summary>8-3: 16:9 へ変わった直後の取りこぼしを減らす。既存の 500ms と離脱前確認は残す。</summary>
        private Timer _task8_3FastPollTimer;
        private bool _task8_3SlideSizeLogged;
        private bool _task8_3SizeSeen;
        private bool _task8_3SizeWasMatch;
        private const float SlideSize8_3CmToPt = 72f / 2.54f;
        private const float SlideSize8_3ExpectedWidthCm = 25.4f;
        private const float SlideSize8_3ExpectedHeightCm = 14.288f;
        private const float SlideSize8_3DimensionTolerancePt = 1.5f;
        private const float SlideSize8_3AspectRatioTarget = 16f / 9f;
        private const float SlideSize8_3AspectRatioTolerance = 0.02f;
        private Timer _audio9_3PollTimer;
        private bool _task9_3PlayAcrossLogged;
        private bool _task9_3FadeOutLogged;
        private Timer _glow4_3PollTimer;
        /// <summary>4-3: 正しい光彩が付いた直後の取りこぼしを減らす。既存の1秒確認と離脱前確認は残す。</summary>
        private Timer _task4_3GlowFastPollTimer;
        private bool _task4_3GlowLogged;
        private bool _task4_3GlowSeen;
        private bool _task4_3GlowWasOn;
        private Timer _layout10_7PollTimer;
        private bool _task10_7Logged;
        /// <summary>類題セット1 / 1-3-1: 表スライドレイアウト適用の証跡。</summary>
        private bool _taskV1_3_1Logged;
        /// <summary>類題セット1 / 1-5-6: 表紙音声のスライド間再生／フェードイン証跡。</summary>
        private bool _taskV1_5_6PlayAcrossLogged;
        private bool _taskV1_5_6FadeInLogged;
        private static readonly string VariantSetFilePath = Path.Combine(Path.GetTempPath(), "mos_ppt_variant_set.txt");
        private Timer _printOptionsPollTimer;
        /// <summary>6-5 / 6-6: 印刷設定がそろった直後の取りこぼしを減らす。既存の1秒確認と離脱前確認は残す。</summary>
        private Timer _task6PrintFastPollTimer;
        private string _lastPrintPresFullName;
        private int _lastPrintOutputType = -1;
        private int _lastPrintCopies = -1;
        private int _lastPrintCollate = -1;
        private int _lastPrintColorType = -1;
        private bool _printOptionsInitialized;
        private bool _task5_1PrintLogged;
        private bool _task6_5PrintLogged;
        private bool _task6_6PrintLogged;
        private bool _task6_7PrintLogged;
        private bool _task11_7PrintLogged;

        private Timer _kiosk7_4PollTimer;
        private bool _task7_4KioskLogged;
        /// <summary>P7-3: アウトライン挿入（「まとめ」新規スライド）の AfterSlide=6 証跡。</summary>
        private Timer _task7_3PollTimer;
        private bool _task7_3AfterSlide6Logged;
        private List<int> _task7_3PrevSlideIds = new List<int>();
        private string _task7_3PrevPresentationKey;
        private Timer _task1_2To1_4PollTimer;
        private bool _task1_2Logged;
        private bool _task1_3Logged;
        private bool _task1_4Logged;
        private bool _task1_8Logged;
        private List<int> _task1_4PrevSlideIds = new List<int>();
        private string _task1_4PrevPresentationKey;

        private Timer _task2_1PollTimer;
        private bool _task2_1Logged;
        private const int P2_1EffectSplitHorizontalOut = 3585;

        private Timer _task2_2PollTimer;
        private bool _task2_2Logged;

        private Timer _task2_3PollTimer;
        private bool _task2_3Logged;
        private const int P2_3EffectSwitchRight = 3903;

        /// <summary>2-1〜2-3: 「すべてに適用」直後の取りこぼしを減らす短い確認。既存の 700ms と離脱前確認は残す。</summary>
        private Timer _task2TransitionFastPollTimer;

        private Timer _taskFilePollTimer;
        private int _taskFilePollIntervalMs = 500;
        private DateTime _lastHeartbeatWriteUtc = DateTime.MinValue;
        private int _currentTaskProjectId = -1;
        private int _currentTaskTaskId = -1;
        private int _currentTaskAttemptNo = 1;
        private int _currentSnapshotGen = 0;

        private const float PositionTolerancePt = 0.5f;

        /// <summary>現在タスク（VSTO が読み取った ProjectId, TaskId）。ログ記録時に使用。</summary>
        internal static int CurrentTaskProjectId { get; private set; } = -1;
        /// <summary>現在タスクの TaskId。</summary>
        internal static int CurrentTaskTaskId { get; private set; } = -1;

        private int _currentTaskExemptFlags = 0;

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            System.Diagnostics.Debug.WriteLine("[PowerPointAddIn1] Add-in started. Log file: " + Logger.GetLogFilePath());

            Logger.WriteVstoHeartbeat();

            _lastBlackAndWhite = false;
            _grayscalePollTimer = new Timer();
            _grayscalePollTimer.Interval = 500;
            _grayscalePollTimer.Tick += GrayscalePollTimer_Tick;
            _grayscalePollTimer.Start();

            _task8_5GrayFastPollTimer = new Timer();
            _task8_5GrayFastPollTimer.Interval = 200;
            _task8_5GrayFastPollTimer.Tick += Task8_5GrayFastPollTimer_Tick;
            _task8_5GrayFastPollTimer.Start();

            _task8_3SlideSizeLogged = false;
            _slideSize8_3PollTimer = new Timer();
            _slideSize8_3PollTimer.Interval = 500;
            _slideSize8_3PollTimer.Tick += SlideSize8_3PollTimer_Tick;
            _slideSize8_3PollTimer.Start();

            _task8_3FastPollTimer = new Timer();
            _task8_3FastPollTimer.Interval = 200;
            _task8_3FastPollTimer.Tick += SlideSize8_3PollTimer_Tick;
            _task8_3FastPollTimer.Start();

            _task5_1PrintLogged = false;
            _task6_5PrintLogged = false;
            _task6_6PrintLogged = false;
            _task6_7PrintLogged = false;
            _task11_7PrintLogged = false;
            _printOptionsPollTimer = new Timer();
            _printOptionsPollTimer.Interval = 1000;
            _printOptionsPollTimer.Tick += PrintOptionsPollTimer_Tick;
            _printOptionsPollTimer.Start();

            _task6PrintFastPollTimer = new Timer();
            _task6PrintFastPollTimer.Interval = 200;
            _task6PrintFastPollTimer.Tick += Task6PrintFastPollTimer_Tick;
            _task6PrintFastPollTimer.Start();

            _task9_3PlayAcrossLogged = false;
            _task9_3FadeOutLogged = false;
            _taskV1_5_6PlayAcrossLogged = false;
            _taskV1_5_6FadeInLogged = false;
            _audio9_3PollTimer = new Timer();
            _audio9_3PollTimer.Interval = 1000;
            _audio9_3PollTimer.Tick += Audio9_3PollTimer_Tick;
            _audio9_3PollTimer.Start();

            _task4_3GlowLogged = false;
            _glow4_3PollTimer = new Timer();
            _glow4_3PollTimer.Interval = 1000;
            _glow4_3PollTimer.Tick += Glow4_3PollTimer_Tick;
            _glow4_3PollTimer.Start();

            _task4_3GlowFastPollTimer = new Timer();
            _task4_3GlowFastPollTimer.Interval = 200;
            _task4_3GlowFastPollTimer.Tick += Task4_3GlowFastPollTimer_Tick;
            _task4_3GlowFastPollTimer.Start();

            _task10_7Logged = false;
            _taskV1_3_1Logged = false;
            _layout10_7PollTimer = new Timer();
            _layout10_7PollTimer.Interval = 1500;
            _layout10_7PollTimer.Tick += Layout10_7PollTimer_Tick;
            _layout10_7PollTimer.Start();

            _task7_4KioskLogged = false;
            _kiosk7_4PollTimer = new Timer();
            _kiosk7_4PollTimer.Interval = 1000;
            _kiosk7_4PollTimer.Tick += Kiosk7_4PollTimer_Tick;
            _kiosk7_4PollTimer.Start();

            _task7_3AfterSlide6Logged = false;
            _task7_3PrevSlideIds.Clear();
            _task7_3PrevPresentationKey = null;
            _task7_3PollTimer = new Timer();
            _task7_3PollTimer.Interval = 700;
            _task7_3PollTimer.Tick += Task7_3PollTimer_Tick;
            _task7_3PollTimer.Start();

            _task1_8Logged = false;
            _task1_2Logged = false;
            _task1_3Logged = false;
            _task1_4Logged = false;
            _task1_4PrevSlideIds.Clear();
            _task1_4PrevPresentationKey = null;
            _task1_2To1_4PollTimer = new Timer();
            _task1_2To1_4PollTimer.Interval = 700;
            _task1_2To1_4PollTimer.Tick += Task1_2To1_4PollTimer_Tick;
            _task1_2To1_4PollTimer.Start();

            _task2_1Logged = false;
            _task2_1PollTimer = new Timer();
            _task2_1PollTimer.Interval = 700;
            _task2_1PollTimer.Tick += Task2_1PollTimer_Tick;
            _task2_1PollTimer.Start();

            _task2_2Logged = false;
            _task2_2PollTimer = new Timer();
            _task2_2PollTimer.Interval = 700;
            _task2_2PollTimer.Tick += Task2_2PollTimer_Tick;
            _task2_2PollTimer.Start();

            _task2_3Logged = false;
            _task2_3PollTimer = new Timer();
            _task2_3PollTimer.Interval = 700;
            _task2_3PollTimer.Tick += Task2_3PollTimer_Tick;
            _task2_3PollTimer.Start();

            _task2TransitionFastPollTimer = new Timer();
            _task2TransitionFastPollTimer.Interval = 200;
            _task2TransitionFastPollTimer.Tick += Task2TransitionFastPollTimer_Tick;
            _task2TransitionFastPollTimer.Start();

            _taskFilePollTimer = new Timer();
            _taskFilePollTimer.Interval = _taskFilePollIntervalMs;
            _taskFilePollTimer.Tick += TaskFilePollTimer_Tick;
            _taskFilePollTimer.Start();
        }

        private void TaskFilePollTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                UpdateTaskFilePollInterval();
                WriteHeartbeatIfDue();

                // 採点アプリからの証跡フラッシュ要求（その場採点開始／一括前／プロジェクト遷移前）。
                ProcessEvidenceFlushRequest();

                if (!File.Exists(CurrentTaskFilePath))
                {
                    // 最終タスクでレビュー遷移時に current_task が消えるケースでも、
                    // 直前タスクの証跡を1回だけ再評価して確定する。
                    if (_currentTaskProjectId > 0 && _currentTaskTaskId > 0)
                    {
                        FlushEvidenceForTask(_currentTaskProjectId, _currentTaskTaskId);
                    }
                    _currentTaskProjectId = -1;
                    _currentTaskTaskId = -1;
                    _currentTaskAttemptNo = 1;
                    _currentSnapshotGen = 0;
                    _lastAckedSnapshotGen = 0;
                    return;
                }
                if (!TryReadCurrentTaskFromFile(CurrentTaskFilePath, out int projectId, out int taskId, out int exemptFlags, out int attemptNo, out int snapshotGen))
                    return;

                // 採点 ACK 要求（SnapshotGen>0）: 作業タスク状態・課題開始時ベースラインは一切変更しない。
                if (snapshotGen > 0)
                {
                    if (snapshotGen != _lastAckedSnapshotGen)
                    {
                        WriteSnapshotAckFile(projectId, taskId, attemptNo, snapshotGen, ReadActiveVariantSetNo());
                        _lastAckedSnapshotGen = snapshotGen;
                        System.Diagnostics.Debug.WriteLine(
                            $"[SnapshotAck] wrote P{projectId}-T{taskId}-A{attemptNo} gen={snapshotGen}");
                    }
                    return;
                }

                bool forceSnapshot = !File.Exists(SnapshotFilePath);

                bool taskIdentityChanged = projectId != _currentTaskProjectId
                    || taskId != _currentTaskTaskId
                    || attemptNo != _currentTaskAttemptNo;

                // 同一課題・試行の gen=0 再入場（採点後の EndScoringSession 等）では、
                // 既存の課題開始時ベースラインを保持し、完成後状態で上書きしない。
                if (!taskIdentityChanged
                    && snapshotGen == 0
                    && _currentSnapshotGen == 0
                    && !forceSnapshot)
                    return;

                // --- タスク切り替え時の処理 ---
                // ポーリング取りこぼし対策として、離脱直前に証跡タスクを即時再評価する。
                if (taskIdentityChanged && _currentTaskProjectId > 0 && _currentTaskTaskId > 0)
                {
                    FlushEvidenceForTask(_currentTaskProjectId, _currentTaskTaskId);
                }

                // 新しいタスクを開始する前に、直前のタスクの破壊的操作チェックを行う
                // ※ project-task-attempt が変わったときのみ
                // ※ SnapshotGen が 0→0 の通常 UI 遷移のみ
                // ※ プロジェクトIDが変わる場合は、比較対象のプレゼンテーションが異なるためスキップする
                if (taskIdentityChanged
                    && _currentTaskProjectId != -1
                    && !forceSnapshot
                    && projectId == _currentTaskProjectId
                    && _currentSnapshotGen == 0
                    && snapshotGen == 0)
                {
                    System.Diagnostics.Debug.WriteLine(
                        $"[DestructiveBoundary] prev={_currentTaskProjectId},{_currentTaskTaskId},{_currentTaskAttemptNo},gen={_currentSnapshotGen} " +
                        $"new={projectId},{taskId},{attemptNo},gen={snapshotGen}");
                    CheckAndLogDestructiveOperations(_currentTaskProjectId, _currentTaskTaskId, _currentTaskAttemptNo, _currentTaskExemptFlags);
                }

                _currentTaskProjectId = projectId;
                _currentTaskTaskId = taskId;
                _currentTaskExemptFlags = exemptFlags;
                _currentTaskAttemptNo = attemptNo;
                _currentSnapshotGen = 0;
                if (!(projectId == 1 && taskId == 2)) _task1_2Logged = false;
                if (!(projectId == 1 && taskId == 3)) _task1_3Logged = false;
                if (!(projectId == 3 && taskId == 1)) _taskV1_3_1Logged = false;
                if (!(projectId == 5 && taskId == 6))
                {
                    _taskV1_5_6PlayAcrossLogged = false;
                    _taskV1_5_6FadeInLogged = false;
                }
                if (!(projectId == 1 && taskId == 4))
                {
                    _task1_4Logged = false;
                    _task1_4PrevSlideIds.Clear();
                    _task1_4PrevPresentationKey = null;
                }
                if (!(projectId == 1 && taskId == 8)) _task1_8Logged = false;
                if (!(projectId == 4 && taskId == 3))
                {
                    _task4_3GlowLogged = false;
                    _task4_3GlowSeen = false;
                    _task4_3GlowWasOn = false;
                }
                if (!(projectId == 7 && taskId == 4) && !(projectId == 6 && taskId == 3)) _task7_4KioskLogged = false;
                if (!(projectId == 7 && taskId == 3))
                {
                    _task7_3AfterSlide6Logged = false;
                    _task7_3PrevSlideIds.Clear();
                    _task7_3PrevPresentationKey = null;
                }
                if (!(projectId == 6 && taskId == 5)) _task6_5PrintLogged = false;
                if (!(projectId == 6 && taskId == 6)) _task6_6PrintLogged = false;
                if (!(projectId == 6 && taskId == 7)) _task6_7PrintLogged = false;
                if (!(projectId == 8 && taskId == 3))
                {
                    _task8_3SlideSizeLogged = false;
                    _task8_3SizeSeen = false;
                    _task8_3SizeWasMatch = false;
                }
                if (!(projectId == 8 && taskId == 5))
                {
                    _task8_5GrayLogged = false;
                    _task8_5GraySeen = false;
                    _task8_5GrayWasOn = false;
                }
                if (!(projectId == 2 && taskId == 1)) _task2_1Logged = false;
                if (!(projectId == 2 && taskId == 2)) _task2_2Logged = false;
                if (!(projectId == 2 && taskId == 3)) _task2_3Logged = false;
                if (!(projectId == 9 && taskId == 3))
                {
                    _task9_3PlayAcrossLogged = false;
                    _task9_3FadeOutLogged = false;
                }

                CurrentTaskProjectId = projectId;
                CurrentTaskTaskId = taskId;
                if (taskIdentityChanged && projectId == 8 && taskId == 3)
                    CaptureTask8_3SizeBaseline();
                if (taskIdentityChanged && projectId == 8 && taskId == 5)
                    CaptureTask8_5GrayscaleBaseline();
                if (taskIdentityChanged && projectId == 4 && taskId == 3)
                    CaptureTask4_3GlowBaseline();
                Logger.SetCurrentTaskContext(projectId, taskId, attemptNo);
                Logger.LogTaskStart(projectId, taskId, attemptNo);
                TakeUnifiedSnapshot();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[TaskFilePoll] " + ex.Message);
            }
        }

        /// <summary>
        /// 一括採点中だけcurrent_task監視を100～150msにする。
        /// 心拍は採点中でも最低500ms間隔を維持し、通常試験では従来どおり500msのままにする。
        /// </summary>
        private void UpdateTaskFilePollInterval()
        {
            bool fastPoll = false;
            try
            {
                fastPoll = File.Exists(Path.Combine(Path.GetTempPath(), "mos_ppt_batch_scoring_fast_poll.txt"));
            }
            catch { }

            int desiredIntervalMs = fastPoll ? 150 : 500;
            if (desiredIntervalMs == _taskFilePollIntervalMs || _taskFilePollTimer == null)
                return;

            _taskFilePollIntervalMs = desiredIntervalMs;
            _taskFilePollTimer.Interval = desiredIntervalMs;
        }

        private void WriteHeartbeatIfDue()
        {
            DateTime now = DateTime.UtcNow;
            if ((now - _lastHeartbeatWriteUtc).TotalMilliseconds < 500)
                return;

            Logger.WriteVstoHeartbeat();
            _lastHeartbeatWriteUtc = now;
        }

        private static readonly string SnapshotFilePath = Path.Combine(Path.GetTempPath(), "mos_ppt_snapshot.txt");
        private static readonly string DestructiveLogPath = Path.Combine(Path.GetTempPath(), "mos_ppt_destructive_errors.log");

        private void TakeUnifiedSnapshot()
        {
            try
            {
                // 課題開始時ベースライン専用。採点 ACK（gen>0）経路からは呼ばない。
                var status = CaptureCurrentStatus(CurrentTaskProjectId, CurrentTaskTaskId);
                if (status == null) return;
                status.SnapshotGen = 0;
                status.VariantSetNo = ReadActiveVariantSetNo();
                SaveSnapshot(status);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[TakeSnapshot] " + ex.Message);
            }
        }

        /// <summary>採点 ACK を原子的に書き込む（PPLogReader.WriteSnapshotAck と同形式）。</summary>
        private static void WriteSnapshotAckFile(
            int projectId, int taskId, int attemptNo, int snapshotGen, int variantSetNo)
        {
            try
            {
                if (attemptNo < 1) attemptNo = 1;
                if (snapshotGen < 1) return;
                if (variantSetNo < 0) variantSetNo = 0;
                string content =
                    $"TaskId:{projectId},{taskId}\n" +
                    $"AttemptNo:{attemptNo}\n" +
                    $"SnapshotGen:{snapshotGen}\n" +
                    $"VariantSetNo:{variantSetNo}\n";
                string tempPath = SnapshotAckFilePath + ".tmp";
                File.WriteAllText(tempPath, content, new UTF8Encoding(false));
                try
                {
                    if (File.Exists(SnapshotAckFilePath))
                        File.Replace(tempPath, SnapshotAckFilePath, null);
                    else
                        File.Move(tempPath, SnapshotAckFilePath);
                }
                catch
                {
                    try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
                    throw;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[WriteSnapshotAckFile] " + ex.Message);
            }
        }

        private SnapshotData CaptureCurrentStatus(int pid, int tid)
        {
            try
            {
                if (Application == null) return null;
                PowerPoint.Presentation pres = null;
                try { pres = Application.ActivePresentation; } catch { }
                if (pres == null) return null;

                var data = new SnapshotData
                {
                    ProjectId = pid,
                    TaskId = tid,
                    AttemptNo = _currentTaskAttemptNo,
                    SnapshotGen = 0,
                    VariantSetNo = ReadActiveVariantSetNo()
                };
                try { data.PresentationKey = pres.FullName ?? string.Empty; } catch { data.PresentationKey = string.Empty; }
                var slides = pres.Slides;
                if (slides != null)
                {
                    data.SlidesCount = slides.Count;
                    for (int i = 1; i <= data.SlidesCount; i++)
                    {
                        PowerPoint.Slide slide = slides[i];
                        data.SlideNames.Add(slide.Name);
                        
                        PowerPoint.Shapes shapes = slide.Shapes;
                        data.ShapesCounts[i] = shapes.Count;
                        
                        long slideTextLength = 0;
                        for (int j = 1; j <= shapes.Count; j++)
                        {
                            PowerPoint.Shape shape = shapes[j];
                            try
                            {
                                // Text Check (TextFrame2 priority)
                                try {
                                    dynamic tf2 = shape.TextFrame2;
                                    if (tf2 != null && (int)tf2.HasText == -1) slideTextLength += tf2.TextRange.Length;
                                    else if (shape.HasTextFrame == Office.MsoTriState.msoTrue && shape.TextFrame.HasText == Office.MsoTriState.msoTrue)
                                        slideTextLength += shape.TextFrame.TextRange.Length;
                                } catch { }

                                // Position Check
                                if (IsImageOrPlaceholder(shape))
                                {
                                    string key = $"{i}_{shape.Id}";
                                    data.ShapePositions[key] = Tuple.Create(shape.Left, shape.Top, shape.Width, shape.Height);
                                }
                            }
                            catch { }
                            finally { Marshal.ReleaseComObject(shape); }
                        }
                        
                        int animCount = 0;
                        try { animCount = slide.TimeLine.MainSequence.Count; } catch { }
                        data.AnimationCounts[i] = animCount;
                        data.TotalTextLength += slideTextLength;
                        data.SlideTextLengths[i] = slideTextLength;

                        Marshal.ReleaseComObject(shapes);
                        Marshal.ReleaseComObject(slide);
                    }
                    Marshal.ReleaseComObject(slides);
                }
                return data;
            }
            catch { return null; }
        }

        private List<string> CompareSnapshots(SnapshotData start, SnapshotData current, int exemptFlagsInt)
        {
            var errors = new List<string>();
            var flags = (PPValidationExemptFlags)exemptFlagsInt;

            if (UsesSlideIndexMapping(start.ProjectId, start.TaskId))
            {
                if (!IsSlidesCountValidForTask(start.ProjectId, start.TaskId, start.SlidesCount, current.SlidesCount))
                    errors.Add("SlidesCount changed");
            }
            else if (!flags.HasFlag(PPValidationExemptFlags.SlidesCount))
            {
                if (current.SlidesCount != start.SlidesCount) errors.Add("SlidesCount changed");
            }

            if (!flags.HasFlag(PPValidationExemptFlags.ShapesCount))
            {
                foreach (var kvp in start.ShapesCounts)
                {
                    int currentSlide = MapSnapshotSlideToCurrent(start.ProjectId, start.TaskId, kvp.Key, start.SlidesCount, current.SlidesCount);
                    if (current.ShapesCounts.ContainsKey(currentSlide) && current.ShapesCounts[currentSlide] != kvp.Value)
                        errors.Add($"ShapesCount on Slide {currentSlide} changed");
                }
            }
            else
            {
                foreach (var kvp in start.ShapesCounts)
                {
                    int snapshotSlide = kvp.Key;
                    int currentSlide = MapSnapshotSlideToCurrent(start.ProjectId, start.TaskId, snapshotSlide, start.SlidesCount, current.SlidesCount);
                    int allowedDelta = GetAllowedShapesCountDelta(start.ProjectId, start.TaskId, currentSlide);
                    if (allowedDelta != int.MaxValue)
                    {
                        if (current.ShapesCounts.ContainsKey(currentSlide))
                        {
                            int actualDelta = current.ShapesCounts[currentSlide] - kvp.Value;
                            if (!IsAllowedShapesCountDelta(start.ProjectId, start.TaskId, currentSlide, allowedDelta, actualDelta))
                            {
                                errors.Add(FormatDestructiveShapesCountMessage(currentSlide, start.ProjectId, start.TaskId, allowedDelta, actualDelta));
                            }
                        }
                    }
                }
            }

            if (!flags.HasFlag(PPValidationExemptFlags.TextLength))
            {
                if (current.TotalTextLength != start.TotalTextLength) errors.Add("TotalTextLength changed");
            }
            else
            {
                foreach (var kvp in start.SlideTextLengths)
                {
                    int snapshotSlide = kvp.Key;
                    int currentSlide = MapSnapshotSlideToCurrent(start.ProjectId, start.TaskId, snapshotSlide, start.SlidesCount, current.SlidesCount);
                    int allowedDelta = GetAllowedTextLengthDelta(start.ProjectId, start.TaskId, currentSlide);
                    if (allowedDelta != int.MaxValue)
                    {
                        if (current.SlideTextLengths.ContainsKey(currentSlide))
                        {
                            long actualDelta = current.SlideTextLengths[currentSlide] - kvp.Value;
                            if (!IsAllowedTextLengthDelta(start.ProjectId, start.TaskId, currentSlide, allowedDelta, actualDelta))
                            {
                                errors.Add(FormatDestructiveTextLengthMessage(currentSlide, start.ProjectId, start.TaskId, allowedDelta, actualDelta));
                            }
                        }
                    }
                }
            }

            // 図形座標・サイズの比較
            bool exemptFullShapePosition = flags.HasFlag(PPValidationExemptFlags.ShapePosition);
            bool perSlideShapePositionExempt = UsesPerSlideShapePositionExempt(start.ProjectId, start.TaskId);
            bool onlyNewShapesExempt = IsShapePositionExemptForNewShapesOnly(start.ProjectId, start.TaskId);
            int allowedExistingChangesCount = GetAllowedExistingShapePositionChangeCount(start.ProjectId, start.TaskId);

            if (!exemptFullShapePosition || onlyNewShapesExempt || allowedExistingChangesCount >= 0 || perSlideShapePositionExempt)
            {
                int changedExistingShapesCount = 0;
                foreach (var kvp in start.ShapePositions)
                {
                    int snapshotSlide = 0;
                    var slideParts = kvp.Key.Split('_');
                    if (slideParts.Length > 0)
                        int.TryParse(slideParts[0], out snapshotSlide);

                    int currentSlide = MapSnapshotSlideToCurrent(start.ProjectId, start.TaskId, snapshotSlide, start.SlidesCount, current.SlidesCount);
                    string currentKey = slideParts.Length > 1
                        ? currentSlide + "_" + slideParts[1]
                        : kvp.Key;

                    if (!current.ShapePositions.ContainsKey(currentKey))
                        continue;

                    var cPos = current.ShapePositions[currentKey];
                    var sPos = kvp.Value;
                    if (Math.Abs(cPos.Item1 - sPos.Item1) > PositionTolerancePt ||
                        Math.Abs(cPos.Item2 - sPos.Item2) > PositionTolerancePt ||
                        Math.Abs(cPos.Item3 - sPos.Item3) > PositionTolerancePt ||
                        Math.Abs(cPos.Item4 - sPos.Item4) > PositionTolerancePt)
                    {
                        bool slideShapePositionExempt = exemptFullShapePosition
                            && (!perSlideShapePositionExempt
                                || IsShapePositionExemptForSlide(start.ProjectId, start.TaskId, currentSlide));

                        if (slideShapePositionExempt)
                        {
                            if (onlyNewShapesExempt)
                            {
                                errors.Add($"不正な図形変更: 指示外の既存図形(ID:{currentKey})の位置・サイズが変更されています。");
                            }
                            else if (allowedExistingChangesCount >= 0)
                            {
                                changedExistingShapesCount++;
                                if (changedExistingShapesCount > allowedExistingChangesCount)
                                {
                                    errors.Add($"上限超過の図形変更: 許可された数以上の既存図形(ID:{currentKey})が変更されています。");
                                }
                            }
                        }
                        else
                        {
                            errors.Add($"Shape position/size changed on Slide {currentSlide} (ID:{currentKey})");
                        }
                    }
                }
            }
            return errors;
        }

        private static bool IsAllowedShapesCountDelta(int projectId, int taskId, int slideIndex, int allowedDelta, int actualDelta)
        {
            if (ReadActiveVariantSetNo() > 0)
            {
                if (allowedDelta == int.MaxValue) return true;
                return actualDelta == allowedDelta;
            }

            if (allowedDelta == int.MaxValue) return true;

            // P3-4: Slide 1 only: allow 0 or +1.
            if (projectId == 3 && taskId == 4 && slideIndex == 1)
            {
                return actualDelta == 0 || actualDelta == 1;
            }

            // P3-6: allow 0..+3（途中の1〜2件挿入は破壊にせずチェッカー詳細理由へ）。
            if (projectId == 3 && taskId == 6)
            {
                return actualDelta >= 0 && actualDelta <= 3;
            }

            // P3-7: Slide 2: allow 0..+2（1件だけ=+1 は破壊にせず。正答2件=+2）。
            // Slide 1: allow 0 or +1 (section zoom side effect).
            if (projectId == 3 && taskId == 7 && slideIndex == 2)
            {
                return actualDelta >= 0 && actualDelta <= 2;
            }
            if (projectId == 3 && taskId == 7 && slideIndex == 1)
            {
                return actualDelta == 0 || actualDelta == 1;
            }

            // P5-5: Slide 6 only: allow 0..-2（2つグループ=-1 は破壊にせず。正答3つ=-2）。
            if (projectId == 5 && taskId == 5 && slideIndex == 6)
            {
                return actualDelta <= 0 && actualDelta >= -2;
            }

            return actualDelta == allowedDelta;
        }

        private static bool IsAllowedTextLengthDelta(int projectId, int taskId, int slideIndex, int allowedDelta, long actualDelta)
        {
            if (allowedDelta == int.MaxValue) return true;

            return actualDelta == allowedDelta;
        }

        private static string FormatDestructiveShapesCountMessage(int slideIndex, int projectId, int taskId, int allowedDelta, int actualDelta)
        {
            if (projectId == 3 && taskId == 4 && slideIndex == 1)
            {
                return $"不正な図形操作: スライド {slideIndex} で指示外の図形の増減が検知されました（許容: 図形数の変化は 0 または +1、実際の変化: {actualDelta}）";
            }
            if (projectId == 3 && taskId == 6)
            {
                return $"不正な図形操作: スライド {slideIndex} で指示外の図形の増減が検知されました（許容: 図形数の変化は 0〜+3、実際の変化: {actualDelta}）";
            }
            if (projectId == 3 && taskId == 7 && slideIndex == 2)
            {
                return $"不正な図形操作: スライド {slideIndex} で指示外の図形の増減が検知されました（許容: 図形数の変化は 0〜+2、実際の変化: {actualDelta}）";
            }
            if (projectId == 3 && taskId == 7 && slideIndex == 1)
            {
                return $"不正な図形操作: スライド {slideIndex} で指示外の図形の増減が検知されました（許容: 図形数の変化は 0 または +1、実際の変化: {actualDelta}）";
            }
            if (projectId == 5 && taskId == 5 && slideIndex == 6)
            {
                return $"不正な図形操作: スライド {slideIndex} で指示外の図形の増減が検知されました（許容: 図形数の変化は 0〜-2、実際の変化: {actualDelta}）";
            }
            return $"不正な図形操作: スライド {slideIndex} で指示外の図形の増減が検知されました（期待される変化数: {allowedDelta}、実際: {actualDelta}）";
        }

        private static string FormatDestructiveTextLengthMessage(int slideIndex, int projectId, int taskId, int allowedDelta, long actualDelta)

        {

            return $"不正なテキスト変更: スライド {slideIndex} で指示外のテキスト変更が検知されました（期待される文字数変化: {allowedDelta}、実際: {actualDelta}）";

        }

        private static bool HasTask1_8SummaryZoomExecutedGlobally()
        {
            string evidencePath = Path.Combine(Path.GetTempPath(), "mos_ppt_task_evidence.txt");
            string logPath = Path.Combine(Path.GetTempPath(), "mos_ppt_log.txt");
            return FileContainsMarker(evidencePath, "[Task1-8] SummaryZoom")
                || FileContainsMarker(logPath, "[Task1-8] SummaryZoom");
        }

        private static bool FileContainsMarker(string path, string marker)
        {
            if (string.IsNullOrEmpty(path) || string.IsNullOrEmpty(marker) || !File.Exists(path))
                return false;
            try
            {
                return File.ReadAllLines(path).Any(line =>
                    line != null && line.IndexOf(marker, StringComparison.OrdinalIgnoreCase) >= 0);
            }
            catch
            {
                return false;
            }
        }

        private static int GetProject1AdjustedSlideNumber(int logicalSlideNumber)
        {
            if (logicalSlideNumber > 1 && HasTask1_8SummaryZoomExecutedGlobally())
                return logicalSlideNumber + 1;
            return logicalSlideNumber;
        }

        private static bool IsProject1Task1_3TargetSlide(int slideIndex)
        {
            return slideIndex == GetProject1AdjustedSlideNumber(5);
        }

        private const int Project1Task1_8InsertSlideIndex = 2;
        private const int Project1Task1_1InsertAtLogical = 4;

        private static int GetProject1Task1_1OffsetAfterSlide1()
        {
            return HasTask1_8SummaryZoomExecutedGlobally() ? 1 : 0;
        }

        private static int GetProject1Task1_1InsertSlideIndex()
        {
            return Project1Task1_1InsertAtLogical + GetProject1Task1_1OffsetAfterSlide1();
        }

        private static bool IsProject1Task1_1TargetSlide(int currentSlideIndex)
        {
            return currentSlideIndex == GetProject1Task1_1InsertSlideIndex();
        }

        private static bool IsProject1Task1_1InsertApplied(int snapshotSlidesCount, int currentSlidesCount)
        {
            return currentSlidesCount == snapshotSlidesCount + 1;
        }

        private static bool IsProject1Task1_1SnapshotPostInsert(int snapshotSlidesCount, int currentSlidesCount)
        {
            return currentSlidesCount == snapshotSlidesCount;
        }

        private static bool UsesSlideIndexMapping(int projectId, int taskId)
        {
            if (ReadActiveVariantSetNo() > 0)
                return false;
            return projectId == 1 && (taskId == 1 || taskId == 8);
        }

        private static bool IsSlidesCountValidForTask(int projectId, int taskId, int snapshotSlidesCount, int currentSlidesCount)
        {
            if (ReadActiveVariantSetNo() > 0)
                return currentSlidesCount == snapshotSlidesCount;

            if (projectId == 1 && (taskId == 1 || taskId == 8))
            {
                if (taskId == 1)
                {
                    return IsProject1Task1_1InsertApplied(snapshotSlidesCount, currentSlidesCount)
                        || IsProject1Task1_1SnapshotPostInsert(snapshotSlidesCount, currentSlidesCount);
                }
                return currentSlidesCount == snapshotSlidesCount || currentSlidesCount == snapshotSlidesCount + 1;
            }
            return currentSlidesCount == snapshotSlidesCount;
        }

        private static bool IsProject1Task1_8InsertApplied(int snapshotSlidesCount, int currentSlidesCount)
        {
            return currentSlidesCount == snapshotSlidesCount + 1;
        }

        private static int MapProject1Task1_1SnapshotToCurrent(int snapshotSlideIndex)
        {
            int offset = GetProject1Task1_1OffsetAfterSlide1();
            if (snapshotSlideIndex < Project1Task1_1InsertAtLogical)
                return snapshotSlideIndex + (snapshotSlideIndex >= 2 ? offset : 0);
            return snapshotSlideIndex + 1 + offset;
        }

        private static int MapSnapshotSlideToCurrent(
            int projectId,
            int taskId,
            int snapshotSlideIndex,
            int snapshotSlidesCount,
            int currentSlidesCount)
        {
            if (ReadActiveVariantSetNo() > 0)
                return snapshotSlideIndex;

            if (projectId == 1 && taskId == 1)
            {
                if (IsProject1Task1_1InsertApplied(snapshotSlidesCount, currentSlidesCount))
                    return MapProject1Task1_1SnapshotToCurrent(snapshotSlideIndex);
                return snapshotSlideIndex;
            }
            if (projectId == 1 && taskId == 8)
            {
                if (IsProject1Task1_8InsertApplied(snapshotSlidesCount, currentSlidesCount))
                {
                    if (snapshotSlideIndex >= Project1Task1_8InsertSlideIndex)
                        return snapshotSlideIndex + 1;
                    return snapshotSlideIndex;
                }
                return snapshotSlideIndex;
            }
            return snapshotSlideIndex;
        }

        private static bool IsProject1Task1_8TargetSlide(int currentSlideIndex)
        {
            return currentSlideIndex == Project1Task1_8InsertSlideIndex;
        }

        private static bool UsesPerSlideShapePositionExempt(int projectId, int taskId)
        {
            if (ReadActiveVariantSetNo() > 0)
                return false;
            return projectId == 1 && (taskId == 1 || taskId == 3 || taskId == 8);
        }

        private static bool IsShapePositionExemptForSlide(int projectId, int taskId, int slideIndex)
        {
            if (ReadActiveVariantSetNo() > 0)
                return false;
            if (projectId == 1 && taskId == 1)
                return IsProject1Task1_1TargetSlide(slideIndex);
            if (projectId == 1 && taskId == 3)
                return IsProject1Task1_3TargetSlide(slideIndex);
            if (projectId == 1 && taskId == 8)
                return IsProject1Task1_8TargetSlide(slideIndex);
            return false;
        }

        private bool IsShapePositionExemptForNewShapesOnly(int projectId, int taskId)
        {
            // 類題: ShapePosition 免除時は既存図形の移動も許可（教材 NewShapesOnly を流用しない）
            if (ReadActiveVariantSetNo() > 0)
                return false;
            if (projectId == 3 && (taskId == 1 || taskId == 3 || taskId == 4 || taskId == 6)) return true;
            if (projectId == 5 && (taskId == 3 || taskId == 4 || taskId == 5)) return true; // P5-3, P5-4, P5-5
            if (projectId == 9 && taskId == 4) return true; // P9-4
            if (projectId == 10 && taskId == 6) return true; // P10-6
            return false;
        }

        private int GetAllowedExistingShapePositionChangeCount(int projectId, int taskId)
        {
            // 類題: 既存図形変更の上限なし（免除フラグに委ねる）
            if (ReadActiveVariantSetNo() > 0)
                return -1;
            if (projectId == 4 && taskId == 5) return 1; // P4-5
            if (projectId == 4 && taskId == 6) return 1; // P4-6
            if (projectId == 4 && taskId == 8) return 1; // P4-8
            if (projectId == 5 && taskId == 1) return 4; // P5-1 丸4個右端揃え
            if (projectId == 5 && taskId == 2) return 1; // P5-2
            if (projectId == 3 && taskId == 5) return 1; // P3-5
            // P3-7: section zoom side effects on multiple slides — no cap (-1). ShapesCount still strict per slide.
            if (projectId == 11 && taskId == 6) return 1; // 11-6
            return -1;
        }

        private int GetAllowedShapesCountDelta(int projectId, int taskId, int slideIndex)
        {
            if (ReadActiveVariantSetNo() > 0)
                return int.MaxValue;

            if (projectId == 3 && taskId == 1) return slideIndex == 7 ? 0 : 0; // P3-1
            if (projectId == 3 && taskId == 3) return slideIndex == 6 ? 0 : 0; // P3-3
            if (projectId == 3 && taskId == 4) return slideIndex == 1 ? 1 : 0; // P3-4
            if (projectId == 3 && taskId == 6) return 0;                       // P3-6
            if (projectId == 3 && taskId == 7)
            {
                if (slideIndex == 2) return 2; // P3-7 section zoom x2
                if (slideIndex == 1) return 1; // P3-7 section side effect
                return 0;
            }
            if (projectId == 5 && taskId == 3) return 0;                       // P5-3
            if (projectId == 5 && taskId == 5) return slideIndex == 6 ? -2 : 0; // P5-5
            if (projectId == 9 && taskId == 4) return slideIndex == 2 ? 0 : 0; // P9-4
            if (projectId == 1 && taskId == 1)
                return IsProject1Task1_1TargetSlide(slideIndex) ? int.MaxValue : 0;
            if (projectId == 1 && taskId == 3)
                return IsProject1Task1_3TargetSlide(slideIndex) ? int.MaxValue : 0;
            if (projectId == 1 && taskId == 8)
                return IsProject1Task1_8TargetSlide(slideIndex) ? int.MaxValue : 0;

            return int.MaxValue;
        }

        private int GetAllowedTextLengthDelta(int projectId, int taskId, int slideIndex)
        {
            int variantSetNo = ReadActiveVariantSetNo();
            if (variantSetNo > 0)
            {
                // 類題1-3: スライド1の吹き出しのみ無制限、他スライドは厳格
                if (variantSetNo == 1 && projectId == 1 && taskId == 3)
                    return slideIndex == 1 ? int.MaxValue : 0;
                return int.MaxValue;
            }

            if (projectId == 1 && taskId == 1)
                return IsProject1Task1_1TargetSlide(slideIndex) ? int.MaxValue : 0;
            if (projectId == 1 && taskId == 3)
                return IsProject1Task1_3TargetSlide(slideIndex) ? int.MaxValue : 0;
            if (projectId == 1 && taskId == 8)
                return IsProject1Task1_8TargetSlide(slideIndex) ? int.MaxValue : 0;
            if (projectId == 4 && taskId == 1)
                return slideIndex == 1 ? int.MaxValue : 0; // P4-1

            // 変換、削除、インポートなど文字数が可変なものはチェックを省略
            return int.MaxValue;
        }

        private void SaveSnapshot(SnapshotData data)
        {
            try
            {
                // 課題開始時ベースライン専用（常に SnapshotGen=0）。
                StringBuilder sb = new StringBuilder();
                sb.AppendLine($"TaskId:{data.ProjectId},{data.TaskId}");
                sb.AppendLine($"AttemptNo:{data.AttemptNo}");
                sb.AppendLine("SnapshotGen:0");
                sb.AppendLine($"VariantSetNo:{data.VariantSetNo}");
                if (!string.IsNullOrEmpty(data.PresentationKey))
                    sb.AppendLine($"PresentationKey:{data.PresentationKey}");
                sb.AppendLine($"SlidesCount:{data.SlidesCount}");
                if (data.SlideNames != null && data.SlideNames.Count > 0)
                    sb.AppendLine($"SlideNames:{string.Join("|", data.SlideNames)}");
                sb.AppendLine($"TotalTextLength:{data.TotalTextLength}");
                
                var shapeCountsStr = string.Join("|", data.ShapesCounts.Select(x => $"{x.Key}:{x.Value}"));
                sb.AppendLine($"ShapesCounts:{shapeCountsStr}");

                var textLengthsStr = string.Join("|", data.SlideTextLengths.Select(x => $"{x.Key}:{x.Value}"));
                sb.AppendLine($"SlideTextLengths:{textLengthsStr}");

                if (data.AnimationCounts != null && data.AnimationCounts.Count > 0)
                {
                    var animStr = string.Join("|", data.AnimationCounts.Select(x => $"{x.Key}:{x.Value}"));
                    sb.AppendLine($"AnimationCounts:{animStr}");
                }

                var posList = data.ShapePositions.Select(x => $"{x.Key}:{x.Value.Item1},{x.Value.Item2},{x.Value.Item3},{x.Value.Item4}");
                sb.AppendLine($"ShapePositions:{string.Join("|", posList)}");

                File.WriteAllText(SnapshotFilePath, sb.ToString());
            }
            catch { }
        }

        private SnapshotData LoadSnapshot()
        {
            if (!File.Exists(SnapshotFilePath)) return null;
            var data = new SnapshotData();
            try
            {
                var lines = File.ReadAllLines(SnapshotFilePath);
                foreach (var line in lines)
                {
                    var idx = line.IndexOf(':');
                    if (idx < 0) continue;
                    var key = line.Substring(0, idx);
                    var val = line.Substring(idx + 1);
                    switch (key)
                    {
                        case "TaskId":
                            var ids = val.Split(',');
                            data.ProjectId = int.Parse(ids[0]);
                            data.TaskId = int.Parse(ids[1]);
                            break;
                        case "SnapshotGen":
                            data.SnapshotGen = int.Parse(val);
                            break;
                        case "AttemptNo":
                            data.AttemptNo = int.Parse(val);
                            if (data.AttemptNo < 1) data.AttemptNo = 1;
                            break;
                        case "SlidesCount": data.SlidesCount = int.Parse(val); break;
                        case "TotalTextLength": data.TotalTextLength = long.Parse(val); break;
                        case "ShapesCounts":
                            foreach (var part in val.Split('|')) {
                                var kv = part.Split(':');
                                if (kv.Length == 2) data.ShapesCounts[int.Parse(kv[0])] = int.Parse(kv[1]);
                            }
                            break;
                        case "SlideTextLengths":
                            foreach (var part in val.Split('|')) {
                                var kv = part.Split(':');
                                if (kv.Length == 2) data.SlideTextLengths[int.Parse(kv[0])] = long.Parse(kv[1]);
                            }
                            break;
                        case "ShapePositions":
                            foreach (var part in val.Split('|')) {
                                var kv = part.Split(':');
                                if (kv.Length == 2) {
                                    var coords = kv[1].Split(',');
                                    data.ShapePositions[kv[0]] = Tuple.Create(float.Parse(coords[0]), float.Parse(coords[1]), float.Parse(coords[2]), float.Parse(coords[3]));
                                }
                            }
                            break;
                        case "SlideNames":
                            data.SlideNames = val.Split(new[] { '|' }, StringSplitOptions.None).ToList();
                            break;
                        case "AnimationCounts":
                            foreach (var part in val.Split('|')) {
                                var kv = part.Split(':');
                                if (kv.Length == 2) data.AnimationCounts[int.Parse(kv[0])] = int.Parse(kv[1]);
                            }
                            break;
                        case "VariantSetNo":
                            data.VariantSetNo = int.Parse(val);
                            if (data.VariantSetNo < 0) data.VariantSetNo = 0;
                            break;
                        case "PresentationKey":
                            data.PresentationKey = val ?? string.Empty;
                            break;
                    }
                }
                return data;
            }
            catch { return null; }
        }

        private class SnapshotData
        {
            public int ProjectId; public int TaskId; public int AttemptNo = 1; public int SnapshotGen; public int VariantSetNo;
            public string PresentationKey = string.Empty;
            public int SlidesCount;
            public List<string> SlideNames = new List<string>();
            public Dictionary<int, int> ShapesCounts = new Dictionary<int, int>();
            public long TotalTextLength;
            public Dictionary<int, long> SlideTextLengths = new Dictionary<int, long>();
            public Dictionary<int, int> AnimationCounts = new Dictionary<int, int>();
            public Dictionary<string, Tuple<float, float, float, float>> ShapePositions = new Dictionary<string, Tuple<float, float, float, float>>();
        }

        [Flags]
        private enum PPValidationExemptFlags
        {
            None = 0, ShapesCount = 1, TextLength = 2, SlidesCount = 4, AnimationRemoved = 8, ShapePosition = 16, All = 31
        }

        private void CheckAndLogDestructiveOperations(int projectId, int taskId, int attemptNo, int exemptFlagsInt)
        {
            try
            {
                // 課題開始時ベースライン（SnapshotGen=0）のみ受理
                var startSnapshot = LoadSnapshot();
                if (startSnapshot == null
                    || startSnapshot.SnapshotGen != 0
                    || startSnapshot.ProjectId != projectId
                    || startSnapshot.TaskId != taskId
                    || startSnapshot.AttemptNo != attemptNo)
                    return;
                if (startSnapshot.VariantSetNo != ReadActiveVariantSetNo())
                    return;

                // 現在のリアルタイムな状態を取得
                var currentStatus = CaptureCurrentStatus(projectId, taskId);
                if (currentStatus == null) return;

                // 比較
                List<string> errors = CompareSnapshots(startSnapshot, currentStatus, exemptFlagsInt);
                if (errors.Count > 0)
                {
                    AppendDestructiveErrors(projectId, taskId, attemptNo, errors, ReadActiveVariantSetNo());
                    string errorMsg = string.Join(" | ", errors);
                    System.Diagnostics.Debug.WriteLine($"[DestructiveCheck] Task {projectId}-{taskId}-{attemptNo} FAILED: {errorMsg}");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[CheckAndLog] " + ex.Message);
            }
        }

        /// <summary>
        /// PPLogReader.AppendDestructiveErrors と同一フォーマット（VSTO は PPLogReader 未リンクのためローカル実装）。
        /// 教材: P,T,A: / 類題: V{set},P,T,A:
        /// </summary>
        private static void AppendDestructiveErrors(
            int projectId, int taskId, int attemptNo, List<string> errors, int variantSetNo = 0)
        {
            if (errors == null || errors.Count == 0) return;
            try
            {
                string body = string.Join(" | ", errors.Where(e => !string.IsNullOrWhiteSpace(e)));
                if (string.IsNullOrWhiteSpace(body)) return;
                if (attemptNo < 1) attemptNo = 1;
                string key = variantSetNo > 0
                    ? "V" + variantSetNo + "," + projectId + "," + taskId + "," + attemptNo + ":"
                    : projectId + "," + taskId + "," + attemptNo + ":";
                File.AppendAllText(DestructiveLogPath, key + body + Environment.NewLine, Encoding.UTF8);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[AppendDestructiveErrors] " + ex.Message);
            }
        }

        private static bool IsImageOrPlaceholder(PowerPoint.Shape sh)
        {
            try
            {
                int t = (int)sh.Type;
                if (t == (int)Office.MsoShapeType.msoPicture) return true;
                if (t == (int)Office.MsoShapeType.msoPlaceholder) return true;
                try
                {
                    var pf = sh.PlaceholderFormat;
                    if (pf != null) { Marshal.ReleaseComObject(pf); return true; }
                }
                catch { }
                return false;
            }
            catch { return false; }
        }


        private void Layout10_7PollTimer_Tick(object sender, EventArgs e)
        {
            TryLogTask10_7LayoutDuplicateFromPoll();
            TryLogTaskV1_3_1TableSlideLayout();
        }

        private void TryLogTask10_7LayoutDuplicateFromPoll()
        {
            if (_task10_7Logged) return;
            if (!IsCurrentTask(10, 7)) return;
            try
            {
                if (Application == null || Application.Presentations == null) return;
                PowerPoint.Presentation pres = null;
                try
                {
                    pres = Application.ActivePresentation;
                    if (pres == null) return;
                    PowerPoint.Master master = null;
                    try
                    {
                        master = pres.SlideMaster;
                        if (master == null) return;
                        PowerPoint.CustomLayouts layouts = null;
                        try
                        {
                            layouts = master.CustomLayouts;
                            if (layouts == null) return;
                            for (int i = 1; i <= layouts.Count; i++)
                            {
                                PowerPoint.CustomLayout cl = null;
                                try
                                {
                                    cl = layouts[i];
                                    if (cl == null) continue;
                                    string name = null;
                                    try { name = cl.Name ?? ""; } catch { continue; }
                                    if (name.IndexOf("画像付きスライド", StringComparison.OrdinalIgnoreCase) >= 0)
                                    {
                                        Logger.LogTask10_7LayoutDuplicate();
                                        _task10_7Logged = true;
                                        return;
                                    }
                                }
                                finally { if (cl != null) try { Marshal.ReleaseComObject(cl); } catch { } }
                            }
                        }
                        finally { if (layouts != null) try { Marshal.ReleaseComObject(layouts); } catch { } }
                    }
                    finally { if (master != null) try { Marshal.ReleaseComObject(master); } catch { } }
                }
                finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
            }
            catch { }
        }

        /// <summary>
        /// 類題セット1 / 1-3-1: いずれかのスライドの CustomLayout が「表スライド」なら証跡を残す。
        /// テーマ変更後はレイアウト名が消えるため、適用時点（タスク3-1中）で確定する。
        /// </summary>
        /// <param name="requireCurrentTask">
        /// true: ポーリング用（現在タスクが 3-1 のときだけ）。
        /// false: 離脱／フラッシュ用（呼び出し側で 3-1 と判明しているとき）。
        /// </param>
        private void TryLogTaskV1_3_1TableSlideLayout(bool requireCurrentTask = true)
        {
            if (_taskV1_3_1Logged)
            {
                // プロジェクトリセットで証跡が消えたあとは、同じタスク上でも再記録できるようにする。
                if (HasTaskV1_3_1EvidenceInLogFiles())
                    return;
                _taskV1_3_1Logged = false;
            }
            if (!IsVariantSetActive()) return;
            if (requireCurrentTask && !IsCurrentTask(3, 1)) return;
            try
            {
                if (Application == null || Application.Presentations == null) return;
                PowerPoint.Presentation pres = null;
                try
                {
                    pres = Application.ActivePresentation;
                    if (pres == null) return;
                    PowerPoint.Slides slides = null;
                    try
                    {
                        slides = pres.Slides;
                        if (slides == null) return;
                        for (int i = 1; i <= slides.Count; i++)
                        {
                            PowerPoint.Slide slide = null;
                            try
                            {
                                slide = slides[i];
                                if (slide == null) continue;
                                PowerPoint.CustomLayout layout = null;
                                try
                                {
                                    layout = slide.CustomLayout;
                                    if (layout == null) continue;
                                    string name = "";
                                    try { name = layout.Name ?? ""; } catch { continue; }
                                    if (!IsTableSlideLayoutName(name)) continue;
                                    Logger.LogTaskV1_3_1TableSlideLayout();
                                    _taskV1_3_1Logged = true;
                                    return;
                                }
                                finally { if (layout != null) try { Marshal.ReleaseComObject(layout); } catch { } }
                            }
                            finally { if (slide != null) try { Marshal.ReleaseComObject(slide); } catch { } }
                        }
                    }
                    finally { if (slides != null) try { Marshal.ReleaseComObject(slides); } catch { } }
                }
                finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
            }
            catch { }
        }

        private static bool IsTableSlideLayoutName(string name)
        {
            if (string.IsNullOrEmpty(name)) return false;
            return name.IndexOf("表スライド", StringComparison.OrdinalIgnoreCase) >= 0
                || name.IndexOf("テーブルスライド", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        /// <summary>リセット後に証跡が消えているかを見る（メモリ上の logged フラグ再同期用）。</summary>
        private static bool HasTaskV1_3_1EvidenceInLogFiles()
        {
            const string marker = "[TaskV1-3-1] TableSlideLayout";
            try
            {
                string evidencePath = Path.Combine(Path.GetTempPath(), "mos_ppt_task_evidence.txt");
                if (FileContainsMarker(evidencePath, marker))
                    return true;
                string logPath = Logger.GetLogFilePath();
                return FileContainsMarker(logPath, marker);
            }
            catch { return false; }
        }

        private static bool IsVariantSetActive()
        {
            return ReadActiveVariantSetNo() > 0;
        }

        /// <summary>%TEMP%\mos_ppt_variant_set.txt のセット番号。教材モードは 0。</summary>
        private static int ReadActiveVariantSetNo()
        {
            try
            {
                if (!File.Exists(VariantSetFilePath)) return 0;
                string text;
                using (var fs = new FileStream(VariantSetFilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var sr = new StreamReader(fs, Encoding.UTF8))
                    text = (sr.ReadToEnd() ?? string.Empty).Trim();
                return int.TryParse(text, out int setNo) && setNo >= 1 ? setNo : 0;
            }
            catch { return 0; }
        }

        private void Task6PrintFastPollTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                if (!IsCurrentTask(6, 5) && !IsCurrentTask(6, 6) && !IsCurrentTask(6, 7))
                    return;
                PrintOptionsPollTimer_Tick(sender, e);
            }
            catch { }
        }

        private void PrintOptionsPollTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                bool isTask6_5 = IsCurrentTask(6, 5);
                bool isTask6_6 = IsCurrentTask(6, 6);
                bool isTask6_7 = IsCurrentTask(6, 7);
                bool isTask11_7 = IsCurrentTask(11, 7);
                if (!isTask6_5 && !isTask6_6 && !isTask6_7 && !isTask11_7) return;
                if (Application == null || Application.Presentations == null) return;
                PowerPoint.Presentation pres = null;
                try
                {
                    pres = Application.ActivePresentation;
                    if (pres == null) return;
                    string fullName = null;
                    try { fullName = pres.FullName ?? ""; } catch { return; }
                    if (string.IsNullOrEmpty(fullName)) fullName = pres.Name ?? "";

                    if (_lastPrintPresFullName != null && fullName != _lastPrintPresFullName)
                    {
                        _lastPrintPresFullName = null;
                        _printOptionsInitialized = false;
                        _lastPrintOutputType = -1;
                        _lastPrintCopies = -1;
                        _lastPrintCollate = -1;
                        _lastPrintColorType = -1;
                    _task7_4KioskLogged = false;
                    }

                    PowerPoint.PrintOptions po = null;
                    try
                    {
                        po = pres.PrintOptions;
                        if (po == null) return;
                        int outputType = (int)po.OutputType;
                        int copies = po.NumberOfCopies;
                        int collateInt = Convert.ToInt32(po.Collate);
                        bool collate = (collateInt == (int)Office.MsoTriState.msoTrue);
                        int printColorType = -1;
                        try { printColorType = (int)po.PrintColorType; } catch { }

                        if (!_printOptionsInitialized)
                        {
                            _lastPrintPresFullName = fullName;
                            _lastPrintOutputType = outputType;
                            _lastPrintCopies = copies;
                            _lastPrintCollate = collateInt;
                            _lastPrintColorType = printColorType;
                            _printOptionsInitialized = true;
                            return;
                        }

                        bool changed = (_lastPrintOutputType != outputType || _lastPrintCopies != copies
                            || _lastPrintCollate != collateInt || _lastPrintColorType != printColorType);
                        _lastPrintOutputType = outputType;
                        _lastPrintCopies = copies;
                        _lastPrintCollate = collateInt;
                        _lastPrintColorType = printColorType;

                        if (changed)
                        {
                            if (isTask6_5 && !_task6_5PrintLogged &&
                                outputType == (int)PowerPoint.PpPrintOutputType.ppPrintOutputOutline &&
                                copies == 6 && collate)
                            {
                                Logger.LogTask6_5Print();
                                _task6_5PrintLogged = true;
                            }
                            if (isTask6_6 && !_task6_6PrintLogged &&
                                outputType == (int)PowerPoint.PpPrintOutputType.ppPrintOutputNotesPages &&
                                copies == 3 && !collate)
                            {
                                Logger.LogTask6_6Print();
                                _task6_6PrintLogged = true;
                            }
                            if (isTask6_7 && !_task6_7PrintLogged && MatchesTask6_7PrintOptions(po))
                            {
                                Logger.LogTask6_7Print();
                                _task6_7PrintLogged = true;
                            }
                            if (isTask11_7 && !_task11_7PrintLogged &&
                                outputType == (int)PowerPoint.PpPrintOutputType.ppPrintOutputNotesPages &&
                                copies == 3 && collate)
                            {
                                Logger.LogTask11_7Print();
                                _task11_7PrintLogged = true;
                            }
                        }
                    }
                    finally { if (po != null) try { Marshal.ReleaseComObject(po); } catch { } }
                }
                finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
            }
            catch { }
        }

        /// <summary>
        /// ホストが mos_ppt_flush_evidence.txt に P,T,A を置いたとき、該当タスクの証跡を確定して削除する。
        /// PPLogReader はファイル消滅を成功とみなす（失敗時も削除してタイムアウトを防ぐ）。
        /// </summary>
        private void ProcessEvidenceFlushRequest()
        {
            if (!File.Exists(EvidenceFlushRequestPath))
                return;

            int projectId = 0;
            int taskId = 0;
            int attemptNo = 1;
            try
            {
                string text = File.ReadAllText(EvidenceFlushRequestPath).Trim();
                if (!string.IsNullOrEmpty(text))
                {
                    string[] parts = text.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
                    if (parts.Length >= 2)
                    {
                        int.TryParse(parts[0].Trim(), out projectId);
                        int.TryParse(parts[1].Trim(), out taskId);
                        if (parts.Length >= 3)
                        {
                            int.TryParse(parts[2].Trim(), out attemptNo);
                            if (attemptNo < 1) attemptNo = 1;
                        }
                    }
                }

                if (projectId > 0 && taskId > 0)
                {
                    int prevProjectId = _currentTaskProjectId;
                    int prevTaskId = _currentTaskTaskId;
                    int prevAttemptNo = _currentTaskAttemptNo;
                    try
                    {
                        Logger.SetCurrentTaskContext(projectId, taskId, attemptNo);
                        FlushEvidenceForTask(projectId, taskId);
                        System.Diagnostics.Debug.WriteLine($"[PowerPointAddIn1] EvidenceFlush done: {projectId}-{taskId}-{attemptNo}");
                    }
                    finally
                    {
                        // フラッシュ用に一時変更したコンテキストを、可能な範囲で戻す
                        if (prevProjectId > 0 && prevTaskId > 0)
                            Logger.SetCurrentTaskContext(prevProjectId, prevTaskId, prevAttemptNo);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[PowerPointAddIn1] EvidenceFlush error: " + ex.Message);
            }
            finally
            {
                try { File.Delete(EvidenceFlushRequestPath); } catch { }
            }
        }

        /// <summary>
        /// 離脱境界／採点直前フラッシュ共通の証跡確定。条件不一致なら書かない（推測合格はしない）。
        /// </summary>
        private void FlushEvidenceForTask(int projectId, int taskId)
        {
            if (projectId <= 0 || taskId <= 0) return;

            if (projectId == 5 && taskId == 1)
                TryLogTask5_1PrintOnTaskBoundary();
            else if (projectId == 6 && taskId == 5)
                TryLogTask6_5PrintOnTaskBoundary();
            else if (projectId == 6 && taskId == 6)
                TryLogTask6_6PrintOnTaskBoundary();
            else if (projectId == 6 && taskId == 7)
                TryLogTask6_7PrintOnTaskBoundary();
            else if (projectId == 11 && taskId == 7)
                TryLogTask11_7PrintOnTaskBoundary();
            else if (projectId == 4 && taskId == 3)
                TryLogTask4_3GlowOnTaskBoundary();
            else if (projectId == 8 && taskId == 3)
                TryLogTask8_3SlideSize16x9OnTaskBoundary();
            else if (projectId == 8 && taskId == 5)
                TryObserveTask8_5Grayscale();
            else if (projectId == 2 && taskId == 1)
                TryLogTask2_1SplitHorizontalOutOnTaskBoundary();
            else if (projectId == 2 && taskId == 2)
                TryLogTask2_2TransitionDuration3SecOnTaskBoundary();
            else if (projectId == 2 && taskId == 3)
                TryLogTask2_3SwitchRightOnTaskBoundary();
            else if (projectId == 3 && taskId == 1)
                TryLogTaskV1_3_1TableSlideLayout(requireCurrentTask: false);
            else if (projectId == 5 && taskId == 6)
                TryLogTaskV1_5_6AudioSettings(requireCurrentTask: false);
            else if (projectId == 7 && taskId == 3)
                TryLogTask7_3InsertFromOutline(requireCurrentTask: false);
        }

        /// <summary>
        /// 5-1 から離脱する直前に印刷設定を即時確認し、条件一致なら証跡ログを確定する。
        /// ポーリング間隔中の取りこぼしを補完するための境界処理。
        /// </summary>
        private void TryLogTask5_1PrintOnTaskBoundary()
        {
            try
            {
                if (_task5_1PrintLogged) return;
                if (Application == null || Application.Presentations == null) return;

                PowerPoint.Presentation pres = null;
                try
                {
                    pres = Application.ActivePresentation;
                    if (pres == null) return;

                    PowerPoint.PrintOptions po = null;
                    try
                    {
                        po = pres.PrintOptions;
                        if (po == null) return;

                        int outputType = (int)po.OutputType;
                        int copies = po.NumberOfCopies;
                        bool collate = (Convert.ToInt32(po.Collate) == (int)Office.MsoTriState.msoTrue);

                        if (outputType == (int)PowerPoint.PpPrintOutputType.ppPrintOutputThreeSlideHandouts
                            && copies == 4
                            && collate)
                        {
                            Logger.LogTask5_1Print();
                            _task5_1PrintLogged = true;
                        }
                    }
                    finally { if (po != null) try { Marshal.ReleaseComObject(po); } catch { } }
                }
                finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
            }
            catch { }
        }

        /// <summary>
        /// P6-5 から離脱する直前に印刷設定を即時確認し、条件一致なら証跡ログを確定する。
        /// </summary>
        private void TryLogTask6_5PrintOnTaskBoundary()
        {
            try
            {
                if (_task6_5PrintLogged) return;
                if (Application == null || Application.Presentations == null) return;

                PowerPoint.Presentation pres = null;
                try
                {
                    pres = Application.ActivePresentation;
                    if (pres == null) return;

                    PowerPoint.PrintOptions po = null;
                    try
                    {
                        po = pres.PrintOptions;
                        if (po == null) return;

                        int outputType = (int)po.OutputType;
                        int copies = po.NumberOfCopies;
                        bool collate = (Convert.ToInt32(po.Collate) == (int)Office.MsoTriState.msoTrue);

                        if (outputType == (int)PowerPoint.PpPrintOutputType.ppPrintOutputOutline
                            && copies == 6
                            && collate)
                        {
                            Logger.LogTask6_5Print();
                            _task6_5PrintLogged = true;
                        }
                    }
                    finally { if (po != null) try { Marshal.ReleaseComObject(po); } catch { } }
                }
                finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
            }
            catch { }
        }

        /// <summary>
        /// P6-6 から離脱する直前に印刷設定を即時確認し、条件一致なら証跡ログを確定する。
        /// </summary>
        private void TryLogTask6_6PrintOnTaskBoundary()
        {
            try
            {
                if (_task6_6PrintLogged) return;
                if (Application == null || Application.Presentations == null) return;

                PowerPoint.Presentation pres = null;
                try
                {
                    pres = Application.ActivePresentation;
                    if (pres == null) return;

                    PowerPoint.PrintOptions po = null;
                    try
                    {
                        po = pres.PrintOptions;
                        if (po == null) return;

                        int outputType = (int)po.OutputType;
                        int copies = po.NumberOfCopies;
                        bool collate = (Convert.ToInt32(po.Collate) == (int)Office.MsoTriState.msoTrue);

                        if (outputType == (int)PowerPoint.PpPrintOutputType.ppPrintOutputNotesPages
                            && copies == 3
                            && !collate)
                        {
                            Logger.LogTask6_6Print();
                            _task6_6PrintLogged = true;
                        }
                    }
                    finally { if (po != null) try { Marshal.ReleaseComObject(po); } catch { } }
                }
                finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
            }
            catch { }
        }

        private static bool MatchesTask6_7PrintOptions(PowerPoint.PrintOptions po)
        {
            if (po == null) return false;
            try
            {
                return (int)po.OutputType == (int)PowerPoint.PpPrintOutputType.ppPrintOutputThreeSlideHandouts
                    && po.NumberOfCopies == 4
                    && po.PrintColorType == PowerPoint.PpPrintColorType.ppPrintBlackAndWhite;
            }
            catch { return false; }
        }

        /// <summary>
        /// P6-7 から離脱する直前に印刷設定を即時確認し、条件一致なら証跡ログを確定する。
        /// プロジェクト6最終タスクで current_task が消える経路の取りこぼしも補完する。
        /// </summary>
        private void TryLogTask6_7PrintOnTaskBoundary()
        {
            try
            {
                if (_task6_7PrintLogged) return;
                if (Application == null || Application.Presentations == null) return;

                PowerPoint.Presentation pres = null;
                try
                {
                    pres = Application.ActivePresentation;
                    if (pres == null) return;

                    PowerPoint.PrintOptions po = null;
                    try
                    {
                        po = pres.PrintOptions;
                        if (po == null) return;

                        if (MatchesTask6_7PrintOptions(po))
                        {
                            Logger.LogTask6_7Print();
                            _task6_7PrintLogged = true;
                        }
                    }
                    finally { if (po != null) try { Marshal.ReleaseComObject(po); } catch { } }
                }
                finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
            }
            catch { }
        }

        /// <summary>
        /// 11-7 から離脱する直前に印刷設定を即時確認し、条件一致なら証跡ログを確定する。
        /// 最終タスクでレビュー遷移時に current_task が消える経路の取りこぼしも補完する。
        /// </summary>
        private void TryLogTask11_7PrintOnTaskBoundary()
        {
            try
            {
                if (_task11_7PrintLogged) return;
                if (Application == null || Application.Presentations == null) return;

                PowerPoint.Presentation pres = null;
                try
                {
                    pres = Application.ActivePresentation;
                    if (pres == null) return;

                    PowerPoint.PrintOptions po = null;
                    try
                    {
                        po = pres.PrintOptions;
                        if (po == null) return;

                        int outputType = (int)po.OutputType;
                        int copies = po.NumberOfCopies;
                        bool collate = (Convert.ToInt32(po.Collate) == (int)Office.MsoTriState.msoTrue);

                        if (outputType == (int)PowerPoint.PpPrintOutputType.ppPrintOutputNotesPages
                            && copies == 3
                            && collate)
                        {
                            Logger.LogTask11_7Print();
                            _task11_7PrintLogged = true;
                        }
                    }
                    finally { if (po != null) try { Marshal.ReleaseComObject(po); } catch { } }
                }
                finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
            }
            catch { }
        }

        private void Audio9_3PollTimer_Tick(object sender, EventArgs e)
        {
            TryLogTask9_3AudioFromPoll();
            TryLogTaskV1_5_6AudioSettings();
        }

        private void TryLogTask9_3AudioFromPoll()
        {
            if (_task9_3PlayAcrossLogged && _task9_3FadeOutLogged) return;
            if (!IsCurrentTask(9, 3)) return;
            try
            {
                if (Application == null || Application.Presentations == null) return;
                PowerPoint.Presentation pres = null;
                try
                {
                    pres = Application.ActivePresentation;
                    if (pres == null) return;
                    PowerPoint.Slide slide = null;
                    try
                    {
                        PowerPoint.Slides slides = pres.Slides;
                        if (slides == null || slides.Count < 1) return;
                        slide = slides[1];
                        if (slide == null) return;
                        PowerPoint.Shapes shapes = slide.Shapes;
                        if (shapes == null) return;
                        for (int i = 1; i <= shapes.Count; i++)
                        {
                            PowerPoint.Shape sh = null;
                            try
                            {
                                sh = shapes[i];
                                if (!PptAudioMediaHelper.TryIsSoundShape(sh))
                                    continue;

                                if (!_task9_3PlayAcrossLogged
                                    && PptAudioMediaHelper.IsAudioPlayAcrossSlides(sh, pres))
                                {
                                    Logger.LogTask9_3PlayAcrossSlides();
                                    _task9_3PlayAcrossLogged = true;
                                }

                                if (!_task9_3FadeOutLogged
                                    && PptAudioMediaHelper.IsAudioFadeOutAbout3Seconds(sh))
                                {
                                    Logger.LogTask9_3FadeOut3000();
                                    _task9_3FadeOutLogged = true;
                                }

                                if (_task9_3PlayAcrossLogged && _task9_3FadeOutLogged)
                                    return;
                            }
                            finally { if (sh != null) try { Marshal.ReleaseComObject(sh); } catch { } }
                        }
                    }
                    finally { if (slide != null) try { Marshal.ReleaseComObject(slide); } catch { } }
                }
                finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
            }
            catch { }
        }

        /// <param name="requireCurrentTask">
        /// true: ポーリング用（現在タスクが類題 5-6 のときだけ）。
        /// false: 離脱／フラッシュ用。
        /// </param>
        private void TryLogTaskV1_5_6AudioSettings(bool requireCurrentTask = true)
        {
            if (_taskV1_5_6PlayAcrossLogged && _taskV1_5_6FadeInLogged)
            {
                if (HasTaskV1_5_6EvidenceInLogFiles())
                    return;
                _taskV1_5_6PlayAcrossLogged = false;
                _taskV1_5_6FadeInLogged = false;
            }
            if (!IsVariantSetActive()) return;
            if (requireCurrentTask && !IsCurrentTask(5, 6)) return;
            try
            {
                if (Application == null || Application.Presentations == null) return;
                PowerPoint.Presentation pres = null;
                try
                {
                    pres = Application.ActivePresentation;
                    if (pres == null) return;
                    PowerPoint.Slide slide = null;
                    try
                    {
                        PowerPoint.Slides slides = pres.Slides;
                        if (slides == null || slides.Count < 1) return;
                        slide = slides[1];
                        if (slide == null) return;
                        PowerPoint.Shapes shapes = slide.Shapes;
                        if (shapes == null) return;
                        for (int i = 1; i <= shapes.Count; i++)
                        {
                            PowerPoint.Shape sh = null;
                            try
                            {
                                sh = shapes[i];
                                if (!PptAudioMediaHelper.TryIsSoundShape(sh))
                                    continue;

                                if (!_taskV1_5_6PlayAcrossLogged
                                    && PptAudioMediaHelper.IsAudioPlayAcrossSlides(sh, pres))
                                {
                                    Logger.LogTaskV1_5_6PlayAcrossSlides();
                                    _taskV1_5_6PlayAcrossLogged = true;
                                }

                                if (!_taskV1_5_6FadeInLogged
                                    && PptAudioMediaHelper.IsAudioFadeInAbout4Seconds(sh))
                                {
                                    Logger.LogTaskV1_5_6FadeIn4000();
                                    _taskV1_5_6FadeInLogged = true;
                                }

                                if (_taskV1_5_6PlayAcrossLogged && _taskV1_5_6FadeInLogged)
                                    return;
                            }
                            finally { if (sh != null) try { Marshal.ReleaseComObject(sh); } catch { } }
                        }
                    }
                    finally { if (slide != null) try { Marshal.ReleaseComObject(slide); } catch { } }
                }
                finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
            }
            catch { }
        }

        private static bool HasTaskV1_5_6EvidenceInLogFiles()
        {
            try
            {
                string evidencePath = Path.Combine(Path.GetTempPath(), "mos_ppt_task_evidence.txt");
                string logPath = Logger.GetLogFilePath();
                bool play = FileContainsMarker(evidencePath, "[TaskV1-5-6] PlayAcrossSlides")
                    || FileContainsMarker(logPath, "[TaskV1-5-6] PlayAcrossSlides");
                bool fade = FileContainsMarker(evidencePath, "[TaskV1-5-6] FadeIn4000")
                    || FileContainsMarker(logPath, "[TaskV1-5-6] FadeIn4000");
                return play && fade;
            }
            catch { return false; }
        }

        private void Glow4_3PollTimer_Tick(object sender, EventArgs e)
        {
            if (_task4_3GlowLogged) return;
            if (!IsCurrentTask(4, 3)) return;
            try
            {
                TryObserveTask4_3Glow(allowOpenXml: true);
            }
            catch { }
        }

        private void Task4_3GlowFastPollTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                if (_task4_3GlowLogged) return;
                if (!IsCurrentTask(4, 3)) return;
                if (!_task4_3GlowSeen || _task4_3GlowWasOn) return;
                if (!TryDetectTask4_3GlowOnActivePresentationComOnly()) return;
                Logger.LogTask4_3Glow();
                _task4_3GlowLogged = true;
                _task4_3GlowWasOn = true;
            }
            catch { }
        }

        /// <summary>4-3 に入った時点の光彩を基準にする。入場時に付いていても証跡にしない。</summary>
        private void CaptureTask4_3GlowBaseline()
        {
            _task4_3GlowLogged = false;
            _task4_3GlowSeen = false;
            _task4_3GlowWasOn = false;
            if (!TryReadTask4_3Glow(allowOpenXml: true, out bool on)) return;
            _task4_3GlowSeen = true;
            _task4_3GlowWasOn = on;
        }

        /// <summary>この作業中に 18pt・緑の光彩が付いたときだけ証跡を書く。</summary>
        private void TryObserveTask4_3Glow(bool allowOpenXml)
        {
            if (_task4_3GlowLogged) return;
            if (!TryReadTask4_3Glow(allowOpenXml, out bool on)) return;

            if (!_task4_3GlowSeen)
            {
                _task4_3GlowSeen = true;
                _task4_3GlowWasOn = on;
                return;
            }

            if (!_task4_3GlowWasOn && on)
            {
                Logger.LogTask4_3Glow();
                _task4_3GlowLogged = true;
            }
            _task4_3GlowWasOn = on;
        }

        private bool TryReadTask4_3Glow(bool allowOpenXml, out bool on)
        {
            on = false;
            if (TryDetectTask4_3GlowOnActivePresentationComOnly())
            {
                on = true;
                return true;
            }
            if (!allowOpenXml) return false;
            if (!TryDetectTask4_3GlowOnActivePresentationOpenXml(out bool xmlOn))
                return false;
            on = xmlOn;
            return true;
        }


        /// <summary>
        /// 4-3 から離脱する直前に光彩の変化を即時確認し、この作業中に付いたときだけ証跡を確定する。
        /// </summary>
        private void TryLogTask4_3GlowOnTaskBoundary()
        {
            try
            {
                TryObserveTask4_3Glow(allowOpenXml: true);
            }
            catch { }
        }

        private bool TryDetectAndLogTask4_3Glow()
        {
            TryObserveTask4_3Glow(allowOpenXml: true);
            return _task4_3GlowLogged;
        }

        private bool TryDetectTask4_3GlowOnActivePresentationComOnly()
        {
            if (Application == null || Application.Presentations == null) return false;

            PowerPoint.Presentation pres = null;
            try
            {
                pres = Application.ActivePresentation;
                if (pres == null) return false;

                PowerPoint.Slides slides = null;
                PowerPoint.Slide slide = null;
                PowerPoint.Shapes shapes = null;
                try
                {
                    slides = pres.Slides;
                    if (slides == null || slides.Count < 1) return false;
                    slide = slides[1];
                    if (slide == null) return false;
                    shapes = slide.Shapes;
                    return shapes != null && HasTask4_3Glow18Accent6Com(shapes);
                }
                finally
                {
                    if (shapes != null) try { Marshal.ReleaseComObject(shapes); } catch { }
                    if (slide != null) try { Marshal.ReleaseComObject(slide); } catch { }
                    if (slides != null) try { Marshal.ReleaseComObject(slides); } catch { }
                }
            }
            finally
            {
                if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { }
            }
        }

        /// <summary>
        /// 1-8: スライド2のサマリーズームが「1.教育理念」「4.募集要項」の2件だけなら true。
        /// タイトル「ご提案のポイント」は採点側の COM 確認に残し、証跡の条件にはしない。
        /// </summary>
        private static bool TryDetectTask1_8SummaryZoomLinks(PowerPoint.Presentation pres)
        {
            if (pres == null)
                return false;

            string tempPath = Path.Combine(Path.GetTempPath(), "mos_1_8_vsto_" + Guid.NewGuid().ToString("N") + ".pptx");
            try
            {
                pres.SaveCopyAs(tempPath);
                return PptxSlideZoomLinkReader.TryValidateSummaryZoomTargetTitles(
                    tempPath,
                    2,
                    "1.教育理念",
                    "4.募集要項",
                    new[] { 1, 9 },
                    out _);
            }
            catch
            {
                return false;
            }
            finally
            {
                if (File.Exists(tempPath))
                {
                    try { File.Delete(tempPath); } catch { }
                }
            }
        }

        private bool TryDetectTask4_3GlowOnActivePresentationOpenXml(out bool on)
        {
            on = false;
            if (Application == null || Application.Presentations == null) return false;

            PowerPoint.Presentation pres = null;
            try
            {
                pres = Application.ActivePresentation;
                if (pres == null) return false;

                string tempPath = Path.Combine(Path.GetTempPath(), "mos_4_3_vsto_" + Guid.NewGuid().ToString("N") + ".pptx");
                try
                {
                    pres.SaveCopyAs(tempPath);
                    on = PptxGlowOpenXmlReader.ContainsGlow18ptAccent6OnSlide(tempPath, 1);
                    return true;
                }
                catch
                {
                    return false;
                }
                finally
                {
                    if (File.Exists(tempPath))
                    {
                        try { File.Delete(tempPath); } catch { }
                    }
                }
            }
            finally
            {
                if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { }
            }
        }

        private static bool HasTask4_3Glow18Accent6Com(PowerPoint.Shapes shapes)
        {
            if (shapes == null) return false;
            int count = 0;
            try { count = shapes.Count; } catch { return false; }
            for (int i = 1; i <= count; i++)
            {
                PowerPoint.Shape sh = null;
                try
                {
                    sh = shapes[i];
                    if (HasTask4_3Glow18Accent6Com(sh))
                        return true;
                }
                finally
                {
                    if (sh != null) try { Marshal.ReleaseComObject(sh); } catch { }
                }
            }
            return false;
        }

        private static bool HasTask4_3Glow18Accent6Com(PowerPoint.GroupShapes group)
        {
            if (group == null) return false;
            int count = 0;
            try { count = group.Count; } catch { return false; }
            for (int i = 1; i <= count; i++)
            {
                PowerPoint.Shape sh = null;
                try
                {
                    sh = group[i];
                    if (HasTask4_3Glow18Accent6Com(sh))
                        return true;
                }
                finally
                {
                    if (sh != null) try { Marshal.ReleaseComObject(sh); } catch { }
                }
            }
            return false;
        }

        private static bool HasTask4_3Glow18Accent6Com(PowerPoint.Shape sh)
        {
            if (sh == null) return false;

            try
            {
                if (sh.Type == Office.MsoShapeType.msoGroup)
                {
                    PowerPoint.GroupShapes group = null;
                    try
                    {
                        group = sh.GroupItems;
                        return HasTask4_3Glow18Accent6Com(group);
                    }
                    finally
                    {
                        if (group != null) try { Marshal.ReleaseComObject(group); } catch { }
                    }
                }
            }
            catch { }

            if (!IsTask4_3PictureCandidate(sh))
                return false;

            dynamic glow = null;
            try
            {
                glow = sh.Glow;
                if (glow == null) return false;

                float radius = 0f;
                try { radius = (float)glow.Radius; } catch { }
                if (radius < 14f || radius > 22f) return false;

                PowerPoint.ColorFormat cf = null;
                try
                {
                    cf = glow.Color;
                    if (cf == null) return false;
                    try
                    {
                        if (cf.ObjectThemeColor == Office.MsoThemeColorIndex.msoThemeColorAccent6)
                            return true;
                    }
                    catch { }

                    try
                    {
                        int rgb = (int)cf.RGB;
                        int r = rgb & 0xFF;
                        int g = (rgb >> 8) & 0xFF;
                        int b = (rgb >> 16) & 0xFF;
                        if (r >= 60 && r <= 140 && g >= 140 && g <= 210 && b >= 40 && b <= 120)
                            return true;
                    }
                    catch { }
                }
                finally
                {
                    if (cf != null) try { Marshal.ReleaseComObject(cf); } catch { }
                }
            }
            catch { }
            finally
            {
                if (glow != null) try { Marshal.ReleaseComObject(glow); } catch { }
            }

            return false;
        }

        private static bool IsTask4_3PictureCandidate(PowerPoint.Shape sh)
        {
            if (sh == null) return false;
            try
            {
                int t = (int)sh.Type;
                if (t == (int)Office.MsoShapeType.msoPicture || t == 11)
                    return true;
                if (sh.Type != Office.MsoShapeType.msoPlaceholder)
                    return false;

                PowerPoint.PlaceholderFormat pf = null;
                try
                {
                    pf = sh.PlaceholderFormat;
                    if (pf != null && pf.ContainedType == Office.MsoShapeType.msoPicture)
                        return true;
                }
                catch { }
                finally
                {
                    if (pf != null) try { Marshal.ReleaseComObject(pf); } catch { }
                }

                string name = null;
                try { name = sh.Name; } catch { }
                name = (name ?? string.Empty).ToLowerInvariant();
                return name.Contains("picture") || name.Contains("画像") || name.Contains("図");
            }
            catch { return false; }
        }

        private void SlideSize8_3PollTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                if (!IsCurrentTask(8, 3)) return;
                TryLogTask8_3SlideSize16x9IfPageSetupMatches();
            }
            catch { }
        }

        private static bool PageSetupMatchesP8_3FitToScreen16x9(PowerPoint.PageSetup pageSetup)
        {
            if (pageSetup == null) return false;
            float w = (float)pageSetup.SlideWidth;
            float h = (float)pageSetup.SlideHeight;
            if (h <= 0f) return false;

            float expectedW = SlideSize8_3ExpectedWidthCm * SlideSize8_3CmToPt;
            float expectedH = SlideSize8_3ExpectedHeightCm * SlideSize8_3CmToPt;
            bool sizeOk = Math.Abs(w - expectedW) <= SlideSize8_3DimensionTolerancePt
                && Math.Abs(h - expectedH) <= SlideSize8_3DimensionTolerancePt;

            float ratio = w / h;
            bool ratioOk = Math.Abs(ratio - SlideSize8_3AspectRatioTarget) <= SlideSize8_3AspectRatioTolerance;

            return sizeOk && ratioOk;
        }

        private void TryLogTask8_3SlideSize16x9IfPageSetupMatches()
        {
            if (_task8_3SlideSizeLogged) return;
            if (!TryReadTask8_3PageSetupMatch(out bool match)) return;

            // 入場時のサイズは記録しない。この作業中に 16:9 へ変わったときだけ証跡を書く。
            if (!_task8_3SizeSeen)
            {
                _task8_3SizeSeen = true;
                _task8_3SizeWasMatch = match;
                return;
            }

            if (!_task8_3SizeWasMatch && match)
            {
                Logger.LogTask8_3SlideSize16x9();
                _task8_3SlideSizeLogged = true;
            }
            _task8_3SizeWasMatch = match;
        }

        /// <summary>8-3 に入った時点のスライドサイズを基準にする。</summary>
        private void CaptureTask8_3SizeBaseline()
        {
            _task8_3SlideSizeLogged = false;
            _task8_3SizeSeen = false;
            _task8_3SizeWasMatch = false;
            if (!TryReadTask8_3PageSetupMatch(out bool match)) return;
            _task8_3SizeSeen = true;
            _task8_3SizeWasMatch = match;
        }

        private bool TryReadTask8_3PageSetupMatch(out bool match)
        {
            match = false;
            if (Application == null || Application.Presentations == null) return false;

            PowerPoint.Presentation pres = null;
            try
            {
                pres = Application.ActivePresentation;
                if (pres == null) return false;

                PowerPoint.PageSetup pageSetup = null;
                try
                {
                    pageSetup = pres.PageSetup;
                    if (pageSetup == null) return false;
                    match = PageSetupMatchesP8_3FitToScreen16x9(pageSetup);
                    return true;
                }
                finally
                {
                    if (pageSetup != null) try { Marshal.ReleaseComObject(pageSetup); } catch { }
                }
            }
            finally
            {
                if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { }
            }
        }

        /// <summary>P8-3 離脱直前に 16:9 への変化を再確認し、ポーリング取りこぼしを補完する。</summary>
        private void TryLogTask8_3SlideSize16x9OnTaskBoundary()
        {
            TryLogTask8_3SlideSize16x9IfPageSetupMatches();
        }

        private void Task2_1PollTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                if (!IsCurrentTask(2, 1)) return;
                TryLogTask2_1SplitHorizontalOutIfMatches();
            }
            catch { }
        }

        /// <summary>
        /// 2-1〜2-3 の作業中だけ、画面切り替え変更の直後（すべてに適用を含む）に同じ条件で証跡を書く。
        /// 対象スライドが全部そろっていないときは書かない。700ms と離脱前の確認は残す。
        /// </summary>
        private void Task2TransitionFastPollTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                if (IsCurrentTask(2, 1))
                    TryLogTask2_1SplitHorizontalOutIfMatches();
                else if (IsCurrentTask(2, 2))
                    TryLogTask2_2TransitionDuration3SecIfMatches();
                else if (IsCurrentTask(2, 3))
                    TryLogTask2_3SwitchRightIfMatches();
            }
            catch { }
        }

        /// <summary>P2-1 離脱直前に画面切り替えを再確認し、ポーリング取りこぼしを補完する。</summary>
        private void TryLogTask2_1SplitHorizontalOutOnTaskBoundary()
        {
            TryLogTask2_1SplitHorizontalOutIfMatches();
        }

        private void TryLogTask2_1SplitHorizontalOutIfMatches()
        {
            if (_task2_1Logged) return;
            if (Application == null || Application.Presentations == null) return;

            PowerPoint.Presentation pres = null;
            try
            {
                pres = Application.ActivePresentation;
                if (pres == null) return;
                if (!PresentationMatchesP2_1SplitHorizontalOut(pres)) return;

                Logger.LogTask2_1SplitHorizontalOut();
                _task2_1Logged = true;
            }
            finally
            {
                if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { }
            }
        }

        private static bool PresentationMatchesP2_1SplitHorizontalOut(PowerPoint.Presentation pres)
        {
            if (pres == null) return false;
            PowerPoint.Slides slides = null;
            try
            {
                slides = pres.Slides;
                if (slides == null) return false;
                int count = slides.Count;
                if (count < 2) return false;
                int[] indicesToCheck = count >= 6 ? new[] { 1, 2, 6 } : new[] { 1, 2 };
                foreach (int i in indicesToCheck)
                {
                    PowerPoint.Slide slide = null;
                    try
                    {
                        slide = slides[i];
                        if (slide == null) return false;
                        int effectVal;
                        try { effectVal = (int)slide.SlideShowTransition.EntryEffect; }
                        catch { return false; }
                        if (effectVal != P2_1EffectSplitHorizontalOut) return false;
                    }
                    finally
                    {
                        if (slide != null) try { Marshal.ReleaseComObject(slide); } catch { }
                    }
                }
                return true;
            }
            catch { return false; }
            finally
            {
                if (slides != null) try { Marshal.ReleaseComObject(slides); } catch { }
            }
        }

        private void Task2_2PollTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                if (!IsCurrentTask(2, 2)) return;
                TryLogTask2_2TransitionDuration3SecIfMatches();
            }
            catch { }
        }

        /// <summary>P2-2 離脱直前に継続時間を再確認し、ポーリング取りこぼしを補完する。</summary>
        private void TryLogTask2_2TransitionDuration3SecOnTaskBoundary()
        {
            TryLogTask2_2TransitionDuration3SecIfMatches();
        }

        private void TryLogTask2_2TransitionDuration3SecIfMatches()
        {
            if (_task2_2Logged) return;
            if (Application == null || Application.Presentations == null) return;

            PowerPoint.Presentation pres = null;
            try
            {
                pres = Application.ActivePresentation;
                if (pres == null) return;
                if (!PresentationMatchesP2_2TransitionDuration3Sec(pres)) return;

                Logger.LogTask2_2TransitionDuration3Sec();
                _task2_2Logged = true;
            }
            finally
            {
                if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { }
            }
        }

        private static bool PresentationMatchesP2_2TransitionDuration3Sec(PowerPoint.Presentation pres)
        {
            if (pres == null) return false;
            PowerPoint.Slides slides = null;
            try
            {
                slides = pres.Slides;
                if (slides == null) return false;
                int count = slides.Count;
                if (count <= 0) return false;
                for (int i = 1; i <= count; i++)
                {
                    PowerPoint.Slide slide = null;
                    try
                    {
                        slide = slides[i];
                        if (slide == null) return false;
                        float dur;
                        try { dur = slide.SlideShowTransition.Duration; }
                        catch { return false; }
                        bool isSlide345 = (i == 3 || i == 4 || i == 5);
                        bool ok = isSlide345
                            ? IsP2TransitionDurationThreeSeconds(dur) || IsP2TransitionDurationSwitchDefault(dur)
                            : IsP2TransitionDurationThreeSeconds(dur);
                        if (!ok) return false;
                    }
                    finally
                    {
                        if (slide != null) try { Marshal.ReleaseComObject(slide); } catch { }
                    }
                }
                return true;
            }
            catch { return false; }
            finally
            {
                if (slides != null) try { Marshal.ReleaseComObject(slides); } catch { }
            }
        }

        private static bool IsP2TransitionDurationThreeSeconds(float duration)
        {
            return duration >= 2.9f && duration <= 3.1f;
        }

        private static bool IsP2TransitionDurationSwitchDefault(float duration)
        {
            return duration >= 1.15f && duration <= 1.35f;
        }

        private void Task2_3PollTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                if (!IsCurrentTask(2, 3)) return;
                TryLogTask2_3SwitchRightIfMatches();
            }
            catch { }
        }

        /// <summary>P2-3 離脱直前に切り替え効果を再確認し、ポーリング取りこぼしを補完する。</summary>
        private void TryLogTask2_3SwitchRightOnTaskBoundary()
        {
            TryLogTask2_3SwitchRightIfMatches();
        }

        private void TryLogTask2_3SwitchRightIfMatches()
        {
            if (_task2_3Logged) return;
            if (Application == null || Application.Presentations == null) return;

            PowerPoint.Presentation pres = null;
            try
            {
                pres = Application.ActivePresentation;
                if (pres == null) return;
                if (!PresentationMatchesP2_3SwitchRight(pres)) return;

                Logger.LogTask2_3SwitchRight();
                _task2_3Logged = true;
            }
            finally
            {
                if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { }
            }
        }

        private static bool PresentationMatchesP2_3SwitchRight(PowerPoint.Presentation pres)
        {
            if (pres == null) return false;
            PowerPoint.Slides slides = null;
            try
            {
                slides = pres.Slides;
                if (slides == null || slides.Count < 5) return false;
                for (int slideNum = 3; slideNum <= 5; slideNum++)
                {
                    PowerPoint.Slide slide = null;
                    try
                    {
                        slide = slides[slideNum];
                        if (slide == null) return false;
                        int effectVal;
                        try { effectVal = (int)slide.SlideShowTransition.EntryEffect; }
                        catch { return false; }
                        if (effectVal != P2_3EffectSwitchRight) return false;
                    }
                    finally
                    {
                        if (slide != null) try { Marshal.ReleaseComObject(slide); } catch { }
                    }
                }
                return true;
            }
            catch { return false; }
            finally
            {
                if (slides != null) try { Marshal.ReleaseComObject(slides); } catch { }
            }
        }

        private void GrayscalePollTimer_Tick(object sender, EventArgs e)
        {
            bool isTask10_4 = IsCurrentTask(10, 4);
            bool isTask8_5 = IsCurrentTask(8, 5);
            if (!isTask10_4 && !isTask8_5)
            {
                _lastBlackAndWhite = false;
                return;
            }
            if (isTask8_5)
                TryObserveTask8_5Grayscale();
            if (!isTask10_4)
                return;
            try
            {
                if (!TryReadBlackAndWhite(out bool current)) return;

                if (current && !_lastBlackAndWhite)
                    Logger.LogTask10_4Grayscale();
                _lastBlackAndWhite = current;
            }
            catch
            {
                // アドインが落ちないように握りつぶす
            }
        }

        private void Task8_5GrayFastPollTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                if (!IsCurrentTask(8, 5)) return;
                TryObserveTask8_5Grayscale();
            }
            catch { }
        }

        /// <summary>8-5 に入った時点の表示モードを基準にする。入場時がグレースケールでも証跡にしない。</summary>
        private void CaptureTask8_5GrayscaleBaseline()
        {
            _task8_5GrayLogged = false;
            _task8_5GraySeen = false;
            _task8_5GrayWasOn = false;
            if (!TryReadBlackAndWhite(out bool current)) return;
            _task8_5GraySeen = true;
            _task8_5GrayWasOn = current;
        }

        /// <summary>この作業中にカラー表示からグレースケールへ変わったときだけ証跡を書く。</summary>
        private void TryObserveTask8_5Grayscale()
        {
            if (_task8_5GrayLogged) return;
            if (!TryReadBlackAndWhite(out bool current)) return;

            if (!_task8_5GraySeen)
            {
                _task8_5GraySeen = true;
                _task8_5GrayWasOn = current;
                return;
            }

            if (!_task8_5GrayWasOn && current)
            {
                Logger.LogTask8_5Grayscale();
                _task8_5GrayLogged = true;
            }
            _task8_5GrayWasOn = current;
        }

        private bool TryReadBlackAndWhite(out bool blackAndWhite)
        {
            blackAndWhite = false;
            try
            {
                if (Application == null) return false;
                dynamic window = Application.ActiveWindow;
                if (window == null) return false;
                blackAndWhite = (Convert.ToInt32(window.BlackAndWhite) == (int)Office.MsoTriState.msoTrue);
                return true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[GrayscalePoll] BlackAndWhite get failed: " + ex.Message);
                return false;
            }
        }

        private void Task7_3PollTimer_Tick(object sender, EventArgs e)
        {
            TryLogTask7_3InsertFromOutline(requireCurrentTask: true);
        }

        /// <summary>
        /// P7-3: 新規スライドに「まとめ」が現れた瞬間の挿入位置（先頭新規の直前）を証跡化する。
        /// AfterSlide=6 のときだけ合格用フラグを立てる。誤位置挿入→後から並べ替えでは出ない。
        /// </summary>
        private void TryLogTask7_3InsertFromOutline(bool requireCurrentTask = true)
        {
            if (_task7_3AfterSlide6Logged) return;
            if (requireCurrentTask && !IsCurrentTask(7, 3)) return;
            try
            {
                if (Application == null || Application.Presentations == null) return;
                PowerPoint.Presentation pres = null;
                try
                {
                    pres = Application.ActivePresentation;
                    if (pres == null) return;

                    string key = null;
                    try { key = (pres.FullName ?? pres.Name ?? "").Trim(); } catch { }
                    PowerPoint.Slides slides = null;
                    try
                    {
                        slides = pres.Slides;
                        if (slides == null) return;

                        var currentIds = new List<int>();
                        for (int i = 1; i <= slides.Count; i++)
                        {
                            PowerPoint.Slide s = null;
                            try
                            {
                                s = slides[i];
                                if (s != null) currentIds.Add(s.SlideID);
                            }
                            finally { if (s != null) try { Marshal.ReleaseComObject(s); } catch { } }
                        }

                        if (string.IsNullOrEmpty(_task7_3PrevPresentationKey)
                            || !string.Equals(_task7_3PrevPresentationKey, key, StringComparison.OrdinalIgnoreCase)
                            || _task7_3PrevSlideIds == null
                            || _task7_3PrevSlideIds.Count == 0)
                        {
                            _task7_3PrevPresentationKey = key;
                            _task7_3PrevSlideIds = new List<int>(currentIds);
                            return;
                        }

                        if (currentIds.Count <= _task7_3PrevSlideIds.Count)
                        {
                            _task7_3PrevSlideIds = new List<int>(currentIds);
                            return;
                        }

                        var prevSet = new HashSet<int>(_task7_3PrevSlideIds);
                        int firstNewPos = -1;
                        bool matomeInNew = false;
                        for (int i = 0; i < currentIds.Count; i++)
                        {
                            if (prevSet.Contains(currentIds[i])) continue;
                            if (firstNewPos < 0) firstNewPos = i + 1;
                            PowerPoint.Slide newSlide = null;
                            try
                            {
                                newSlide = slides[i + 1];
                                if (newSlide != null && SlideContainsText(newSlide, "まとめ"))
                                    matomeInNew = true;
                            }
                            finally { if (newSlide != null) try { Marshal.ReleaseComObject(newSlide); } catch { } }
                        }

                        _task7_3PrevSlideIds = new List<int>(currentIds);

                        if (!matomeInNew || firstNewPos < 1) return;

                        int afterSlide = firstNewPos - 1;
                        Logger.LogTask7_3InsertFromOutline(afterSlide);
                        if (afterSlide == 6)
                            _task7_3AfterSlide6Logged = true;
                    }
                    finally { if (slides != null) try { Marshal.ReleaseComObject(slides); } catch { } }
                }
                finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[Task7-3Poll] " + ex.Message);
            }
        }

        private static bool SlideContainsText(PowerPoint.Slide slide, string searchText)
        {
            if (slide == null || string.IsNullOrEmpty(searchText)) return false;
            PowerPoint.Shapes shapes = null;
            try
            {
                shapes = slide.Shapes;
                if (shapes == null) return false;
                for (int i = 1; i <= shapes.Count; i++)
                {
                    PowerPoint.Shape sh = null;
                    try
                    {
                        sh = shapes[i];
                        if (sh == null) continue;
                        try
                        {
                            if (sh.HasTextFrame == Office.MsoTriState.msoTrue
                                && sh.TextFrame.HasText == Office.MsoTriState.msoTrue)
                            {
                                string t = sh.TextFrame.TextRange.Text ?? "";
                                if (t.IndexOf(searchText, StringComparison.OrdinalIgnoreCase) >= 0)
                                    return true;
                            }
                        }
                        catch { }
                    }
                    finally { if (sh != null) try { Marshal.ReleaseComObject(sh); } catch { } }
                }
            }
            catch { }
            finally { if (shapes != null) try { Marshal.ReleaseComObject(shapes); } catch { } }
            return false;
        }

        private void Kiosk7_4PollTimer_Tick(object sender, EventArgs e)
        {
            if (_task7_4KioskLogged) return;
            bool isTask7_4 = IsCurrentTask(7, 4);
            bool isTask6_3 = IsCurrentTask(6, 3);
            if (!isTask7_4 && !isTask6_3) return;
            try
            {
                if (Application == null || Application.Presentations == null) return;
                PowerPoint.Presentation pres = null;
                try
                {
                    pres = Application.ActivePresentation;
                    if (pres == null) return;
                    PowerPoint.SlideShowSettings ss = null;
                    try
                    {
                        ss = pres.SlideShowSettings;
                        if (ss == null) return;
                        if (ss.ShowType == PowerPoint.PpSlideShowType.ppShowTypeKiosk)
                        {
                            if (isTask6_3)
                                Logger.LogTask6_3Kiosk();
                            else if (isTask7_4)
                                Logger.LogTask7_4Kiosk();
                            _task7_4KioskLogged = true;
                        }
                    }
                    finally { if (ss != null) try { Marshal.ReleaseComObject(ss); } catch { } }
                }
                finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
            }
            catch { }
        }

        private void Task1_2To1_4PollTimer_Tick(object sender, EventArgs e)
        {
            try
            {
                if (Application == null || Application.Presentations == null) return;
                if (!IsCurrentTask(1, 2) && !IsCurrentTask(1, 3) && !IsCurrentTask(1, 4) && !IsCurrentTask(1, 8)) return;

                PowerPoint.Presentation pres = null;
                try
                {
                    pres = Application.ActivePresentation;
                    if (pres == null) return;

                    if (IsCurrentTask(1, 2) && !_task1_2Logged)
                    {
                        PowerPoint.Slides slides = null;
                        PowerPoint.Slide slide2 = null;
                        PowerPoint.Slide slide3 = null;
                        PowerPoint.CustomLayout l2 = null;
                        PowerPoint.CustomLayout l3 = null;
                        try
                        {
                            slides = pres.Slides;
                            if (slides != null && slides.Count >= 3)
                            {
                                slide2 = slides[2];
                                slide3 = slides[3];
                                if (slide2 != null && slide3 != null)
                                {
                                    l2 = slide2.CustomLayout;
                                    l3 = slide3.CustomLayout;
                                    string n2 = l2?.Name ?? "";
                                    string n3 = l3?.Name ?? "";
                                    if (!string.IsNullOrEmpty(n2) && string.Equals(n2, n3, StringComparison.OrdinalIgnoreCase))
                                    {
                                        Logger.LogTask1_2Duplicate();
                                        _task1_2Logged = true;
                                    }
                                }
                            }
                        }
                        finally
                        {
                            if (l2 != null) try { Marshal.ReleaseComObject(l2); } catch { }
                            if (l3 != null) try { Marshal.ReleaseComObject(l3); } catch { }
                            if (slide2 != null) try { Marshal.ReleaseComObject(slide2); } catch { }
                            if (slide3 != null) try { Marshal.ReleaseComObject(slide3); } catch { }
                            if (slides != null) try { Marshal.ReleaseComObject(slides); } catch { }
                        }
                    }

                    if (IsCurrentTask(1, 3) && !_task1_3Logged)
                    {
                        PowerPoint.Slides slides = null;
                        PowerPoint.Slide slide3 = null;
                        try
                        {
                            slides = pres.Slides;
                            if (slides != null && slides.Count >= 3)
                            {
                                slide3 = slides[3];
                                if (slide3 != null && slide3.SlideShowTransition.Hidden == Office.MsoTriState.msoTrue)
                                {
                                    Logger.LogTask1_3Hide();
                                    _task1_3Logged = true;
                                }
                            }
                        }
                        finally
                        {
                            if (slide3 != null) try { Marshal.ReleaseComObject(slide3); } catch { }
                            if (slides != null) try { Marshal.ReleaseComObject(slides); } catch { }
                        }
                    }

                    if (IsCurrentTask(1, 4) && !_task1_4Logged)
                    {
                        string key = null;
                        try { key = (pres.FullName ?? pres.Name ?? "").Trim(); } catch { }
                        PowerPoint.Slides slides = null;
                        try
                        {
                            slides = pres.Slides;
                            if (slides == null) return;
                            var currentIds = new List<int>();
                            for (int i = 1; i <= slides.Count; i++)
                            {
                                PowerPoint.Slide s = null;
                                try
                                {
                                    s = slides[i];
                                    if (s != null) currentIds.Add(s.SlideID);
                                }
                                finally { if (s != null) try { Marshal.ReleaseComObject(s); } catch { } }
                            }

                            if (string.IsNullOrEmpty(_task1_4PrevPresentationKey) || !string.Equals(_task1_4PrevPresentationKey, key, StringComparison.OrdinalIgnoreCase))
                            {
                                _task1_4PrevPresentationKey = key;
                                _task1_4PrevSlideIds = new List<int>(currentIds);
                                return;
                            }

                            if (_task1_4PrevSlideIds.Count >= 3 && currentIds.Count < _task1_4PrevSlideIds.Count)
                            {
                                int deletedId = _task1_4PrevSlideIds[2];
                                if (!currentIds.Contains(deletedId))
                                {
                                    Logger.LogTask1_4DeleteThirdSlide();
                                    _task1_4Logged = true;
                                }
                            }
                            _task1_4PrevSlideIds = new List<int>(currentIds);
                        }
                        finally { if (slides != null) try { Marshal.ReleaseComObject(slides); } catch { } }
                    }

                    if (IsCurrentTask(1, 8) && !_task1_8Logged && TryDetectTask1_8SummaryZoomLinks(pres))
                    {
                        Logger.LogTask1_8SummaryZoom();
                        _task1_8Logged = true;
                    }
                }
                finally { if (pres != null) try { Marshal.ReleaseComObject(pres); } catch { } }
            }
            catch { }
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            if (_taskFilePollTimer != null)
            {
                _taskFilePollTimer.Stop();
                _taskFilePollTimer.Dispose();
                _taskFilePollTimer = null;
            }
            if (_kiosk7_4PollTimer != null)
            {
                _kiosk7_4PollTimer.Stop();
                _kiosk7_4PollTimer.Dispose();
                _kiosk7_4PollTimer = null;
            }
            if (_task7_3PollTimer != null)
            {
                _task7_3PollTimer.Stop();
                _task7_3PollTimer.Dispose();
                _task7_3PollTimer = null;
            }
            if (_task1_2To1_4PollTimer != null)
            {
                _task1_2To1_4PollTimer.Stop();
                _task1_2To1_4PollTimer.Dispose();
                _task1_2To1_4PollTimer = null;
            }
            if (_task2_1PollTimer != null)
            {
                _task2_1PollTimer.Stop();
                _task2_1PollTimer.Dispose();
                _task2_1PollTimer = null;
            }
            if (_task2_2PollTimer != null)
            {
                _task2_2PollTimer.Stop();
                _task2_2PollTimer.Dispose();
                _task2_2PollTimer = null;
            }
            if (_task2_3PollTimer != null)
            {
                _task2_3PollTimer.Stop();
                _task2_3PollTimer.Dispose();
                _task2_3PollTimer = null;
            }
            if (_printOptionsPollTimer != null)
            {
                _printOptionsPollTimer.Stop();
                _printOptionsPollTimer.Dispose();
                _printOptionsPollTimer = null;
            }
            if (_audio9_3PollTimer != null)
            {
                _audio9_3PollTimer.Stop();
                _audio9_3PollTimer.Dispose();
                _audio9_3PollTimer = null;
            }
            if (_layout10_7PollTimer != null)
            {
                _layout10_7PollTimer.Stop();
                _layout10_7PollTimer.Dispose();
                _layout10_7PollTimer = null;
            }
            if (_glow4_3PollTimer != null)
            {
                _glow4_3PollTimer.Stop();
                _glow4_3PollTimer.Dispose();
                _glow4_3PollTimer = null;
            }
            if (_task4_3GlowFastPollTimer != null)
            {
                _task4_3GlowFastPollTimer.Stop();
                _task4_3GlowFastPollTimer.Dispose();
                _task4_3GlowFastPollTimer = null;
            }
            if (_grayscalePollTimer != null)
            {
                _grayscalePollTimer.Stop();
                _grayscalePollTimer.Dispose();
                _grayscalePollTimer = null;
            }
            if (_task8_5GrayFastPollTimer != null)
            {
                _task8_5GrayFastPollTimer.Stop();
                _task8_5GrayFastPollTimer.Dispose();
                _task8_5GrayFastPollTimer = null;
            }
            if (_slideSize8_3PollTimer != null)
            {
                _slideSize8_3PollTimer.Stop();
                _slideSize8_3PollTimer.Dispose();
                _slideSize8_3PollTimer = null;
            }
            if (_task8_3FastPollTimer != null)
            {
                _task8_3FastPollTimer.Stop();
                _task8_3FastPollTimer.Dispose();
                _task8_3FastPollTimer = null;
            }
            System.Diagnostics.Debug.WriteLine("[PowerPointAddIn1] Add-in shutdown");
        }

        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            System.Diagnostics.Debug.WriteLine("[ThisAddIn] CreateRibbonExtensibilityObject called");
            return new Ribbon();
        }

        private static bool IsCurrentTask(int projectId, int taskId)
        {
            return CurrentTaskProjectId == projectId && CurrentTaskTaskId == taskId;
        }

        #region VSTO で生成されたコード

        /// <summary>
        /// デザイナーのサポートに必要なメソッドです。
        /// このメソッドの内容をコード エディターで変更しないでください。
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        
        #endregion
    }
}
