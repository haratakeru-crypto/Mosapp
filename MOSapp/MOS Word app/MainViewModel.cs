using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Input;
using System.Windows.Threading;
using System.Reflection;
using WordApp = Microsoft.Office.Interop.Word.Application;
using WordDoc = Microsoft.Office.Interop.Word.Document;
using WordWindow = Microsoft.Office.Interop.Word.Window;
using Microsoft.Office.Interop.Word;
using System.Runtime.InteropServices;
using System.Diagnostics;
using System.Threading;
using Libraries;

namespace MOS_Word_app
{
    public class ProjectInfo
    {
        public string Name { get; set; }
        public string FilePath { get; set; }
        public string Group { get; set; }
        public int ProjectNumber { get; set; }
    }

    public class MainViewModel : INotifyPropertyChanged
    {
        #region Win32 (docx 最前面表示用)
        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc enumProc, IntPtr lParam);
        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
        [DllImport("user32.dll")]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);
        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
        #endregion

        private int _selectedTabIndex;
        private string _resultMessage;
        private bool _showScoreButton = true;
        private bool _showAnswerGuide = true;
        private bool _isAnswerGuideOpen;
        private bool _isBulkResetInProgress;
        private TabTaskInfo _currentTabTask;
        private ProjectViewModel _currentProject;
        private int _endExamShutdownStarted;
        private bool _isShutdownWaitOverlayVisible;

        public MainViewModel()
        {
            LoadProjects();
            LoadVariantLaunchProjects();
            OpenProjectCommand = new RelayCommand(p => ExecuteOpenProject(p, openAsVariant: false), _ => !_isOpeningProject && !_isBulkResetInProgress);
            OpenVariantProjectCommand = new RelayCommand(p => ExecuteOpenProject(p, openAsVariant: true), CanOpenVariantProject);
            TabSearchCommand = new RelayCommand(ExecuteTabSearch);
            EndExamCommand = new RelayCommand(_ => ExecuteEndExam());
            TabTasks = new ObservableCollection<TabTaskInfo>();
        }

        public ObservableCollection<ProjectGroupViewModel> ProjectGroups { get; set; } = new ObservableCollection<ProjectGroupViewModel>();

        public IReadOnlyList<ProjectViewModel> VariantLaunchProjects { get; private set; } = Array.Empty<ProjectViewModel>();

        public ICommand OpenVariantProjectCommand { get; }

        public bool IsVariantMode { get; private set; }

        public int SelectedTabIndex
        {
            get => _selectedTabIndex;
            set
            {
                _selectedTabIndex = value;
                OnPropertyChanged();
            }
        }

        /// <summary>ヘッダーの「すべてリセット」用。演習(Group1)固定。</summary>
        public int CurrentGroupIdForReset => 1;

        public string ResultMessage
        {
            get => _resultMessage;
            set
            {
                _resultMessage = value;
                OnPropertyChanged();
            }
        }

        /// <summary>前試験の Word 終了待ちオーバーレイ（プロジェクト選択で連打したときのフィードバック）</summary>
        public bool IsShutdownWaitOverlayVisible
        {
            get => _isShutdownWaitOverlayVisible;
            set
            {
                if (_isShutdownWaitOverlayVisible == value)
                    return;
                _isShutdownWaitOverlayVisible = value;
                OnPropertyChanged();
            }
        }

        public ICommand OpenProjectCommand { get; }
        public ICommand TabSearchCommand { get; }
        /// <summary>試験終了（Excel EndExam 相当）。AppBar 閉じる／Alt+F4 から呼ぶ。</summary>
        public ICommand EndExamCommand { get; }

        public bool IsBulkResetInProgress => _isBulkResetInProgress;

        public void SetBulkResetInProgress(bool value)
        {
            if (_isBulkResetInProgress == value)
                return;
            _isBulkResetInProgress = value;
            OnPropertyChanged(nameof(IsBulkResetInProgress));
            OnPropertyChanged(nameof(IsNavigationLocked));
            CommandManager.InvalidateRequerySuggested();
        }

        public ObservableCollection<TabTaskInfo> TabTasks { get; set; }

        public TabTaskInfo CurrentTabTask
        {
            get => _currentTabTask;
            set
            {
                _currentTabTask = value;
                OnPropertyChanged();
            }
        }

        public ProjectViewModel CurrentProject
        {
            get => _currentProject;
            set
            {
                _currentProject = value;
                OnPropertyChanged();
                OnPropertyChanged(nameof(CurrentProjectName));
            }
        }

        public string CurrentProjectName => CurrentProject?.Name ?? "";

        /// <summary>採点ボタンをアプリバーに表示するか。デフォルトは表示。</summary>
        public bool ShowScoreButton
        {
            get => _showScoreButton;
            set { _showScoreButton = value; OnPropertyChanged(nameof(ShowScoreButton)); }
        }

        /// <summary>解答手順ガイドの表示。デフォルトは表示。</summary>
        public bool ShowAnswerGuide
        {
            get => _showAnswerGuide;
            set
            {
                if (_showAnswerGuide == value)
                    return;
                _showAnswerGuide = value;
                OnPropertyChanged(nameof(ShowAnswerGuide));
                NotifyAnswerGuideStateChanged();
                if (!value)
                    RequestCloseAnswerGuide();
            }
        }

        /// <summary>通常教材は紙芝居手順、類題はテキスト手順を出す。どちらもプロジェクト選択のオン/オフに従う。</summary>
        public bool ShowAnswerGuideEffective
        {
            get
            {
                if (!ShowAnswerGuide)
                    return false;
                if (IsVariantMode)
                    return true;
                return CurrentProject == null || CurrentProject.GroupId == 1;
            }
        }

        /// <summary>解答手順ガイド表示中。</summary>
        public bool IsAnswerGuideOpen => _isAnswerGuideOpen;

        /// <summary>リセット・レビュー・次プロ・終了を抑止する統合ロック。</summary>
        public bool IsNavigationLocked => _isAnswerGuideOpen || _isBulkResetInProgress;

        public event EventHandler CloseAnswerGuideRequested;

        public void SetAnswerGuideOpen(bool open)
        {
            if (_isAnswerGuideOpen == open)
                return;
            _isAnswerGuideOpen = open;
            OnPropertyChanged(nameof(IsAnswerGuideOpen));
            OnPropertyChanged(nameof(IsNavigationLocked));
            CommandManager.InvalidateRequerySuggested();
        }

        public void RequestCloseAnswerGuide()
        {
            CloseAnswerGuideRequested?.Invoke(this, EventArgs.Empty);
        }

        private void NotifyAnswerGuideStateChanged()
        {
            OnPropertyChanged(nameof(ShowAnswerGuideEffective));
            OnPropertyChanged(nameof(IsNavigationLocked));
            CommandManager.InvalidateRequerySuggested();
        }

        public event EventHandler ShowAppBarRequested;
        public event EventHandler HideMainWindowRequested;
        public event EventHandler ShowMainWindowRequested;
        public event EventHandler ExamEnded;

        private void LoadProjects()
        {
            // Group1（演習）のみ。教材パスとファイル名は WordDataPathHelper の規約に従う。
            for (int groupId = 1; groupId <= 1; groupId++)
            {
                var group = new ProjectGroupViewModel { GroupId = groupId, GroupName = $"Group {groupId}" };

                for (int projectId = 1; projectId <= 10; projectId++)
                {
                    string filePath = WordDataPathHelper.FindExistingWorkingFile(groupId, projectId);
                    if (string.IsNullOrEmpty(filePath))
                    {
                        try
                        {
                            WordDataPathHelper.EnsureCanonicalTemplate(groupId, projectId);
                            filePath = WordDataPathHelper.GetWorkingFilePath(groupId, projectId);
                        }
                        catch (FileNotFoundException) { }
                    }

                    group.Projects.Add(new ProjectViewModel
                    {
                        GroupId = groupId,
                        ProjectId = projectId,
                        Name = $"プロジェクト{projectId}",
                        FilePath = filePath
                    });
                }
                
                ProjectGroups.Add(group);
            }
        }

        private void LoadVariantLaunchProjects()
        {
            var projects = new List<ProjectViewModel>();
            var ids = VariantProblemWorkbook.GetProjectIds().ToList();
            if (ids.Count == 0)
            {
                for (int projectId = 1; projectId <= 8; projectId++)
                    ids.Add(projectId);
            }

            foreach (int projectId in ids)
            {
                string filePath = WordDataPathHelper.FindVariantWorkingFile(1, projectId, 1);
                projects.Add(new ProjectViewModel
                {
                    GroupId = 1,
                    ProjectId = projectId,
                    Name = $"プロジェクト{projectId}",
                    FilePath = filePath
                });
            }

            VariantLaunchProjects = projects;
        }

        public List<WordResetTarget> GetBulkResetTargets(WordBulkResetScope scope)
        {
            var targets = new List<WordResetTarget>();
            int groupId = CurrentGroupIdForReset;

            if (scope == WordBulkResetScope.Textbook || scope == WordBulkResetScope.All)
            {
                ProjectGroupViewModel group = ProjectGroups?.FirstOrDefault(g => g.GroupId == groupId);
                if (group?.Projects != null)
                {
                    foreach (ProjectViewModel project in group.Projects)
                    {
                        string templatePath;
                        try
                        {
                            templatePath = WordDataPathHelper.EnsureCanonicalTemplate(groupId, project.ProjectId);
                        }
                        catch
                        {
                            continue;
                        }

                        targets.Add(new WordResetTarget
                        {
                            GroupId = groupId,
                            ProjectId = project.ProjectId,
                            VariantSetNo = 0,
                            Label = "演習 プロジェクト" + project.ProjectId,
                            WorkingPath = WordDataPathHelper.GetWorkingFilePathForSource(
                                groupId, project.ProjectId, templatePath),
                            TemplatePath = templatePath
                        });
                    }
                }
            }

            if (scope == WordBulkResetScope.Variant || scope == WordBulkResetScope.All)
            {
                int variantSetNo = WordBulkResetCoordinator.DefaultVariantSetNo;
                if (VariantLaunchProjects != null)
                {
                    foreach (ProjectViewModel project in VariantLaunchProjects)
                    {
                        string templatePath = WordDataPathHelper.FindVariantTemplateFile(
                            project.GroupId, project.ProjectId, variantSetNo);
                        if (string.IsNullOrEmpty(templatePath) || !File.Exists(templatePath))
                            continue;

                        targets.Add(new WordResetTarget
                        {
                            GroupId = project.GroupId,
                            ProjectId = project.ProjectId,
                            VariantSetNo = variantSetNo,
                            Label = "類題 プロジェクト" + project.ProjectId,
                            WorkingPath = WordDataPathHelper.ResolveVariantWorkingFilePath(
                                project.GroupId, project.ProjectId, variantSetNo, templatePath),
                            TemplatePath = templatePath
                        });
                    }
                }
            }

            return targets;
        }

        /// <summary>一括リセット前後に Word 文書を閉じる。</summary>
        public static void CloseAllOpenWordDocuments()
        {
            CloseAllWordDocuments();
        }

        public static bool IsWordFileLocked(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                return false;

            try
            {
                using (FileStream stream = File.Open(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                    return false;
            }
            catch (IOException)
            {
                return true;
            }
            catch
            {
                return false;
            }
        }

        private bool CanOpenVariantProject(object parameter)
        {
            if (_isOpeningProject || _isBulkResetInProgress)
                return false;
            if (!(parameter is ProjectViewModel project))
                return true;
            return WordDataPathHelper.IsVariantFileAvailable(project.GroupId, project.ProjectId, 1);
        }

        private bool _isOpeningProject;

        public void EnableProjectSelection()
        {
            var dispatcher = System.Windows.Application.Current?.Dispatcher;
            if (dispatcher != null && !dispatcher.CheckAccess())
            {
                dispatcher.BeginInvoke(new Action(EnableProjectSelection));
                return;
            }

            if (!_isOpeningProject)
                return;
            _isOpeningProject = false;
            CommandManager.InvalidateRequerySuggested();
        }

        private void DisableProjectSelection()
        {
            _isOpeningProject = true;
            CommandManager.InvalidateRequerySuggested();
        }

        /// <summary>
        /// Excel ExecuteEndExam 相当。UI を先に戻し、Word 終了は STA 裏スレッド。
        /// </summary>
        private void ExecuteEndExam()
        {
            if (Interlocked.CompareExchange(ref _endExamShutdownStarted, 1, 0) != 0)
            {
                System.Diagnostics.Debug.WriteLine("[ExecuteEndExam] duplicate call ignored");
                WordLifecycleDiag.Log("EndExam", "duplicate-ignored");
                return;
            }

            try { Views.WordStartupInputGate.End(); } catch { /* ignore */ }
            RequestCloseAnswerGuide();

            CurrentProject = null;
            IsVariantMode = false;
            NotifyAnswerGuideStateChanged();
            ResultMessage = "試験を終了しました。";
            WordLifecycleDiag.Log(
                "EndExam",
                $"begin-ui knownPid={WordApplicationManager.CurrentExamPid} gen={WordApplicationManager.CurrentSessionGeneration}");

            // Word 終了は Closing 外の STA スレッド。開始時点 PID／世代だけを対象にする。
            WordApplicationManager.BeginShutdownWordForEndExam("EndExam");

            ExamEnded?.Invoke(this, EventArgs.Empty);
            ShowMainWindowRequested?.Invoke(this, EventArgs.Empty);
            EnableProjectSelection();
            WordLifecycleDiag.Log("EndExam", "ui-returned");
        }

        private void ExecuteOpenProject(object parameter)
        {
            ExecuteOpenProject(parameter, openAsVariant: false);
        }

        /// <summary>
        /// 前試験の Word 終了が完了するまで待つ。Excel WaitForExcelShutdownToCompleteBeforeOpeningProject 相当。
        /// 400ms 超えたらオーバーレイを出し、タイムアウト時は ResultMessage を設定して false。
        /// </summary>
        public bool WaitForWordShutdownToCompleteBeforeOpeningProject()
        {
            if (WordApplicationManager.WaitForWordShutdownToCompleteBeforeOpening(0))
                return true;

            const int maxWaitMs = 12_000;
            const int overlayDelayMs = 400;
            var disp = System.Windows.Application.Current?.Dispatcher;
            var sw = Stopwatch.StartNew();
            var overlayShown = false;
            try
            {
                while (sw.ElapsedMilliseconds < maxWaitMs)
                {
                    if (WordApplicationManager.WaitForWordShutdownToCompleteBeforeOpening(50))
                        return true;

                    if (!overlayShown && sw.ElapsedMilliseconds >= overlayDelayMs)
                    {
                        IsShutdownWaitOverlayVisible = true;
                        overlayShown = true;
                        disp?.Invoke(() => { }, DispatcherPriority.Loaded);
                    }
                    else
                    {
                        disp?.Invoke(() => { }, DispatcherPriority.Background);
                    }
                }

                ResultMessage =
                    "終了処理の完了に時間がかかっています。少し待ってから、もう一度開いてください。";
                return false;
            }
            finally
            {
                IsShutdownWaitOverlayVisible = false;
            }
        }

        /// <summary>
        /// 結果画面を閉じたとき（Excel EnsureExitCleanup 相当）。Word Quit はしない。
        /// </summary>
        public void ClearExamSessionForResultExit()
        {
            try { Views.WordStartupInputGate.End(); } catch { /* ignore */ }
            RequestCloseAnswerGuide();
            CurrentProject = null;
            IsVariantMode = false;
            NotifyAnswerGuideStateChanged();
            // 次のオープンで EndExam 可能にする
            Interlocked.Exchange(ref _endExamShutdownStarted, 0);
            EnableProjectSelection();
            WordLifecycleDiag.Log("ClearExamSessionForResultExit", "ui-cleared");
        }

        /// <summary>
        /// 採点ログ等の結果画面が modeless で残っている場合に閉じる。
        /// プロジェクト選択から新規に開くときに前面に重ならないようにする。
        /// Phase4: 退出掃除（Word Quit / AppBar Close）は走らせない。
        /// </summary>
        private static void CloseOpenResultWindows()
        {
            try
            {
                var app = System.Windows.Application.Current;
                if (app == null)
                    return;

                void CloseAll()
                {
                    foreach (var window in app.Windows.OfType<Views.ResultWindow>().ToList())
                    {
                        try { window.DismissWithoutExitCleanup(); }
                        catch
                        {
                            try { window.Close(); } catch { /* ignore */ }
                        }
                    }

                    // 採点レビューが裏に残ると Closed で AppBar 再表示が走るため、先に外す
                    foreach (var review in app.Windows.OfType<Views.ReviewPageWindow>().ToList())
                    {
                        try { review.Close(); } catch { /* ignore */ }
                    }
                }

                var dispatcher = app.Dispatcher;
                if (dispatcher != null && !dispatcher.CheckAccess())
                    dispatcher.Invoke(CloseAll);
                else
                    CloseAll();
            }
            catch
            {
                /* ignore */
            }
        }

        private void ExecuteOpenProject(object parameter, bool openAsVariant)
        {
            if (_isBulkResetInProgress)
                return;

            if (!MosPracticeClient.ExamStartGuard.EnsureRegistered())
                return;

            // 採点ログ等の結果画面が残っていると前面に重なるため、プロジェクト開始時に閉じる
            CloseOpenResultWindows();

            if (!(parameter is ProjectViewModel))
            {
                return;
            }
            var project = (ProjectViewModel)parameter;
            DisableProjectSelection();
            {
                if (openAsVariant)
                {
                    string variantPath = WordDataPathHelper.FindVariantWorkingFile(project.GroupId, project.ProjectId, 1);
                    if (string.IsNullOrEmpty(variantPath) || !File.Exists(variantPath))
                    {
                        EnableProjectSelection();
                        ResultMessage = $"エラー: 類題ファイルが見つかりません: {variantPath ?? "パスが設定されていません"}";
                        return;
                    }
                    project.FilePath = variantPath;
                }
                else if (string.IsNullOrEmpty(project.FilePath))
                {
                    EnableProjectSelection();
                    ResultMessage = $"エラー: ファイルが見つかりません: {project.FilePath ?? "パスが設定されていません"}";
                    return;
                }
                // 作業ファイルが無い場合は正規テンプレート（互換元からの安全な生成を含む）から作成する。
                else if (!File.Exists(project.FilePath))
                {
                    try
                    {
                        project.FilePath = WordDataPathHelper.EnsureWorkingFile(
                            project.GroupId, project.ProjectId);
                    }
                    catch (Exception exCopy)
                    {
                        EnableProjectSelection();
                        ResultMessage = $"エラー: ファイルをコピーできませんでした: {exCopy.Message}";
                        return;
                    }
                }

                // VSTOアドインのインストール状態をチェック
                var vstoStatus = Libraries.VSTOInstallerHelper.GetInstallStatus();
                if (!vstoStatus.IsInstalled)
                {
                    string message = vstoStatus.GetInstallationMessage();
                    var owner = System.Windows.Application.Current?.MainWindow;
                    string vstoBody = message + "\n\nこのままWordを起動しますか？\n（VSTOが必要なタスクの採点が正しく行われない可能性があります）";
                    MessageBoxResult result = owner != null
                        ? MessageBox.Show(owner, vstoBody, "VSTOアドイン未インストール", MessageBoxButton.YesNo, MessageBoxImage.Warning)
                        : MessageBox.Show(vstoBody, "VSTOアドイン未インストール", MessageBoxButton.YesNo, MessageBoxImage.Warning);

                    if (result == MessageBoxResult.No)
                    {
                        EnableProjectSelection();
                        ResultMessage = "Wordの起動をキャンセルしました。";
                        return;
                    }
                }

                // Excel と同様: UI スレッドで終了ゲート待ち（400ms 超でオーバーレイ）
                if (!WaitForWordShutdownToCompleteBeforeOpeningProject())
                {
                    EnableProjectSelection();
                    WordLifecycleDiag.Log(
                        "OpenProject",
                        "blocked-by-shutdown-gate variant=" + openAsVariant
                        + " P" + project.ProjectId);
                    return;
                }

                Views.WordStartupInputGate.Begin();

                string targetPath = NormalizeDocumentPath(project.FilePath);
                bool switchingProject = CurrentProject != null
                    && !string.Equals(NormalizeDocumentPath(CurrentProject.FilePath), targetPath, StringComparison.OrdinalIgnoreCase);
                var dispatcher = System.Windows.Application.Current?.Dispatcher;

                // 前回 EndExam の終了フラグをリセット（Excel と同様、新規オープンで再終了可能にする）
                Interlocked.Exchange(ref _endExamShutdownStarted, 0);

                // アドイン待ちは画面スレッドの外で行い、準備中ダイアログを描けるようにする。
                System.Threading.Tasks.Task.Run(() =>
                {
                    bool opened = false;
                    string errorMessage = null;
                    try
                    {
                        if (switchingProject)
                            SaveAndCloseAllWordDocuments();

                        WordApplicationManager.TryCloseOpenDocumentByPath(project.FilePath);
                        opened = WordApplicationManager.TryOpenExamDocument(project.FilePath, out _, makeVisible: true);
                    }
                    catch (Exception ex)
                    {
                        errorMessage = ex.Message;
                        System.Diagnostics.Debug.WriteLine($"エラー詳細: {ex.StackTrace}");
                    }

                    if (dispatcher == null)
                    {
                        EnableProjectSelection();
                        return;
                    }

                    dispatcher.BeginInvoke(new Action(() =>
                    {
                        if (!opened)
                        {
                            Views.WordStartupInputGate.End();
                            EnableProjectSelection();
                            ResultMessage = errorMessage != null
                                ? $"エラー: ファイルを開けませんでした: {errorMessage}"
                                : $"エラー: Wordファイルを開けませんでした: {Path.GetFileName(project.FilePath)}";
                            WordLifecycleDiag.Log(
                                "OpenProject.UI",
                                $"failed variant={openAsVariant} P{project.ProjectId}");
                            return;
                        }

                        WordLifecycleDiag.Log(
                            "OpenProject.UI",
                            $"opened variant={openAsVariant} P{project.ProjectId} file={Path.GetFileName(project.FilePath)}");
                        IsVariantMode = openAsVariant;
                        CurrentProject = project;
                        NotifyAnswerGuideStateChanged();
                        if (IsVariantMode)
                            RequestCloseAnswerGuide();
                        HideMainWindowRequested?.Invoke(this, EventArgs.Empty);
                        ShowAppBarRequested?.Invoke(this, EventArgs.Empty);
                        ApplyExamWindowLayoutFromOpenProject();
                        BringWordWindowToForeground();
                        ResultMessage = $"Wordファイルを開きました: {Path.GetFileName(project.FilePath)}";
                    }));
                });
            }
        }

        /// <summary>
        /// 開いているすべての Word 文書を保存する。
        /// </summary>
        private static void SaveAllWordDocuments()
        {
            try
            {
                WordApp wordApp = null;
                try
                {
                    wordApp = (WordApp)Marshal.GetActiveObject("Word.Application");
                }
                catch (COMException)
                {
                    return;
                }
                if (wordApp == null) return;
                try
                {
                    wordApp.DisplayAlerts = WdAlertLevel.wdAlertsNone;
                    for (int i = wordApp.Documents.Count; i >= 1; i--)
                    {
                        WordDoc doc = null;
                        try
                        {
                            doc = wordApp.Documents[i];
                            if (!doc.Saved)
                                doc.Save();
                        }
                        catch (COMException comEx) when (comEx.HResult == unchecked((int)0x80010108))
                        {
                            break;
                        }
                        catch (Exception ex)
                        {
                            System.Diagnostics.Debug.WriteLine($"[SaveAllWordDocuments] 保存エラー: {ex.Message}");
                        }
                        finally
                        {
                            try { if (doc != null) Marshal.ReleaseComObject(doc); } catch { }
                        }
                    }
                }
                finally
                {
                    try { if (wordApp != null) Marshal.ReleaseComObject(wordApp); } catch { }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[SaveAllWordDocuments] Error: {ex.Message}");
            }
        }

        /// <summary>
        /// プロジェクト切替前に作業内容をディスクに残して Word 文書を閉じる。
        /// </summary>
        private static void SaveAndCloseAllWordDocuments()
        {
            SaveAllWordDocuments();
            CloseAllWordDocuments();
        }

        private static string NormalizeDocumentPath(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
                return string.Empty;
            try
            {
                return Path.GetFullPath(path).ToLowerInvariant();
            }
            catch
            {
                return path.ToLowerInvariant();
            }
        }

        /// <summary>
        /// 開いているすべてのWord文書を閉じる（保存しない）。
        /// すべてリセット実行後に呼び、次に開くときに初期化されたファイルが開くようにする。
        /// </summary>
        private static void CloseAllWordDocuments()
        {
            try
            {
                WordApp wordApp = null;
                try
                {
                    wordApp = (WordApp)Marshal.GetActiveObject("Word.Application");
                }
                catch (COMException)
                {
                    return;
                }
                if (wordApp == null) return;
                try
                {
                    while (wordApp.Documents.Count > 0)
                    {
                        WordDoc openDoc = null;
                        try
                        {
                            openDoc = wordApp.Documents[1];
                            openDoc.Close(SaveChanges: false);
                        }
                        catch (COMException comEx) when (comEx.HResult == unchecked((int)0x80010108))
                        {
                            break;
                        }
                        catch (Exception closeEx)
                        {
                            System.Diagnostics.Debug.WriteLine($"[CloseAllWordDocuments] 閉じる際のエラー: {closeEx.Message}");
                        }
                        finally
                        {
                            try { if (openDoc != null) Marshal.ReleaseComObject(openDoc); } catch { }
                        }
                    }
                }
                finally
                {
                    try { if (wordApp != null) Marshal.ReleaseComObject(wordApp); } catch { }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[CloseAllWordDocuments] Error: {ex.Message}");
            }
        }

        /// <summary>プロジェクト再開時に試験用レイアウトを適用する（採点用サイズのまま残るのを防ぐ）。</summary>
        private static void ApplyExamWindowLayoutFromOpenProject()
        {
            var uiTestBar = System.Windows.Application.Current.Windows
                .OfType<Views.UiTestAppBarWindow>().FirstOrDefault();
            if (uiTestBar != null)
            {
                uiTestBar.ApplyExamWindowLayout();
                return;
            }

            var appBar = System.Windows.Application.Current.Windows
                .OfType<Views.AppBarWindow>().FirstOrDefault();
            appBar?.ApplyExamWindowLayout();
        }

        /// <summary>
        /// WINWORD プロセスのメインウィンドウ（OpusApp）を検索し、SetForegroundWindow で最前面にする。
        /// </summary>
        private static void BringWordWindowToForeground()
        {
            IntPtr wordHwnd = IntPtr.Zero;
            var wordProcesses = Process.GetProcessesByName("WINWORD");
            if (wordProcesses.Length == 0) return;
            uint targetPid = (uint)wordProcesses[0].Id;
            try
            {
                EnumWindows((hWnd, lParam) =>
                {
                    GetWindowThreadProcessId(hWnd, out uint pid);
                    if (pid != targetPid) return true;
                    var sb = new StringBuilder(256);
                    GetClassName(hWnd, sb, sb.Capacity);
                    if (sb.ToString() != "OpusApp") return true;
                    wordHwnd = hWnd;
                    return false;
                }, IntPtr.Zero);
                if (wordHwnd != IntPtr.Zero)
                    SetForegroundWindow(wordHwnd);
            }
            finally
            {
                foreach (var p in wordProcesses) p.Dispose();
            }
        }

        private void ExecuteTabSearch(object parameter)
        {
            try
            {
                // CSVファイルを読み込む（起動はしない）
                // 複数のパスを試す
                string csvPath = null;
                string[] possiblePaths = new string[]
                {
                    Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "tabapp", "CSV", "MOSタブアプリ正誤判定表251121.csv"),
                    Path.Combine(Directory.GetCurrentDirectory(), "tabapp", "CSV", "MOSタブアプリ正誤判定表251121.csv"),
                    Path.Combine(Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location), "tabapp", "CSV", "MOSタブアプリ正誤判定表251121.csv"),
                    Path.Combine(Environment.CurrentDirectory, "tabapp", "CSV", "MOSタブアプリ正誤判定表251121.csv"),
                    @"C:\Users\kouza\source\repos\MOS Word app\tabapp\CSV\MOSタブアプリ正誤判定表251121.csv" // 絶対パス（開発時用）
                };

                foreach (string path in possiblePaths)
                {
                    if (File.Exists(path))
                    {
                        csvPath = path;
                        break;
                    }
                }

                // CSVを読み込んでタスクリストを作成
                TabTasks.Clear();
                if (!string.IsNullOrEmpty(csvPath))
                {
                    try
                    {
                        string[] lines = File.ReadAllLines(csvPath, Encoding.UTF8);
                        for (int i = 1; i < lines.Length; i++) // ヘッダー行をスキップ
                        {
                            if (string.IsNullOrWhiteSpace(lines[i])) continue;
                            string[] parts = lines[i].Split(',');
                            if (parts.Length >= 3)
                            {
                                TabTasks.Add(new TabTaskInfo
                                {
                                    TaskNumber = i,
                                    Question = parts[1].Trim(),
                                    Answer = parts[2].Trim(),
                                    IsPassed = false
                                });
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        ResultMessage = $"CSVファイルの読み込みエラー: {ex.Message}";
                    }
                }
                else
                {
                    // CSVファイルが見つからない場合でも、デフォルトのタスクリストを作成
                    ResultMessage = "警告: CSVファイルが見つかりません。デフォルトのタスクリストを使用します。";
                    
                    // デフォルトのタスクリスト
                    TabTasks.Add(new TabTaskInfo { TaskNumber = 1, Question = "挿入タブを探してください", Answer = "挿入タブを選択", IsPassed = false });
                    TabTasks.Add(new TabTaskInfo { TaskNumber = 2, Question = "デザインタブを探してください", Answer = "デザインタブを選択", IsPassed = false });
                    TabTasks.Add(new TabTaskInfo { TaskNumber = 3, Question = "レイアウトタブを探してください", Answer = "レイアウトタブを選択", IsPassed = false });
                    TabTasks.Add(new TabTaskInfo { TaskNumber = 4, Question = "参考資料タブを探してください", Answer = "参考資料タブを選択", IsPassed = false });
                    TabTasks.Add(new TabTaskInfo { TaskNumber = 5, Question = "校閲タブを探してください", Answer = "校閲タブを選択", IsPassed = false });
                    TabTasks.Add(new TabTaskInfo { TaskNumber = 6, Question = "ホームタブを探してください", Answer = "ホームタブを選択", IsPassed = false });
                }

                // Wordを起動（CSVファイルが見つからなくても起動する）
                WordApp wordApp = null;
                try
                {
                    wordApp = (WordApp)Marshal.GetActiveObject("Word.Application");
                }
                catch
                {
                    wordApp = new WordApp();
                    wordApp.Visible = true;
                }

                // 新しいドキュメントを作成して問題文を表示
                WordDoc doc = wordApp.Documents.Add();
                Range range = doc.Content;
                range.Text = "タブ探し練習\n\n";
                
                foreach (var task in TabTasks)
                {
                    range.InsertAfter($"タスク{task.TaskNumber}: {task.Question}\n");
                }
                
                range.InsertAfter("\n解答操作のタブをクリックしてください。\n");

                // タブ探しウィンドウを表示
                var tabSearchWindow = new TabSearchWindow(this);
                tabSearchWindow.Show();

                if (string.IsNullOrEmpty(csvPath))
                {
                    ResultMessage = "タブ探しモードを開始しました（CSVファイルが見つかりませんでしたが、デフォルトのタスクリストを使用しています）";
                }
                else
                {
                    ResultMessage = "タブ探しモードを開始しました";
                }
            }
            catch (Exception ex)
            {
                ResultMessage = $"エラー: {ex.Message}";
            }
        }

        public event PropertyChangedEventHandler PropertyChanged;

        protected virtual void OnPropertyChanged([System.Runtime.CompilerServices.CallerMemberName] string propertyName = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }

    public class ProjectGroupViewModel
    {
        public int GroupId { get; set; }
        public string GroupName { get; set; }
        public ObservableCollection<ProjectViewModel> Projects { get; set; } = new ObservableCollection<ProjectViewModel>();
    }

    public class ProjectViewModel
    {
        public int GroupId { get; set; }
        public int ProjectId { get; set; }
        public string Name { get; set; }
        public string FilePath { get; set; }
    }

    public class RelayCommand : ICommand
    {
        private readonly Action<object> _execute;
        private readonly Func<object, bool> _canExecute;

        public RelayCommand(Action<object> execute, Func<object, bool> canExecute = null)
        {
            _execute = execute;
            _canExecute = canExecute;
        }

        public bool CanExecute(object parameter)
        {
            return _canExecute?.Invoke(parameter) ?? true;
        }

        public void Execute(object parameter)
        {
            _execute(parameter);
        }

        public event EventHandler CanExecuteChanged
        {
            add { CommandManager.RequerySuggested += value; }
            remove { CommandManager.RequerySuggested -= value; }
        }
    }

    public class TaskResult
    {
        public int TaskNumber { get; set; }
        /// <summary>true=〇 / false=✖ / null=未判定（－）。</summary>
        public bool? IsPassed { get; set; }
        public string TaskName { get; set; }
        /// <summary>×のときの学生向け理由。合格時は空。</summary>
        public string FailReason { get; set; }
        /// <summary>×かつ理由があるとき ScoreResultWindow の「詳細」リンクを出す。</summary>
        public bool HasFailReason => !string.IsNullOrEmpty(FailReason);
    }
}

