using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using Newtonsoft.Json;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Threading;
using System.Windows.Input;
using Libraries;

namespace MOS_PowerPoint_app.Views
{
    /// <summary>
    /// ResultWindow.xaml の相互作用ロジック（PowerPoint用）
    /// </summary>
    public partial class ResultWindow : Window
    {
        private Dictionary<int, bool[]> _projectTaskCompletedStates; // 解答済み状態を保持
        private Dictionary<int, bool[]> _projectTaskFlaggedStates; // 「あとで見直す」フラグ状態
        private Dictionary<int, bool[]> _projectTaskViewedStates; // 閲覧状態（未読問題の追跡用）
        private Dictionary<int, List<bool>> _allProjectScoringResults; // 方式A: 結果表示時に実行した全プロジェクトの採点結果（projectId → タスクごと正否）
        private Dictionary<int, List<bool>> _initialProjectScoringResults; // 初回採点結果の保持
        private HashSet<string> _initialWrongTaskKeys = new HashSet<string>(StringComparer.Ordinal);
        private int _groupId = 1;
        private List<ResultProjectInfo> _allProjects; // すべてのプロジェクトを保持
        private bool _showingWrongOnly = false; // フィルター状態
        private bool _seatChartSubmitStarted;
        private readonly bool _fromScoringLog;
        private readonly bool _isVariantMode;
        private bool _exitCleanupDone;
        private bool _suppressExitCleanup;
        public Action<int, int> OnNavigateToTask { get; set; } // ProjectId, TaskId
        /// <summary>終了時の追加フック（本体の Quit／UI 復帰は PerformExitCleanup）。</summary>
        public Action OnEndRequested { get; set; }

        /// <summary>教材・類題とも解答済み／あとで見直す列を出す。点数・優先バッジは類題のみ。</summary>
        public bool ShowDispositionColumns => true;

        private int ResultVariantSetNo =>
            _isVariantMode ? PowerPointVariantScoring.DefaultVariantSetNo : 0;

        public ResultWindow(Dictionary<int, bool[]> projectTaskCompletedStates = null,
                           Dictionary<int, bool[]> projectTaskFlaggedStates = null, 
                           Dictionary<int, bool[]> projectTaskViewedStates = null, 
                           int groupId = 1,
                           Dictionary<int, List<bool>> allProjectScoringResults = null,
                           bool fromScoringLog = false,
                           bool isVariantMode = false)
        {
            InitializeComponent();
            _projectTaskCompletedStates = projectTaskCompletedStates ?? new Dictionary<int, bool[]>();
            _projectTaskFlaggedStates = projectTaskFlaggedStates ?? new Dictionary<int, bool[]>();
            _projectTaskViewedStates = projectTaskViewedStates ?? new Dictionary<int, bool[]>();
            _allProjectScoringResults = allProjectScoringResults ?? new Dictionary<int, List<bool>>();
            _initialProjectScoringResults = CloneScoringResults(_allProjectScoringResults);
            _groupId = groupId;
            _fromScoringLog = fromScoringLog;
            _isVariantMode = isVariantMode;
            System.Diagnostics.Debug.WriteLine($"[ResultWindow] Constructor called with {_projectTaskFlaggedStates?.Count ?? 0} projects, scoring results: {_allProjectScoringResults?.Count ?? 0}, groupId: {_groupId}, fromLog: {_fromScoringLog}, variant: {_isVariantMode}");
            
            this.Loaded += ResultWindow_Loaded;
            // Alt+F4 等ボタン以外の Close でも終了掃除を走らせ、Main 隠れ＋Mutex 残存を防ぐ
            this.Closing += ResultWindow_Closing;
            this.Closed += (s, args) =>
            {
                foreach (var appBar in System.Windows.Application.Current.Windows.OfType<UiTestAppBarWindow>())
                {
                    appBar.SetFromResultWindow(false);
                    appBar.SetResultWindow(null);
                }
            };
        }

        private void ResultWindow_Closing(object sender, CancelEventArgs e)
        {
            PerformExitCleanup();
        }

        private async void ResultWindow_Loaded(object sender, RoutedEventArgs e)
        {
            // UI更新の機会を与える
            await Task.Delay(50);
            
            // 非同期でデータを読み込む
            await LoadResultsAsync();
        }

        private async Task LoadResultsAsync()
        {
            try
            {
                System.Diagnostics.Debug.WriteLine($"[ResultWindow] LoadResultsAsync called");
                
                ProjectData projectData = await Task.Run(LoadProblemData);

                if (projectData == null || projectData.Projects == null)
                {
                    System.Diagnostics.Debug.WriteLine($"[ResultWindow] Project data is null");
                    int fallbackTotal = _isVariantMode ? PracticeScoreClient.RequiredResultCount : 63;
                    await Dispatcher.InvokeAsync(() =>
                    {
                        WrongCountTextBlock.Text = "0";
                        TotalCountTextBlock.Text = $"/ {fallbackTotal}";
                        CorrectCountTextBlock.Text = $"{fallbackTotal}";
                        CorrectTotalCountTextBlock.Text = $"/ {fallbackTotal}";
                        AccuracyTextBlock.Text = "初回 100.0% / 修正後 100.0%";
                        UpdateTotalScoreDisplay();
                    });
                    await StartSeatChartSubmitAsync(0);
                    await LoadProjectDataAsync();
                    return;
                }

                int latestWrong = UpdateSummary(projectData);
                await StartSeatChartSubmitAsync(latestWrong);

                // 結果を表示（非同期で読み込む）
                await LoadProjectDataAsync();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[ResultWindow] Error loading results: {ex.Message}\n{ex.StackTrace}");
                await Dispatcher.InvokeAsync(() =>
                {
                    MessageBox.Show($"結果の読み込み中にエラーが発生しました: {ex.Message}", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                });
            }
        }

        private async Task LoadProjectDataAsync()
        {
            try
            {
                // UIスレッドで読み込み中の表示
                await Dispatcher.InvokeAsync(() =>
                {
                    ProjectsItemsControl.ItemsSource = null;
                });
                
                ProjectData projectData = await Task.Run(LoadProblemData);
                
                // UIスレッドでデータを処理して表示
                if (projectData == null)
                {
                    await Dispatcher.InvokeAsync(() =>
                    {
                        ProjectsItemsControl.ItemsSource = new List<ResultProjectInfo>();
                    });
                    return;
                }
                
                // データ処理をバックグラウンドで実行（Brushes以外）
                var resultProjects = await Task.Run(() =>
                {
                    return ProcessProjectDataRaw(projectData);
                });
                
                // UIスレッドでBrushesを設定して表示
                await Dispatcher.InvokeAsync(() =>
                {
                    // Brushesを設定
                    foreach (var project in resultProjects)
                    {
                        foreach (var task in project.Tasks)
                        {
                            if (task.ResultMark == "〇")
                            {
                                task.ResultColor = Brushes.Green; // 〇は緑色に設定
                            }
                            else if (task.ResultMark == "✖")
                            {
                                task.ResultColor = Brushes.Red;
                            }
                            else if (task.ResultMark == "時間切れ")
                            {
                                task.ResultColor = new SolidColorBrush(Color.FromRgb(0xB4, 0x53, 0x09)); // オレンジ系
                            }
                            else
                            {
                                task.ResultColor = Brushes.Transparent; // 空欄の場合は透明
                            }

                            ApplyPriorityBadgeColors(task);
                        }
                    }
                    
                    ProjectsItemsControl.ItemsSource = resultProjects;
                    _allProjects = resultProjects; // すべてのプロジェクトを保存
                }, System.Windows.Threading.DispatcherPriority.Normal);
                
                // UI更新の機会を与える
                await Task.Delay(50);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[ResultWindow] Error loading project data: {ex.Message}\n{ex.StackTrace}");
                await Dispatcher.InvokeAsync(() =>
                {
                    MessageBox.Show($"問題文の読み込み中にエラーが発生しました: {ex.Message}", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                });
            }
        }

        /// <summary>
        /// 通し順（1-1, 1-2, … 10-8）で最初に未閲覧のタスクの (ProjectId, TaskId) を返す。いなければ (0, 0)。
        /// </summary>
        private void GetFirstUnviewedTask(ProjectData projectData, out int firstProjectId, out int firstTaskId)
        {
            firstProjectId = 0;
            firstTaskId = 0;
            if (projectData?.Projects == null) return;
            foreach (var project in projectData.Projects.OrderBy(p => p.ProjectId))
            {
                if (!IsIncludedProject(project.ProjectId)) continue;
                if (project.Tasks == null) continue;
                bool[] viewedStates = _projectTaskViewedStates.ContainsKey(project.ProjectId)
                    ? _projectTaskViewedStates[project.ProjectId]
                    : new bool[0];
                foreach (var task in project.Tasks.OrderBy(t => t.TaskId))
                {
                    int arrayIndex = task.TaskId - 1;
                    bool isUnread = arrayIndex >= viewedStates.Length || (arrayIndex >= 0 && !viewedStates[arrayIndex]);
                    if (isUnread)
                    {
                        firstProjectId = project.ProjectId;
                        firstTaskId = task.TaskId;
                        return;
                    }
                }
            }
        }

        // バックグラウンドで実行するバージョン（Brushesを使わない）
        private List<ResultProjectInfo> ProcessProjectDataRaw(ProjectData projectData)
        {
            var resultProjects = new List<ResultProjectInfo>();
            GetFirstUnviewedTask(projectData, out int firstProjectId, out int firstTaskId);

            try
            {
                if (projectData?.Projects != null)
                {
                    foreach (var project in projectData.Projects.OrderBy(p => p.ProjectId))
                    {
                        if (!IsIncludedProject(project.ProjectId))
                            continue;

                        // 各状態を取得
                        bool[] completedStates = _projectTaskCompletedStates.ContainsKey(project.ProjectId) 
                            ? _projectTaskCompletedStates[project.ProjectId] 
                            : new bool[0];
                        bool[] flaggedStates = _projectTaskFlaggedStates.ContainsKey(project.ProjectId) 
                            ? _projectTaskFlaggedStates[project.ProjectId] 
                            : new bool[0];
                        bool[] viewedStates = _projectTaskViewedStates.ContainsKey(project.ProjectId) 
                            ? _projectTaskViewedStates[project.ProjectId] 
                            : new bool[0];
                        
                        var resultProject = new ResultProjectInfo
                        {
                            ProjectTitle = $"プロジェクト {project.ProjectId}",
                            Tasks = project.Tasks?.Select((task, index) =>
                            {
                                // タスクIDは1始まり、配列は0始まりなので -1
                                int arrayIndex = task.TaskId - 1;
                                
                                bool isCompleted = arrayIndex >= 0 && arrayIndex < completedStates.Length && completedStates[arrayIndex];
                                bool isFlagged = arrayIndex >= 0 && arrayIndex < flaggedStates.Length && flaggedStates[arrayIndex];
                                bool isUnread = arrayIndex >= viewedStates.Length || (arrayIndex >= 0 && !viewedStates[arrayIndex]);
                                
                                string resultMark;
                                // 方式A: 全プロジェクト採点結果がある場合はそれを優先（あとで見直すは従来どおり✖）
                                bool? scoringPassed = null;
                                if (_allProjectScoringResults != null && _allProjectScoringResults.ContainsKey(project.ProjectId))
                                {
                                    var scoreList = _allProjectScoringResults[project.ProjectId];
                                    if (arrayIndex >= 0 && arrayIndex < scoreList.Count)
                                        scoringPassed = scoreList[arrayIndex];
                                }
                                if (_fromScoringLog)
                                {
                                    resultMark = scoringPassed.HasValue ? (scoringPassed.Value ? "〇" : "✖") : "";
                                }
                                else if (scoringPassed.HasValue)
                                {
                                    resultMark = isFlagged ? "✖" : (scoringPassed.Value ? "〇" : "✖");
                                }
                                else if (isUnread)
                                {
                                    // 未閲覧: 最初の未閲覧のみ「時間切れ」、以降は空白
                                    resultMark = (project.ProjectId == firstProjectId && task.TaskId == firstTaskId) ? "時間切れ" : "";
                                }
                                else
                                {
                                    // 閲覧済み: フラグありなら✖、完了かつフラグなしなら〇
                                    resultMark = (isCompleted && !isFlagged) ? "〇" : "✖";
                                }
                                
                                return new ResultTaskInfo
                                {
                                    TaskTitle = $"タスク {task.TaskId}",
                                    Description = RemoveQuotes(task.Description),
                                    ProjectId = project.ProjectId,
                                    TaskId = task.TaskId,
                                    ResultMark = resultMark,
                                    ResultColor = null, // 後でUIスレッドで設定
                                    FailReason = ResolveDisplayedFailReason(project.ProjectId, task.TaskId, resultMark),
                                    IsInitiallyWrong = _initialWrongTaskKeys.Contains(GetTaskKey(project.ProjectId, task.TaskId)),
                                    ShowDispositionColumns = ShowDispositionColumns,
                                    IsCompleted = isCompleted,
                                    IsFlagged = isFlagged,
                                    IsCompletedAndWrong = isCompleted && resultMark == "✖",
                                    PriorityBadgeText = PriorityBadgeFor(project.ProjectId, task.TaskId)
                                };
                            }).ToList() ?? new List<ResultTaskInfo>()
                        };
                        
                        resultProjects.Add(resultProject);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[ResultWindow] Error in ProcessProjectDataRaw: {ex.Message}\n{ex.StackTrace}");
            }
            
            return resultProjects;
        }

        private string RemoveQuotes(string text)
        {
            if (string.IsNullOrEmpty(text))
                return text;
            
            // 先頭と末尾の引用符を削除
            text = text.Trim();
            if ((text.StartsWith("\"") && text.EndsWith("\"")) ||
                (text.StartsWith("'") && text.EndsWith("'")))
            {
                text = text.Substring(1, text.Length - 2);
            }
            return text;
        }

        private void EndButton_Click(object sender, RoutedEventArgs e)
        {
            System.Diagnostics.Debug.WriteLine("[ResultWindow] EndButton_Click called");
            // 実体の掃除は Closing → PerformExitCleanup（二重実行はそこで抑止）
            this.Close();
        }

        private void CloseButton_Click(object sender, RoutedEventArgs e)
        {
            System.Diagnostics.Debug.WriteLine("[ResultWindow] CloseButton_Click called");
            // ✕ も Closing 経由で終了掃除（PP / AppBar 片付けてメインへ）
            this.Close();
        }

        private static void RestoreProjectSelectionAsMainWindow(MOS_PowerPoint_app.MainWindow mainWindow)
        {
            if (mainWindow == null)
                return;
            (mainWindow.DataContext as MOS_PowerPoint_app.MainViewModel)?.EnableProjectSelection();
            Application.Current.MainWindow = mainWindow;
            mainWindow.Show();
            mainWindow.Activate();
        }

        /// <summary>
        /// 新規オープン前に結果だけ閉じる（PowerPoint Quit / AppBar Close / CurrentProject クリアはしない）。
        /// </summary>
        public void DismissWithoutExitCleanup()
        {
            _suppressExitCleanup = true;
            _exitCleanupDone = true;
            try { Close(); }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[ResultWindow] DismissWithoutExitCleanup: " + ex.Message);
            }
        }

        /// <summary>
        /// Excel CloseLeftoverExamWindows 相当。AppBar は Quit 抑制付きで Close する。
        /// </summary>
        private void CloseLeftoverExamWindowsSuppressQuit()
        {
            try
            {
                foreach (var appBar in Application.Current.Windows.OfType<UiTestAppBarWindow>().ToList())
                {
                    try { appBar.CloseReplacingWithNewAppBar(); }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine(
                            "[ResultWindow] Close UiTestAppBar: " + ex.Message);
                    }
                }

                foreach (var review in Application.Current.Windows.OfType<ReviewPageWindow>().ToList())
                {
                    try { review.Close(); }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine(
                            "[ResultWindow] Close Review: " + ex.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[ResultWindow] CloseLeftoverExamWindowsSuppressQuit: " + ex.Message);
            }
        }

        /// <summary>
        /// 結果終了時の掃除（一度だけ）。ScoreAll 済みなら追加 Quit せず、Excel/Word 同様に UI だけ戻す。
        /// </summary>
        private void PerformExitCleanup()
        {
            if (_exitCleanupDone)
                return;
            _exitCleanupDone = true;

            if (_suppressExitCleanup)
            {
                PowerPointLifecycleDiag.Log("ResultWindow.PerformExitCleanup", "suppressed");
                return;
            }

            try
            {
                if (PowerPointApplicationManager.CurrentExamPid > 0)
                    PowerPointApplicationManager.BeginShutdownPowerPointForEndExam("ResultExit");
                else
                    PowerPointLifecycleDiag.Log("ResultWindow.PerformExitCleanup", "skip-Quit (no exam pid)");
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[ResultWindow] ClosePowerPoint on exit: " + ex.Message);
            }

            try
            {
                var handler = OnEndRequested;
                OnEndRequested = null;
                handler?.Invoke();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[ResultWindow] OnEndRequested: " + ex.Message);
            }

            try
            {
                var mainWindow = Application.Current.Windows.OfType<MOS_PowerPoint_app.MainWindow>().FirstOrDefault();
                if (mainWindow == null)
                    mainWindow = new MOS_PowerPoint_app.MainWindow();

                if (mainWindow.DataContext is MOS_PowerPoint_app.MainViewModel viewModel)
                    viewModel.ClearExamSessionForResultExit();

                RestoreProjectSelectionAsMainWindow(mainWindow);
                CloseLeftoverExamWindowsSuppressQuit();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[ResultWindow] PerformExitCleanup UI: " + ex.Message);
            }
        }

        private void Header_MouseDown(object sender, MouseButtonEventArgs e)
        {
            if (e.ChangedButton == MouseButton.Left)
            {
                this.DragMove();
            }
        }

        private void ShowWrongOnlyButton_Click(object sender, RoutedEventArgs e)
        {
            _showingWrongOnly = !_showingWrongOnly;
            
            if (_showingWrongOnly)
            {
                // ✖の問題のみ表示
                var wrongOnlyProjects = FilterWrongTasks(_allProjects);
                ProjectsItemsControl.ItemsSource = wrongOnlyProjects;
                ShowWrongOnlyButton.Content = "全て表示";
                ShowWrongOnlyButton.Background = new SolidColorBrush(Color.FromRgb(30, 64, 175)); // #1E40AF
            }
            else
            {
                // 全て表示
                ProjectsItemsControl.ItemsSource = _allProjects;
                ShowWrongOnlyButton.Content = "✖の問題のみ表示";
                ShowWrongOnlyButton.Background = new SolidColorBrush(Color.FromRgb(220, 38, 38)); // #DC2626
            }
        }

        private List<ResultProjectInfo> FilterWrongTasks(List<ResultProjectInfo> projects)
        {
            if (projects == null) return new List<ResultProjectInfo>();
            
            var filteredProjects = new List<ResultProjectInfo>();
            
            foreach (var project in projects)
            {
                var wrongTasks = project.Tasks?.Where(t => t.ResultMark == "✖" || t.ResultMark == "時間切れ").ToList();
                
                // ✖のタスクがある場合のみプロジェクトを追加
                if (wrongTasks != null && wrongTasks.Count > 0)
                {
                    filteredProjects.Add(new ResultProjectInfo
                    {
                        ProjectTitle = project.ProjectTitle,
                        Tasks = wrongTasks
                    });
                }
            }
            
            return filteredProjects;
        }

        private string ResolveDisplayedFailReason(int projectId, int taskId, string resultMark)
        {
            if (resultMark != "✖")
                return "";
            if (_fromScoringLog)
                return "";
            // 詳細理由は教材のみ表示（類題は未整備のため出さない）
            if (_isVariantMode)
                return "";
            string reason = ScoreResultStore.GetFailReason(_groupId, projectId, taskId, ResultVariantSetNo);
            if (!string.IsNullOrEmpty(reason))
                return reason;
            return ScoreResultStore.GetInitialFailReason(_groupId, projectId, taskId, ResultVariantSetNo);
        }

        private void FailReason_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            e.Handled = true;
            if (sender is FrameworkElement element
                && element.DataContext is ResultTaskInfo taskInfo
                && taskInfo.HasFailReason)
            {
                ScoreReasonWindow.Show(this, taskInfo.TaskId, taskInfo.FailReason);
            }
        }

        private static bool IsFailReasonClick(RoutedEventArgs e)
        {
            DependencyObject current = e.OriginalSource as DependencyObject;
            while (current != null)
            {
                if (current is FrameworkElement element && Equals(element.Tag, "FailReason"))
                    return true;
                current = VisualTreeHelper.GetParent(current);
            }
            return false;
        }

        private async void TaskRow_MouseDown(object sender, MouseButtonEventArgs e)
        {
            if (IsFailReasonClick(e))
                return;

            if (sender is FrameworkElement element && element.DataContext is ResultTaskInfo taskInfo)
            {
                System.Diagnostics.Debug.WriteLine($"[ResultWindow] Task clicked: ProjectId={taskInfo.ProjectId}, TaskId={taskInfo.TaskId}");
                
                if (OnNavigateToTask != null && taskInfo.ProjectId > 0 && taskInfo.TaskId > 0)
                {
                    try
                    {
                        // AppBarWindowに結果画面からの遷移フラグと参照をセット
                        var appBarWindow = System.Windows.Application.Current.Windows.OfType<UiTestAppBarWindow>().FirstOrDefault();
                        if (appBarWindow != null)
                        {
                            appBarWindow.SetFromResultWindow(true);
                            appBarWindow.SetResultWindow(this);
                            appBarWindow.SetInitialWrongTaskKeys(_initialWrongTaskKeys);
                            appBarWindow.TryPrepareRetryAttemptFromResult(taskInfo.ProjectId, taskInfo.TaskId);
                        }

                        // UI更新の機会を与える
                        await Task.Delay(50);
                        
                        OnNavigateToTask(taskInfo.ProjectId, taskInfo.TaskId);
                        
                        // 結果画面を非表示にする（閉じずに保持）
                        this.Hide();
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine($"[ResultWindow] Error navigating to task: {ex.Message}");
                        MessageBox.Show($"エラーが発生しました: {ex.Message}", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                    }
                }
            }
        }

        public void ApplyRetryScoreResult(int projectId, int taskId, bool? passed, bool isError)
        {
            if (isError || !passed.HasValue)
                return;

            if (!_allProjectScoringResults.ContainsKey(projectId))
                _allProjectScoringResults[projectId] = new List<bool>();
            var scoreList = _allProjectScoringResults[projectId];
            int index = taskId - 1;
            while (scoreList.Count <= index)
                scoreList.Add(false);
            scoreList[index] = passed.Value;

            if (_isVariantMode)
            {
                Libraries.ScoreResultStore.RecordResult(
                    _groupId, projectId, taskId, passed.Value, null, ResultVariantSetNo);
            }

            _ = Dispatcher.InvokeAsync(async () =>
            {
                try
                {
                    ProjectData projectData = await LoadProjectDataModelAsync();
                    if (projectData != null)
                    {
                        // 座席表は採点ログ追加時の初回送信のみ。復習後の再採点では送らない
                        UpdateSummary(projectData);
                        await LoadProjectDataAsync();
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"[ResultWindow] ApplyRetryScoreResult error: {ex.Message}");
                }
            });
        }

        private async Task<ProjectData> LoadProjectDataModelAsync()
        {
            return await Task.Run(LoadProblemData);
        }

        private ProjectData LoadProblemData()
        {
            if (_isVariantMode)
            {
                var data = new ProjectData { Projects = new List<ProjectInfo>() };
                foreach (int projectId in VariantProblemWorkbook.GetProjectIds())
                {
                    data.Projects.Add(new ProjectInfo
                    {
                        ProjectId = projectId,
                        Tasks = VariantProblemWorkbook.GetTasks(projectId)
                            .Select(t => new TaskInfo
                            {
                                TaskId = t.TaskId,
                                Description = t.Description
                            })
                            .ToList()
                    });
                }
                return data;
            }

            string jsonPath = PowerPointDataPathHelper.ResolveJsonPath(
                "MOS模擬アプリ問題文一覧_PowerPoint.json");
            System.Diagnostics.Debug.WriteLine($"[ResultWindow] Loading from: {jsonPath}");
            if (!File.Exists(jsonPath))
            {
                System.Diagnostics.Debug.WriteLine($"[ResultWindow] JSON file not found: {jsonPath}");
                return null;
            }

            string jsonContent = File.ReadAllText(jsonPath, System.Text.Encoding.UTF8);
            return JsonConvert.DeserializeObject<ProjectData>(jsonContent);
        }

        private int UpdateSummary(ProjectData projectData)
        {
            int totalTasks = projectData.Projects
                .Where(p => IsIncludedProject(p.ProjectId))
                .Sum(p => p.Tasks?.Count ?? 0);
            int initialWrong = CalculateWrongCount(projectData, _initialProjectScoringResults, true);
            int latestWrong = CalculateWrongCount(projectData, _allProjectScoringResults, false);
            CaptureInitialWrongTasks(projectData);

            int latestCorrect = totalTasks - latestWrong;
            double initialAccuracy = totalTasks > 0 ? (double)(totalTasks - initialWrong) / totalTasks * 100.0 : 0.0;
            double latestAccuracy = totalTasks > 0 ? (double)latestCorrect / totalTasks * 100.0 : 0.0;

            Dispatcher.Invoke(() =>
            {
                WrongCountTextBlock.Text = $"{latestWrong}";
                TotalCountTextBlock.Text = $"/ {totalTasks}";
                CorrectCountTextBlock.Text = $"{latestCorrect}";
                CorrectTotalCountTextBlock.Text = $"/ {totalTasks}";
                AccuracyTextBlock.Text = $"初回 {initialAccuracy:F1}% / 修正後 {latestAccuracy:F1}%";
                UpdateTotalScoreDisplay();
            });
            return latestWrong;
        }

        private void UpdateTotalScoreDisplay()
        {
            if (TotalScorePanel == null || TotalScoreTextBlock == null)
            {
                UpdateDispositionSummaryDisplay();
                return;
            }

            if (PassingRangeBadge != null)
                PassingRangeBadge.Visibility = Visibility.Collapsed;

            if (!_isVariantMode)
            {
                TotalScorePanel.Visibility = Visibility.Collapsed;
                if (LostPointsTextBlock != null)
                    LostPointsTextBlock.Visibility = Visibility.Collapsed;
                UpdateDispositionSummaryDisplay();
                return;
            }

            TotalScorePanel.Visibility = Visibility.Visible;
            bool showPracticeTotal = PowerPointVariantExam.HasAllProjects(_allProjectScoringResults);
            if (TotalScoreLabel != null)
                TotalScoreLabel.Visibility = showPracticeTotal ? Visibility.Visible : Visibility.Collapsed;
            TotalScoreTextBlock.Visibility = showPracticeTotal ? Visibility.Visible : Visibility.Collapsed;

            if (showPracticeTotal)
            {
                if (PracticeScoreClient.TryCompute(
                        PowerPointVariantExam.FlattenResults(_allProjectScoringResults),
                        out int total,
                        out string error))
                {
                    TotalScoreTextBlock.Text = $"{total}点/1000点";
                    if (PassingRangeBadge != null && total >= PracticeScoreClient.PassingScoreThreshold)
                        PassingRangeBadge.Visibility = Visibility.Visible;
                }
                else
                {
                    TotalScoreTextBlock.Text = error ?? "総合点を表示できません。";
                }
            }
            else
            {
                TotalScoreTextBlock.Text = string.Empty;
            }

            UpdateLostPointsDisplay();
            UpdateDispositionSummaryDisplay();
        }

        private void UpdateLostPointsDisplay()
        {
            if (LostPointsTextBlock == null)
                return;

            if (!PowerPointTaskReviewState.ShowLostPoints(_isVariantMode))
            {
                LostPointsTextBlock.Visibility = Visibility.Collapsed;
                return;
            }

            int completedWrongCount = PowerPointTaskReviewState.CountCompletedWrong(
                _allProjectScoringResults,
                _projectTaskCompletedStates);
            string message = PowerPointTaskReviewState.FormatLostPointsMessage(completedWrongCount);
            if (string.IsNullOrEmpty(message))
            {
                LostPointsTextBlock.Visibility = Visibility.Collapsed;
                return;
            }

            LostPointsTextBlock.Text = message;
            LostPointsTextBlock.Visibility = Visibility.Visible;
        }

        private void UpdateDispositionSummaryDisplay()
        {
            PowerPointTaskReviewState.CountDispositions(
                _allProjectScoringResults,
                _projectTaskCompletedStates,
                _projectTaskFlaggedStates,
                out int completedCount,
                out int completedWrongCount,
                out int reviewLaterCount,
                out int reviewLaterWrongCount);

            if (DispositionSummaryVariantTextBlock != null)
            {
                ApplyDispositionSummaryInlines(
                    DispositionSummaryVariantTextBlock,
                    completedCount,
                    completedWrongCount,
                    reviewLaterCount,
                    reviewLaterWrongCount,
                    fontSize: 16,
                    stackLines: false);
                DispositionSummaryVariantTextBlock.Visibility =
                    _isVariantMode ? Visibility.Visible : Visibility.Collapsed;
            }
            if (DispositionSummaryTextbookTextBlock != null)
            {
                ApplyDispositionSummaryInlines(
                    DispositionSummaryTextbookTextBlock,
                    completedCount,
                    completedWrongCount,
                    reviewLaterCount,
                    reviewLaterWrongCount,
                    fontSize: 18,
                    stackLines: true);
                DispositionSummaryTextbookTextBlock.Visibility =
                    _isVariantMode ? Visibility.Collapsed : Visibility.Visible;
            }
        }

        /// <summary>
        /// 解答済み括弧＝損と同系赤、あとで見直す括弧＝橙。本体はグレー。
        /// </summary>
        private static void ApplyDispositionSummaryInlines(
            TextBlock target,
            int completedCount,
            int completedWrongCount,
            int reviewLaterCount,
            int reviewLaterWrongCount,
            double fontSize,
            bool stackLines)
        {
            if (target == null)
                return;

            var gray = new SolidColorBrush(Color.FromRgb(0x37, 0x41, 0x55));
            var red = new SolidColorBrush(Color.FromRgb(0xB9, 0x1C, 0x1C));
            var amber = new SolidColorBrush(Color.FromRgb(0xD9, 0x77, 0x06));

            target.FontSize = fontSize;
            target.Inlines.Clear();
            target.Inlines.Add(new Run($"解答済み：{completedCount}問") { Foreground = gray });
            target.Inlines.Add(new Run($"（うち間違えた問題：{completedWrongCount}問）") { Foreground = red });
            if (stackLines)
                target.Inlines.Add(new LineBreak());
            else
                target.Inlines.Add(new Run("　") { Foreground = gray });
            target.Inlines.Add(new Run($"あとで見直す：{reviewLaterCount}問") { Foreground = gray });
            target.Inlines.Add(new Run($"（うち間違えた問題：{reviewLaterWrongCount}問）") { Foreground = amber });
        }

        private string PriorityBadgeFor(int projectId, int taskId)
        {
            if (!_isVariantMode)
                return string.Empty;
            return PowerPointVariantPriorityLookup.GetBadgeText(ResultVariantSetNo, projectId, taskId);
        }

        private static void ApplyPriorityBadgeColors(ResultTaskInfo task)
        {
            if (task == null || !task.HasPriorityBadge)
                return;

            if (task.PriorityBadgeText == "優先")
            {
                task.PriorityBadgeBackground = new SolidColorBrush(Color.FromRgb(0x1E, 0x40, 0xAF));
                task.PriorityBadgeForeground = Brushes.White;
                return;
            }

            if (task.PriorityBadgeText == "次点")
            {
                task.PriorityBadgeBackground = new SolidColorBrush(Color.FromRgb(0xD9, 0x77, 0x06));
                task.PriorityBadgeForeground = Brushes.White;
            }
        }

        private async Task StartSeatChartSubmitAsync(int wrongTasks)
        {
            if (_fromScoringLog || _seatChartSubmitStarted) return;
            _seatChartSubmitStarted = true;
            try
            {
                int? carelessCount = null;
                if (!_isVariantMode)
                {
                    carelessCount = PowerPointTaskReviewState.CountCompletedWrong(
                        _allProjectScoringResults,
                        _projectTaskCompletedStates);
                }
                await MosPracticeClient.ResultSubmitBinder.BindAsync(
                    SeatChartSubmitStatusText,
                    SeatChartQrImage,
                    wrongTasks,
                    "PowerPoint",
                    _isVariantMode,
                    TryResolvePracticeTotalScore(),
                    carelessCount);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[ResultWindow] seat chart submit: " + ex.Message);
            }
        }

        /// <summary>全プロジェクト採点時のみ総合点を返す（画面表示と同じ条件）。</summary>
        private int? TryResolvePracticeTotalScore()
        {
            if (!_isVariantMode)
                return null;
            if (!PowerPointVariantExam.HasAllProjects(_allProjectScoringResults))
                return null;
            if (!PracticeScoreClient.TryCompute(
                    PowerPointVariantExam.FlattenResults(_allProjectScoringResults),
                    out int total,
                    out _))
                return null;
            return total;
        }

        private int CalculateWrongCount(ProjectData projectData, Dictionary<int, List<bool>> scoringResults, bool collectInitialWrong)
        {
            int totalWrongTasks = 0;
            bool useScoringResults = scoringResults != null && scoringResults.Count > 0;
            foreach (var project in projectData.Projects.OrderBy(p => p.ProjectId))
            {
                if (!IsIncludedProject(project.ProjectId)) continue;
                if (project.Tasks == null) continue;
                bool[] completedStates = _projectTaskCompletedStates.ContainsKey(project.ProjectId) ? _projectTaskCompletedStates[project.ProjectId] : new bool[0];
                bool[] flaggedStates = _projectTaskFlaggedStates.ContainsKey(project.ProjectId) ? _projectTaskFlaggedStates[project.ProjectId] : new bool[0];
                bool[] viewedStates = _projectTaskViewedStates.ContainsKey(project.ProjectId) ? _projectTaskViewedStates[project.ProjectId] : new bool[0];
                List<bool> scoreList = useScoringResults && scoringResults.ContainsKey(project.ProjectId) ? scoringResults[project.ProjectId] : null;
                foreach (var task in project.Tasks)
                {
                    int arrayIndex = task.TaskId - 1;
                    bool isCompleted = arrayIndex >= 0 && arrayIndex < completedStates.Length && completedStates[arrayIndex];
                    bool isFlagged = arrayIndex >= 0 && arrayIndex < flaggedStates.Length && flaggedStates[arrayIndex];
                    bool isUnread = arrayIndex >= viewedStates.Length || (arrayIndex >= 0 && !viewedStates[arrayIndex]);
                    bool isWrong;
                    if (scoreList != null && arrayIndex >= 0 && arrayIndex < scoreList.Count)
                    {
                        // 採点ログ表示は ○/✖ のみ（フラグは見ない）。通常結果はフラグも✖扱い。
                        isWrong = _fromScoringLog
                            ? !scoreList[arrayIndex]
                            : (isFlagged || !scoreList[arrayIndex]);
                    }
                    else
                        isWrong = isFlagged || isUnread || !isCompleted;

                    if (isWrong)
                    {
                        totalWrongTasks++;
                        if (collectInitialWrong)
                            _initialWrongTaskKeys.Add(GetTaskKey(project.ProjectId, task.TaskId));
                    }
                }
            }
            return totalWrongTasks;
        }

        private void CaptureInitialWrongTasks(ProjectData projectData)
        {
            if (_initialWrongTaskKeys.Count > 0) return;
            CalculateWrongCount(projectData, _initialProjectScoringResults, true);
        }

        private static Dictionary<int, List<bool>> CloneScoringResults(Dictionary<int, List<bool>> source)
        {
            var clone = new Dictionary<int, List<bool>>();
            if (source == null) return clone;
            foreach (var kvp in source)
                clone[kvp.Key] = kvp.Value != null ? new List<bool>(kvp.Value) : new List<bool>();
            return clone;
        }

        private static string GetTaskKey(int projectId, int taskId)
        {
            return $"{projectId}-{taskId}";
        }

        private bool IsIncludedProject(int projectId)
        {
            if (_allProjectScoringResults == null || _allProjectScoringResults.Count == 0)
                return true;
            return _allProjectScoringResults.ContainsKey(projectId);
        }
    }

    public class ResultProjectInfo
    {
        public string ProjectTitle { get; set; }
        public List<ResultTaskInfo> Tasks { get; set; }
    }

    public class ResultTaskInfo
    {
        public string TaskTitle { get; set; }
        public string Description { get; set; }
        public int ProjectId { get; set; }
        public int TaskId { get; set; }
        public string ResultMark { get; set; }
        public Brush ResultColor { get; set; }
        public string FailReason { get; set; }
        /// <summary>×かつ理由があるとき「詳細」リンクを出す（教材のみ ResolveDisplayedFailReason で埋める）。</summary>
        public bool HasFailReason => !string.IsNullOrEmpty(FailReason);
        public bool IsInitiallyWrong { get; set; }
        public bool ShowDispositionColumns { get; set; }
        public bool IsCompleted { get; set; }
        public bool IsFlagged { get; set; }
        public bool IsCompletedAndWrong { get; set; }
        public string PriorityBadgeText { get; set; }
        public bool HasPriorityBadge => !string.IsNullOrEmpty(PriorityBadgeText);
        public Brush PriorityBadgeBackground { get; set; }
        public Brush PriorityBadgeForeground { get; set; }
    }
}
