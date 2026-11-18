using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using System.Windows.Media;
using Newtonsoft.Json;
using System.IO;
using System.Text;
using System.Threading.Tasks;
using System.Runtime.InteropServices;
using System.Diagnostics;
using System.Threading;
using WordApp = Microsoft.Office.Interop.Word.Application;
using WordDoc = Microsoft.Office.Interop.Word.Document;
using Libraries;

namespace MOS_Word_app.Views
{
    /// <summary>
    /// ReviewPageWindow.xaml の相互作用ロジック（Wordアプリ用）
    /// </summary>
    public partial class ReviewPageWindow : System.Windows.Window
    {
        public ICommand NavigateToTaskCommand { get; private set; }
        public Action<int, int> OnNavigateToTask { get; set; } // ProjectId, TaskId
        private DispatcherTimer _timer;
        private TimeSpan _remainingTime;
        
        private Dictionary<int, bool[]> _projectTaskCompletedStates;
        private Dictionary<int, bool[]> _projectTaskFlaggedStates;
        private Dictionary<int, bool[]> _projectTaskViewedStates;
        private AppBarWindow _appBarWindow;
        private int _groupId = 1;
        private bool _isWindowClosed;
        private bool _isScoring;
        
        private readonly bool _isVariantMode;

        public ReviewPageWindow(TimeSpan remainingTime, Dictionary<int, bool[]> completedStates, Dictionary<int, bool[]> flaggedStates, Dictionary<int, bool[]> viewedStates = null, AppBarWindow appBarWindow = null, int groupId = 1, bool isVariantMode = false)
        {
            System.Diagnostics.Debug.WriteLine($"ReviewPageWindow constructor called with remainingTime: {remainingTime}");
            
            InitializeComponent();
            this.Closed += (s, args) => { _isWindowClosed = true; };
            _remainingTime = remainingTime;
            _projectTaskCompletedStates = completedStates;
            _projectTaskFlaggedStates = flaggedStates;
            _projectTaskViewedStates = viewedStates ?? new Dictionary<int, bool[]>();
            _appBarWindow = appBarWindow;
            _groupId = groupId;
            _isVariantMode = isVariantMode;
            NavigateToTaskCommand = new RelayCommand<ReviewTaskInfo>(NavigateToTask);
            LoadAllProjects();
            InitializeTimer();
            
            System.Diagnostics.Debug.WriteLine("ReviewPageWindow initialization completed");
        }
        
        private void InitializeTimer()
        {
            UpdateTimerDisplay();
            
            _timer = new DispatcherTimer();
            _timer.Interval = TimeSpan.FromSeconds(1);
            _timer.Tick += Timer_Tick;
            // 「タイマーを使用」にチェックが入っているときだけカウントダウン開始
            if (!MOS_Word_app.MainWindow.IsTimerDisabled)
                _timer.Start();
        }
        
        private void Timer_Tick(object sender, EventArgs e)
        {
            if (MOS_Word_app.MainWindow.IsTimerDisabled) return;
            if (_remainingTime.TotalSeconds > 0)
            {
                _remainingTime = _remainingTime.Subtract(TimeSpan.FromSeconds(1));
                UpdateTimerDisplay();
            }
            else
            {
                _timer.Stop();
                UpdateTimerDisplay();
            }
        }
        
        private void UpdateTimerDisplay()
        {
            var timerTextBlock = FindName("TimerTextBlock") as System.Windows.Controls.TextBlock;
            if (timerTextBlock != null)
            {
                timerTextBlock.Text = _remainingTime.ToString(@"hh\:mm\:ss");
            }
        }
        
        private void LoadAllProjects()
        {
            try
            {
                if (_isVariantMode)
                {
                    var reviewProjects = VariantProblemWorkbook.GetProjectIds()
                        .Select(projectId => new ReviewProjectInfo
                        {
                            ProjectTitle = $"プロジェクト {projectId}",
                            Tasks = VariantProblemWorkbook.GetTasks(projectId)
                                .Select(task => new ReviewTaskInfo
                                {
                                    TaskTitle = $"タスク {task.TaskId}",
                                    Description = task.Description,
                                    ProjectId = projectId,
                                    TaskId = task.TaskId
                                })
                                .ToList()
                        })
                        .ToList();
                    ProjectsItemsControl.ItemsSource = reviewProjects;
                    this.Dispatcher.BeginInvoke(new Action(UpdateTaskStates), DispatcherPriority.Loaded);
                    return;
                }

                // レビュー画面の問題文は Word 用 JSON（PowerPoint と独立）
                string jsonPath = WordDataPathHelper.FindProblemJson("MOS模擬アプリ問題文一覧_Word.json");
                
                if (!File.Exists(jsonPath))
                {
                    System.Diagnostics.Debug.WriteLine($"[ReviewPageWindow] 正誤判定表JSONが見つかりません。BaseDirectory={AppDomain.CurrentDomain.BaseDirectory}");
                    MessageBox.Show($"問題文JSONファイルが見つかりません: {jsonPath}", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
                
                System.Diagnostics.Debug.WriteLine($"[ReviewPageWindow] 問題文JSONを読み込みました: {jsonPath}");
                string jsonContent = File.ReadAllText(jsonPath, Encoding.UTF8);
                var projectData = JsonConvert.DeserializeObject<ReviewPageProjectData>(jsonContent);
                
                if (projectData?.Projects != null)
                {
                    var reviewProjects = new List<ReviewProjectInfo>();
                    
                    foreach (var project in projectData.Projects.OrderBy(p => p.ProjectId))
                    {
                        var reviewProject = new ReviewProjectInfo
                        {
                            ProjectTitle = $"プロジェクト {project.ProjectId}",
                            Tasks = project.Tasks?.Select(task => new ReviewTaskInfo
                            {
                                TaskTitle = $"タスク {task.TaskId}",
                                Description = task.Description,
                                ProjectId = project.ProjectId,
                                TaskId = task.TaskId
                            }).ToList() ?? new List<ReviewTaskInfo>()
                        };
                        
                        reviewProjects.Add(reviewProject);
                    }
                    
                    ProjectsItemsControl.ItemsSource = reviewProjects;
                    
                    // UIが完全に読み込まれた後に状態表示を更新
                    this.Dispatcher.BeginInvoke(new Action(() => {
                        UpdateTaskStates();
                    }), DispatcherPriority.Loaded);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"レビューページ読み込みエラー: {ex.Message}");
                MessageBox.Show("問題文の読み込みに失敗しました。", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        
        private void UpdateTaskStates()
        {
            try
            {
                // 各プロジェクトの各タスクの状態を更新
                foreach (var project in ProjectsItemsControl.ItemsSource as List<ReviewProjectInfo>)
                {
                    foreach (var task in project.Tasks)
                    {
                        // 解答済み状態を確認
                        bool isCompleted = _projectTaskCompletedStates?.ContainsKey(task.ProjectId) == true &&
                                         task.TaskId <= _projectTaskCompletedStates[task.ProjectId].Length &&
                                         _projectTaskCompletedStates[task.ProjectId][task.TaskId - 1];
                        
                        // あとで見直す状態を確認
                        bool isFlagged = _projectTaskFlaggedStates?.ContainsKey(task.ProjectId) == true &&
                                       task.TaskId <= _projectTaskFlaggedStates[task.ProjectId].Length &&
                                       _projectTaskFlaggedStates[task.ProjectId][task.TaskId - 1];
                        
                        System.Diagnostics.Debug.WriteLine($"プロジェクト{task.ProjectId}タスク{task.TaskId}: 解答済み={isCompleted}, フラグ={isFlagged}");
                        
                        // UI要素を更新
                        UpdateTaskUIStates(task.ProjectId, task.TaskId, isCompleted, isFlagged);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"状態更新エラー: {ex.Message}");
            }
        }
        
        private void UpdateTaskUIStates(int projectId, int taskId, bool isCompleted, bool isFlagged)
        {
            try
            {
                // プロジェクト内のタスクを検索
                foreach (var project in ProjectsItemsControl.ItemsSource as List<ReviewProjectInfo>)
                {
                    if (project.ProjectTitle == $"プロジェクト {projectId}")
                    {
                        var targetTask = project.Tasks.FirstOrDefault(t => t.TaskId == taskId);
                        if (targetTask != null)
                        {
                            // タスクのUI要素を検索して更新
                            var taskContainer = FindTaskContainer(projectId, taskId);
                            if (taskContainer != null)
                            {
                                UpdateTaskMarks(taskContainer, isCompleted, isFlagged);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"UI状態更新エラー: {ex.Message}");
            }
        }
        
        private FrameworkElement FindTaskContainer(int projectId, int taskId)
        {
            try
            {
                // ItemsControl内のタスクコンテナを検索
                var itemsControl = ProjectsItemsControl;
                if (itemsControl != null)
                {
                    // プロジェクトのコンテナを検索
                    for (int i = 0; i < itemsControl.Items.Count; i++)
                    {
                        var projectContainer = itemsControl.ItemContainerGenerator.ContainerFromIndex(i) as FrameworkElement;
                        if (projectContainer != null)
                        {
                            // プロジェクト内のタスクコンテナを検索
                            var taskItemsControl = FindVisualChild<ItemsControl>(projectContainer);
                            if (taskItemsControl != null)
                            {
                                for (int j = 0; j < taskItemsControl.Items.Count; j++)
                                {
                                    var taskContainer = taskItemsControl.ItemContainerGenerator.ContainerFromIndex(j) as FrameworkElement;
                                    if (taskContainer != null)
                                    {
                                        var taskInfo = taskContainer.DataContext as ReviewTaskInfo;
                                        if (taskInfo != null && taskInfo.ProjectId == projectId && taskInfo.TaskId == taskId)
                                        {
                                            return taskContainer;
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"タスクコンテナ検索エラー: {ex.Message}");
            }
            return null;
        }
        
        private void UpdateTaskMarks(FrameworkElement taskContainer, bool isCompleted, bool isFlagged)
        {
            try
            {
                // 解答済みマークを更新
                var completedMark = FindVisualChild<TextBlock>(taskContainer, "CompletedMark");
                if (completedMark != null)
                {
                    completedMark.Visibility = isCompleted ? Visibility.Visible : Visibility.Collapsed;
                }
                
                // あとで見直すマークを更新
                var flaggedMark = FindVisualChild<TextBlock>(taskContainer, "FlaggedMark");
                if (flaggedMark != null)
                {
                    flaggedMark.Visibility = isFlagged ? Visibility.Visible : Visibility.Collapsed;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"マーク更新エラー: {ex.Message}");
            }
        }
        
        private T FindVisualChild<T>(DependencyObject parent, string name = null) where T : DependencyObject
        {
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                if (child is T)
                {
                    var target = (T)child;
                    if (string.IsNullOrEmpty(name))
                    {
                        return target;
                    }
                    if (child is FrameworkElement)
                    {
                        var fe = (FrameworkElement)child;
                        if (fe.Name == name)
                        {
                            return target;
                        }
                    }
                }
                
                var childOfChild = FindVisualChild<T>(child, name);
                if (childOfChild != null)
                {
                    return childOfChild;
                }
            }
            return null;
        }
        
        private async void NavigateToTask(ReviewTaskInfo taskInfo)
        {
            if (_isScoring)
            {
                System.Diagnostics.Debug.WriteLine("[ReviewPageWindow] Navigation ignored while scoring.");
                return;
            }

            System.Diagnostics.Debug.WriteLine($"NavigateToTask called: ProjectId={taskInfo.ProjectId}, TaskId={taskInfo.TaskId}");

            if (OnNavigateToTask == null || taskInfo.ProjectId <= 0 || taskInfo.TaskId <= 0)
            {
                System.Diagnostics.Debug.WriteLine($"ナビゲーション条件不一致: OnNavigateToTask={OnNavigateToTask != null}, ProjectId={taskInfo.ProjectId}, TaskId={taskInfo.TaskId}");
                return;
            }

            var openingOverlay = new Window
            {
                Title = "タスクを開いています",
                Width = 320,
                Height = 120,
                WindowStyle = WindowStyle.None,
                WindowStartupLocation = WindowStartupLocation.CenterScreen,
                ShowInTaskbar = false,
                ResizeMode = ResizeMode.NoResize,
                Topmost = true,
                Background = System.Windows.Media.Brushes.White,
                BorderBrush = System.Windows.Media.Brushes.SteelBlue,
                BorderThickness = new Thickness(2)
            };
            var stack = new StackPanel
            {
                VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = HorizontalAlignment.Center,
                Margin = new Thickness(16)
            };
            stack.Children.Add(new TextBlock
            {
                Text = "タスクを開いています...",
                FontSize = 14,
                TextAlignment = TextAlignment.Center,
                Foreground = System.Windows.Media.Brushes.SteelBlue
            });
            openingOverlay.Content = stack;
            openingOverlay.Show();

            await Dispatcher.InvokeAsync(() => { }, DispatcherPriority.Render);

            try
            {
                System.Diagnostics.Debug.WriteLine("ナビゲーション実行開始");
                _timer?.Stop();
                OnNavigateToTask(taskInfo.ProjectId, taskInfo.TaskId);
                openingOverlay.Close();
                System.Diagnostics.Debug.WriteLine("ナビゲーション実行完了");
                this.Close();
            }
            catch (Exception ex)
            {
                openingOverlay.Close();
                System.Diagnostics.Debug.WriteLine($"ナビゲーション実行エラー: {ex.Message}");
                MessageBox.Show($"タスクの移動中にエラーが発生しました: {ex.Message}",
                    "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
        
        private void TaskButton_Click(object sender, RoutedEventArgs e)
        {
            System.Diagnostics.Debug.WriteLine("TaskButton_Click called");

            if (_isScoring)
            {
                System.Diagnostics.Debug.WriteLine("[ReviewPageWindow] Task button ignored while scoring.");
                return;
            }
            
            var button = sender as Button;
            if (button != null && button.DataContext is ReviewTaskInfo)
            {
                var taskInfo = (ReviewTaskInfo)button.DataContext;
                System.Diagnostics.Debug.WriteLine($"TaskButton clicked: ProjectId={taskInfo.ProjectId}, TaskId={taskInfo.TaskId}");
                NavigateToTask(taskInfo);
            }
            else
            {
                System.Diagnostics.Debug.WriteLine("TaskButton_Click: Invalid sender or DataContext");
            }
        }
        
        private void TaskButton_MouseEnter(object sender, System.Windows.Input.MouseEventArgs e)
        {
            System.Diagnostics.Debug.WriteLine("Mouse entered task button");
        }
        
        private void TaskButton_MouseLeave(object sender, System.Windows.Input.MouseEventArgs e)
        {
            System.Diagnostics.Debug.WriteLine("Mouse left task button");
        }
        
        private void CloseButton_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }
        
        private sealed class ScoringProgressOverlay
        {
            public Window Window { get; }
            private readonly TextBlock _message;
            private readonly ProgressBar _progress;

            public ScoringProgressOverlay(Window window, TextBlock message, ProgressBar progress)
            {
                Window = window;
                _message = message;
                _progress = progress;
            }

            public void Update(string message, int completed, int total)
            {
                // Excel と同様、メッセージ側に（完了/総数）を含める。ここでは二重付与しない。
                if (_message != null)
                    _message.Text = message ?? string.Empty;
                if (_progress == null)
                    return;
                int safeTotal = Math.Max(total, 1);
                _progress.IsIndeterminate = false;
                _progress.Maximum = safeTotal;
                _progress.Value = Math.Max(0, Math.Min(completed, safeTotal));
            }
        }

        private const string BatchScoringWaitNotice =
            "表示されているファイルは操作せず、そのままお待ちください。";

        private static ScoringProgressOverlay CreateScoringProgressOverlay()
        {
            var message = new TextBlock
            {
                Text = "採点の準備をしています...",
                FontSize = 18,
                TextWrapping = TextWrapping.Wrap,
                TextAlignment = TextAlignment.Center,
                HorizontalAlignment = HorizontalAlignment.Center,
                MaxWidth = 320,
                Margin = new Thickness(0, 0, 0, 12),
                Foreground = new SolidColorBrush(Color.FromRgb(30, 64, 175))
            };
            var progress = new ProgressBar
            {
                Height = 20,
                Width = 320,
                IsIndeterminate = false,
                Minimum = 0,
                Maximum = 1,
                Value = 0
            };
            var waitNotice = new TextBlock
            {
                Text = BatchScoringWaitNotice,
                FontSize = 13,
                FontWeight = FontWeights.SemiBold,
                TextWrapping = TextWrapping.Wrap,
                TextAlignment = TextAlignment.Center,
                HorizontalAlignment = HorizontalAlignment.Center,
                MaxWidth = 320,
                Margin = new Thickness(0, 12, 0, 0),
                Foreground = new SolidColorBrush(Color.FromRgb(31, 41, 55))
            };
            var window = new Window
            {
                Title = "採点中",
                Width = 380,
                MinHeight = 140,
                SizeToContent = SizeToContent.Height,
                WindowStartupLocation = WindowStartupLocation.CenterScreen,
                WindowStyle = WindowStyle.None,
                ResizeMode = ResizeMode.NoResize,
                ShowInTaskbar = false,
                Topmost = true,
                Background = new SolidColorBrush(Color.FromRgb(255, 255, 255)),
                BorderBrush = new SolidColorBrush(Color.FromRgb(30, 64, 175)),
                BorderThickness = new Thickness(2),
                Content = new StackPanel
                {
                    Margin = new Thickness(24),
                    HorizontalAlignment = HorizontalAlignment.Center,
                    VerticalAlignment = VerticalAlignment.Center,
                    Children = { message, progress, waitNotice }
                }
            };
            return new ScoringProgressOverlay(window, message, progress);
        }

        private static DispatcherTimer StartScoringOverlayKeepOnTopTimer(Window overlay)
        {
            var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(400) };
            timer.Tick += (_, __) =>
            {
                if (overlay == null || !overlay.IsVisible) return;
                if (!overlay.IsActive)
                {
                    overlay.Topmost = false;
                    overlay.Topmost = true;
                    overlay.Activate();
                }
            };
            timer.Start();
            return timer;
        }

        private List<int> GetAvailableProjectIds()
        {
            var projects = ProjectsItemsControl.ItemsSource as IEnumerable<ReviewProjectInfo>;
            if (projects == null)
                return new List<int>();

            return projects
                .SelectMany(p => p.Tasks ?? Enumerable.Empty<ReviewTaskInfo>())
                .Select(t => t.ProjectId)
                .Where(id => id > 0)
                .Distinct()
                .OrderBy(id => id)
                .ToList();
        }

        private IEnumerable<(int ProjectId, int TaskId)> GetTasksForScoring(ISet<int> projectIds)
        {
            var projects = ProjectsItemsControl.ItemsSource as IEnumerable<ReviewProjectInfo>;
            if (projects == null)
                yield break;

            foreach (var project in projects)
            {
                foreach (var task in project.Tasks ?? Enumerable.Empty<ReviewTaskInfo>())
                {
                    if (task.ProjectId <= 0 || task.TaskId <= 0)
                        continue;
                    if (projectIds != null && !projectIds.Contains(task.ProjectId))
                        continue;
                    yield return (task.ProjectId, task.TaskId);
                }
            }
        }

        private async void EndExamButton_Click(object sender, RoutedEventArgs e)
        {
            if (_isScoring)
            {
                System.Diagnostics.Debug.WriteLine("[ReviewPageWindow] Duplicate scoring request ignored.");
                return;
            }

            HashSet<int> scoringProjectIds = null;
            string scoringRangeLabel = "すべてのプロジェクト";
            var availableIds = GetAvailableProjectIds();
            if (availableIds.Count > 0)
            {
                if (!MosPracticeClient.ScoringRangeDialog.TrySelect(
                    this,
                    availableIds,
                    out var selectedIds,
                    out var rangeLabel,
                    _isVariantMode
                        ? MosPracticeClient.ScoringRangeProfile.WordVariant
                        : MosPracticeClient.ScoringRangeProfile.Standard))
                    return;
                scoringProjectIds = new HashSet<int>(selectedIds);
                if (!string.IsNullOrWhiteSpace(rangeLabel))
                    scoringRangeLabel = rangeLabel;
            }

            if (WordTaskReviewState.RequiresDispositionBeforeScoring(_isVariantMode))
            {
                var unmarked = WordTaskReviewState.FindUnmarked(
                    GetTasksForScoring(scoringProjectIds),
                    _projectTaskCompletedStates,
                    _projectTaskFlaggedStates);
                if (unmarked.Count > 0)
                {
                    MessageBoxResult proceed = MessageBox.Show(
                        this,
                        WordTaskReviewState.FormatUnmarkedMessage(unmarked),
                        "未選択の問題があります",
                        MessageBoxButton.YesNo,
                        MessageBoxImage.Question);
                    if (proceed != MessageBoxResult.Yes)
                        return;
                }
            }

            Dictionary<int, bool[]> completedSnapshot = WordTaskReviewState.Clone(_projectTaskCompletedStates);
            Dictionary<int, bool[]> flaggedSnapshot = WordTaskReviewState.Clone(_projectTaskFlaggedStates);

            _isScoring = true;
            ScoringProgressOverlay scoringOverlay = null;
            DispatcherTimer overlayKeepOnTopTimer = null;
            try
            {
                // ボタンを無効化して再クリックを防止
                var button = sender as Button;
                if (button != null)
                {
                    button.IsEnabled = false;
                    button.Content = "処理中...";
                }
                
                // タイマーを停止
                _timer?.Stop();

                // 採点中にタスク番号を操作できないよう、採点開始時点でレビュー画面を隠す
                if (!_isWindowClosed)
                    this.Hide();
                
                // UI更新の機会を与える
                await System.Threading.Tasks.Task.Delay(100);
                
                // Excel HideExamChromeForScoring 相当（タイマー停止込み）
                await Dispatcher.InvokeAsync(
                    HideExamChromeForScoring,
                    DispatcherPriority.Background);
                
                // 採点中オーバーレイ（PowerPoint版と同様・最前面維持）
                scoringOverlay = CreateScoringProgressOverlay();
                scoringOverlay.Window.Show();
                scoringOverlay.Window.Activate();
                overlayKeepOnTopTimer = StartScoringOverlayKeepOnTopTimer(scoringOverlay.Window);
                await System.Threading.Tasks.Task.Yield();

                // 受講者の Word 操作・閉じを防ぐ（採点オーバーレイと併用、ダイアログは出さない）
                WordStartupInputGate.BeginBatch();
                
                // 全プロジェクト一括採点（結果画面の 〇/✖ 表示用）
                try
                {
                    await System.Threading.Tasks.Task.Run(() =>
                    {
                        if (_isVariantMode)
                        {
                            WordVariantScoring.ScoreAllProjects(
                                _groupId,
                                scoringProjectIds,
                                (message, completed, total) =>
                                {
                                    Dispatcher.BeginInvoke(new Action(() =>
                                    {
                                        if (scoringOverlay?.Window == null || !scoringOverlay.Window.IsVisible)
                                            return;
                                        scoringOverlay.Update(message, completed, total);
                                    }));
                                });
                        }
                        else
                        {
                            WordBatchScoring.ScoreAllProjects(
                                _groupId,
                                scoringProjectIds,
                                (message, completed, total) =>
                                {
                                    Dispatcher.BeginInvoke(new Action(() =>
                                    {
                                        if (scoringOverlay?.Window == null || !scoringOverlay.Window.IsVisible)
                                            return;
                                        scoringOverlay.Update(message, completed, total);
                                    }));
                                });
                        }
                    });
                }
                finally
                {
                    // Quit 前に必ず入力を復旧する
                    WordStartupInputGate.EndBatch();
                    WordStartupInputGate.EnsureWordInputEnabled();
                }

                int resultVariantSetNo = _isVariantMode ? WordVariantScoring.DefaultVariantSetNo : 0;
                ScoreResultStore.SnapshotGroup(_groupId, resultVariantSetNo);
                try
                {
                    // 座席表の × が範囲外を含まないよう、今回採点したプロジェクトだけ残す
                    var logResults = MosPracticeClient.PracticeSubmitClient.FilterProjectResults(
                        ScoreResultStore.GetProjectResults(_groupId, resultVariantSetNo),
                        scoringProjectIds);
                    if (logResults.Count > 0)
                    {
                        MosPracticeClient.ScoringLogStore.Append(
                            MosPracticeClient.ScoringLogStore.SubjectWord,
                            MosPracticeClient.ScoringLogEntry.Create(
                                scoringRangeLabel,
                                _groupId,
                                logResults,
                                isVariantMode: _isVariantMode,
                                variantSetNo: _isVariantMode ? WordVariantScoring.DefaultVariantSetNo : 0,
                                completedStates: completedSnapshot,
                                flaggedStates: flaggedSnapshot));
                    }
                }
                catch (Exception logEx)
                {
                    System.Diagnostics.Debug.WriteLine("[ReviewPageWindow] Scoring log save: " + logEx.Message);
                }

                // 直後に Word を閉じるため、試験レイアウトへの戻しは省略（文書0件時の COM 例外・待ちも避ける）
                overlayKeepOnTopTimer?.Stop();
                overlayKeepOnTopTimer = null;
                if (scoringOverlay != null)
                {
                    try { scoringOverlay.Window.Close(); } catch { }
                    scoringOverlay = null;
                }
                
                // Excel と同様: Quit はすぐ発行し、プロセス退出待ちは裏で進める（結果画面を待たせない）
                await System.Threading.Tasks.Task.Run(() => BeginCloseWordApplicationAfterScoring());
                
                // 結果画面ウィンドウを表示（flaggedStates, viewedStates, groupId を渡して時間切れ対応）
                ResultWindow resultWindow = null;
                await Dispatcher.InvokeAsync(() =>
                {
                    // 結果表示直前にもう一度隠す（配置処理等で AppBar が戻っていても落とす）
                    HideExamChromeForScoring();

                    resultWindow = new ResultWindow(
                        flaggedSnapshot,
                        _projectTaskViewedStates,
                        _groupId,
                        isVariantMode: _isVariantMode,
                        completedStates: completedSnapshot);
                    resultWindow.WindowStartupLocation = WindowStartupLocation.CenterScreen;
                    resultWindow.Topmost = true;
                    
                    resultWindow.OnNavigateToTask = (projectId, taskId) =>
                    {
                        var uiTestAppBar = System.Windows.Application.Current.Windows.OfType<UiTestAppBarWindow>().FirstOrDefault();
                        if (uiTestAppBar != null)
                        {
                            uiTestAppBar.Show();
                            uiTestAppBar.ResumeChromeTimers();
                            uiTestAppBar.Activate();
                            uiTestAppBar.SetReturnToResultMode(resultWindow);
                            uiTestAppBar.ApplyExamWindowLayout();
                        }
                        else
                        {
                            var appBarWindow = System.Windows.Application.Current.Windows.OfType<AppBarWindow>().FirstOrDefault();
                            if (appBarWindow != null)
                            {
                                appBarWindow.Show();
                                appBarWindow.Activate();
                                appBarWindow.SetReturnToResultMode(resultWindow);
                                appBarWindow.ApplyExamWindowLayout();
                            }
                        }
                        OnNavigateToTask(projectId, taskId);
                    };
                    
                    resultWindow.Show();
                    resultWindow.Activate();
                }, DispatcherPriority.Normal);
                
            }
            catch (Exception ex)
            {
                try { WordStartupInputGate.EndBatch(); } catch { }
                try { WordStartupInputGate.EnsureWordInputEnabled(); } catch { }
                if (scoringOverlay != null)
                {
                    overlayKeepOnTopTimer?.Stop();
                    try { scoringOverlay.Window.Close(); } catch { }
                }
                string logPath = Path.Combine(Path.GetTempPath(), "mos_word_scoring_errors.log");
                try
                {
                    var sb = new StringBuilder();
                    sb.AppendLine($"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] EndExamButton_Click");
                    sb.AppendLine($"Message: {ex.Message}");
                    if (ex is COMException comEx)
                        sb.AppendLine($"HResult: 0x{comEx.ErrorCode:X8}");
                    else
                        sb.AppendLine($"HResult: 0x{ex.HResult:X8}");
                    sb.AppendLine(ex.ToString());
                    sb.AppendLine("---");
                    File.AppendAllText(logPath, sb.ToString(), Encoding.UTF8);
                }
                catch { /* ignore log failure */ }
                System.Diagnostics.Debug.WriteLine($"[ReviewPageWindow] Error in EndExamButton_Click: {ex.Message}");
                await Dispatcher.InvokeAsync(() =>
                {
                    _isScoring = false;
                    if (sender is Button button)
                    {
                        button.IsEnabled = true;
                        button.Content = "結果の表示";
                    }
                    if (!_isWindowClosed)
                    {
                        this.Show();
                        this.Activate();
                    }
                    if (!MOS_Word_app.MainWindow.IsTimerDisabled)
                        _timer?.Start();
                    MessageBox.Show(
                        $"採点中にエラーが発生しました: {ex.Message}\n\nログ: {logPath}",
                        "エラー",
                        MessageBoxButton.OK,
                        MessageBoxImage.Error);
                });
            }
        }
        
        /// <summary>
        /// 一括採点〜結果表示中は AppBar / Main を隠す（Excel HideExamChromeForScoring 相当）。
        /// </summary>
        private void HideExamChromeForScoring()
        {
            try
            {
                foreach (var appBar in Application.Current.Windows.OfType<UiTestAppBarWindow>().ToList())
                {
                    try { appBar.SuspendChromeWhileHidden(); }
                    catch (InvalidOperationException) { /* already closing */ }
                }

                foreach (var appBar in Application.Current.Windows.OfType<AppBarWindow>().ToList())
                {
                    try
                    {
                        if (appBar.IsVisible)
                            appBar.Hide();
                    }
                    catch (InvalidOperationException) { /* already closing */ }
                }

                var mainWindow = Application.Current.Windows.OfType<MOS_Word_app.MainWindow>().FirstOrDefault();
                if (mainWindow != null && mainWindow.IsVisible)
                    mainWindow.Hide();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[ReviewPageWindow] HideExamChromeForScoring: " + ex.Message);
            }
        }

        /// <summary>
        /// 一括採点後の Word 終了。PID／世代付き EndExam 経路に統一（新セッションを誤 Quit しない）。
        /// </summary>
        private void BeginCloseWordApplicationAfterScoring()
        {
            try
            {
                // Quit 前の保険。一括採点ゲートが残っていても Word を操作不能のままにしない。
                WordStartupInputGate.EndBatch();
                WordStartupInputGate.EnsureWordInputEnabled();
            }
            catch { }

            try
            {
                System.Diagnostics.Debug.WriteLine(
                    "[ReviewPageWindow] Closing Word application via BeginShutdownWordForEndExam...");
                // 文書クローズは ShutdownWordOnCurrentSta 側で実施。UI は待たない。
                WordApplicationManager.BeginShutdownWordForEndExam("ScoreAll");
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    $"[ReviewPageWindow] Error in BeginCloseWordApplicationAfterScoring: {ex.Message}");
            }
        }

        /// <summary>
        /// 試験終了時: 1件の Close 失敗で中断せず、進捗が止まったときだけループを抜ける。
        /// </summary>
        private static void CloseAllWordDocumentsResilient(WordApp wordApp)
        {
            if (wordApp == null)
                return;

            try
            {
                wordApp.DisplayAlerts = Microsoft.Office.Interop.Word.WdAlertLevel.wdAlertsNone;
            }
            catch { }

            const int maxAttempts = 50;
            for (int attempt = 0; attempt < maxAttempts && wordApp.Documents.Count > 0; attempt++)
            {
                int countBefore = wordApp.Documents.Count;
                if (!TryCloseWordDocumentAt(wordApp, countBefore, "[ReviewPageWindow]"))
                {
                    if (countBefore > 1 && TryCloseWordDocumentAt(wordApp, 1, "[ReviewPageWindow]"))
                    {
                        continue;
                    }

                    System.Diagnostics.Debug.WriteLine(
                        $"[ReviewPageWindow] Document close made no progress (remaining={wordApp.Documents.Count})");
                    break;
                }
            }
        }

        private static bool TryCloseWordDocumentAt(WordApp wordApp, int index, string logPrefix)
        {
            if (wordApp == null || index < 1 || index > wordApp.Documents.Count)
                return false;

            int countBefore = wordApp.Documents.Count;
            WordDoc doc = null;
            try
            {
                doc = wordApp.Documents[index];
                string name = "";
                try { name = doc.Name ?? ""; } catch { }
                doc.Close(SaveChanges: false);
                System.Diagnostics.Debug.WriteLine($"{logPrefix} Closed document: {name}");
            }
            catch (COMException comEx)
            {
                System.Diagnostics.Debug.WriteLine($"{logPrefix} COM error closing document: {comEx.Message}");
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"{logPrefix} Error closing document: {ex.Message}");
            }
            finally
            {
                if (doc != null)
                {
                    try { Marshal.ReleaseComObject(doc); } catch { }
                }
            }

            return wordApp.Documents.Count < countBefore;
        }

    }
    
    /// <summary>
    /// MOS模擬アプリ問題文一覧_Word.json 用のデシリアライズモデル
    /// </summary>
    internal class ReviewPageProjectData
    {
        [JsonProperty("projects")]
        public List<ReviewPageProjectInfo> Projects { get; set; }
    }

    internal class ReviewPageProjectInfo
    {
        [JsonProperty("projectId")]
        public int ProjectId { get; set; }
        [JsonProperty("tasks")]
        public List<ReviewPageTaskInfo> Tasks { get; set; }
    }

    internal class ReviewPageTaskInfo
    {
        [JsonProperty("taskId")]
        public int TaskId { get; set; }
        [JsonProperty("description")]
        public string Description { get; set; }
    }

    public class ReviewProjectInfo
    {
        public string ProjectTitle { get; set; }
        public List<ReviewTaskInfo> Tasks { get; set; }
    }
    
    public class ReviewTaskInfo
    {
        public string TaskTitle { get; set; }
        public string Description { get; set; }
        public int ProjectId { get; set; }
        public int TaskId { get; set; }
    }
    
    public class RelayCommand<T> : ICommand
    {
        private readonly Action<T> _execute;
        private readonly Func<T, bool> _canExecute;
        
        public RelayCommand(Action<T> execute, Func<T, bool> canExecute = null)
        {
            _execute = execute ?? throw new ArgumentNullException(nameof(execute));
            _canExecute = canExecute;
        }
        
        public event EventHandler CanExecuteChanged
        {
            add { CommandManager.RequerySuggested += value; }
            remove { CommandManager.RequerySuggested -= value; }
        }
        
        public bool CanExecute(object parameter)
        {
            System.Diagnostics.Debug.WriteLine($"RelayCommand CanExecute called for parameter: {parameter?.GetType().Name}");
            return _canExecute?.Invoke((T)parameter) ?? true;
        }
        
        public void Execute(object parameter)
        {
            System.Diagnostics.Debug.WriteLine($"RelayCommand Execute called for parameter: {parameter?.GetType().Name}");
            _execute((T)parameter);
        }
    }
}




