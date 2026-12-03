using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using Newtonsoft.Json;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Threading;
using Libraries;
using MOSExcelMogiApp;
using MOSExcelMogiApp.Infrastructure;
using MOSExcelMogiApp.Models;

namespace MOSExcelMogiApp.Views
{
    /// <summary>
    /// ResultWindow.xaml の相互作用ロジック
    /// </summary>
    public partial class ResultWindow : Window
    {
        private Dictionary<int, List<bool>> _allProjectResults;
        private int _groupId = 1;
        private List<ResultProjectInfo> _allProjects; // すべてのプロジェクトを保持
        private bool _showingWrongOnly = false; // フィルター状態
        public Action<int, int> OnNavigateToTask { get; set; } // ProjectId, TaskId
        /// <summary>採点ログ起点など、終了／閉じる時のクリーンアップ（Excel・AppBar・メイン復帰）。</summary>
        public Action OnEndRequested { get; set; }
        /// <summary>初回の <see cref="LoadResultsAsync"/>（問題文・一覧の読み込み含む）が完了したときに1回だけ発火する。</summary>
        public event EventHandler InitialPresentationCompleted;
        // 採点直後のスナップショット（復習前の正答率計算用）
        private Dictionary<int, List<bool>> _initialProjectResults;
        private bool _seatChartSubmitStarted;
        private bool _exitCleanupDone;
        private readonly bool _fromScoringLog;
        private readonly bool _isVariantMode;
        private readonly int _variantSetNo;
        private readonly MOSExcelMogiApp.Models.ExamResultScope _resultScope;
        private readonly Dictionary<int, bool[]> _completedStates;
        private readonly Dictionary<int, bool[]> _flaggedStates;

        public bool ShowDispositionColumns { get; }

        public ResultWindow(
            Dictionary<int, List<bool>> allProjectResults = null,
            int groupId = 1,
            bool fromScoringLog = false,
            bool isVariantMode = false,
            int variantSetNo = 1,
            Dictionary<int, bool[]> completedStates = null,
            Dictionary<int, bool[]> flaggedStates = null)
        {
            _allProjectResults = allProjectResults ?? new Dictionary<int, List<bool>>();
            _groupId = groupId;
            _fromScoringLog = fromScoringLog;
            _isVariantMode = isVariantMode;
            _variantSetNo = variantSetNo < 1 ? 1 : variantSetNo;
            ShowDispositionColumns = TaskReviewState.ShowDispositionColumns(_isVariantMode);
            _completedStates = TaskReviewState.Clone(completedStates);
            _flaggedStates = TaskReviewState.Clone(flaggedStates);
            _resultScope = _isVariantMode
                ? MOSExcelMogiApp.Models.ExamResultScope.Variant(_variantSetNo)
                : MOSExcelMogiApp.Models.ExamResultScope.Textbook;
            _initialProjectResults = fromScoringLog
                ? CloneResults(_allProjectResults)
                : MOSExcelMogiApp.Models.ExamResultStorage.GetInitialResults(_resultScope);

            InitializeComponent();
            System.Diagnostics.Debug.WriteLine($"[ResultWindow] Constructor called with {_allProjectResults?.Count ?? 0} projects, groupId: {_groupId}, fromLog: {_fromScoringLog}");
            
            this.Loaded += ResultWindow_Loaded;
            // Alt+F4 等ボタン以外の Close でも Main 復帰／採点ログ掃除を走らせる
            this.Closing += ResultWindow_Closing;

            if (!_fromScoringLog)
                MOSExcelMogiApp.Models.ExamResultStorage.ResultsChanged += OnResultsChanged;
        }

        private void ResultWindow_Closing(object sender, CancelEventArgs e)
        {
            EnsureExitCleanup();
        }

        private static Dictionary<int, List<bool>> CloneResults(Dictionary<int, List<bool>> source)
        {
            var clone = new Dictionary<int, List<bool>>();
            if (source == null) return clone;
            foreach (var kv in source)
                clone[kv.Key] = kv.Value != null ? new List<bool>(kv.Value) : new List<bool>();
            return clone;
        }

        private async void OnResultsChanged(int projectId)
        {
            try
            {
                // 座席表は採点ログ追加時の初回送信のみ。復習後の再採点では送らない（同じ〇回目の重複防止）
                // UIスレッドで再計算・再描画（連続発火に備えて少しだけ遅延）
                await Dispatcher.InvokeAsync(async () =>
                {
                    await Task.Delay(20);

                    var currentResults = MOSExcelMogiApp.Models.ExamResultStorage.GetAllResults(_resultScope);
                    if (currentResults != null && currentResults.Count > 0)
                    {
                        _allProjectResults = currentResults;
                    }
                });

                await LoadResultsAsync();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[ResultWindow] OnResultsChanged error: {ex.Message}");
            }
        }

        private async void ResultWindow_Loaded(object sender, RoutedEventArgs e)
        {
            try
            {
                // UI更新の機会を与える
                await Task.Delay(50);

                // 非同期でデータを読み込む
                await LoadResultsAsync();
            }
            finally
            {
                try
                {
                    InitialPresentationCompleted?.Invoke(this, EventArgs.Empty);
                }
                catch
                {
                    // ignore subscriber errors
                }
            }
        }

        protected override void OnClosed(EventArgs e)
        {
            try
            {
                if (!_fromScoringLog)
                    MOSExcelMogiApp.Models.ExamResultStorage.ResultsChanged -= OnResultsChanged;
            }
            catch { }
            base.OnClosed(e);
        }

        private async Task LoadResultsAsync()
        {
            try
            {
                System.Diagnostics.Debug.WriteLine($"[ResultWindow] LoadResultsAsync called. Project count: {_allProjectResults?.Count ?? 0}");
                
                // 採点結果がない場合は全問正解と仮定
                if (_allProjectResults == null || _allProjectResults.Count == 0)
                {
                    System.Diagnostics.Debug.WriteLine("[ResultWindow] No results found, displaying all correct");
                    await DisplayAllCorrectAsync();
                    return;
                }

                // 採点直後（初回）の正答率を計算
                var initialResults = (_initialProjectResults != null && _initialProjectResults.Count > 0)
                    ? _initialProjectResults
                    : _allProjectResults;
                double initialCorrectRate;
                int initialWrongTasks;
                CalculateRate(initialResults, out initialCorrectRate, out _, out initialWrongTasks);

                // 現在（復習後）の正答率を計算（保存されている最新結果を使用）
                var currentResults = _fromScoringLog
                    ? _allProjectResults
                    : MOSExcelMogiApp.Models.ExamResultStorage.GetAllResults(_resultScope);
                if (currentResults == null || currentResults.Count == 0)
                {
                    currentResults = _allProjectResults;
                }
                double currentCorrectRate;
                int currentTotalTasks;
                int currentWrongTasks;
                CalculateRate(currentResults, out currentCorrectRate, out currentTotalTasks, out currentWrongTasks);

                System.Diagnostics.Debug.WriteLine($"[ResultWindow] Initial accuracy: {initialCorrectRate:F1}%, Current accuracy: {currentCorrectRate:F1}%");

                // UIスレッドで更新（正答率と現在の間違い数）
                await Dispatcher.InvokeAsync(() =>
                {
                    CorrectRateTextBlock.Text = $"正答率：{initialCorrectRate:F1}％　復習後：{currentCorrectRate:F1}％";
                    WrongCountTextBlock.Text = $"{currentWrongTasks}問";
                    UpdateTotalScoreDisplay(currentResults);
                });

                await StartSeatChartSubmitAsync(
                    currentWrongTasks,
                    TaskReviewState.CountCompletedWrong(currentResults, _completedStates));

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

        private async Task DisplayAllCorrectAsync()
        {
            await Dispatcher.InvokeAsync(() =>
            {
                // 採点直後も復習後も 100% として表示
                CorrectRateTextBlock.Text = "正答率：100.0％　復習後：100.0％";
                WrongCountTextBlock.Text = "0問";
                UpdateTotalScoreDisplay(_allProjectResults);
            });

            await StartSeatChartSubmitAsync(0, 0);
            
            // 問題文データを読み込んで表示（全問正解として）
            await LoadProjectDataAsync();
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
                
                // バックグラウンドでJSONファイルを読み込む
                ProjectData projectData = await Task.Run(() =>
                {
                    if (_isVariantMode && _variantSetNo == 1)
                    {
                        return new ProjectData
                        {
                            Projects = VariantProblemWorkbook.GetProjectIds()
                                .Select(projectId => new ProjectInfo
                                {
                                    ProjectId = projectId,
                                    Tasks = VariantProblemWorkbook.GetTasks(projectId)
                                        .Select(task => new TaskInfo
                                        {
                                            TaskId = task.TaskId,
                                            Description = task.Description
                                        }).ToList()
                                }).ToList()
                        };
                    }

                    // Group番号に応じたJSONファイルを選択
                    string jsonFileName = _groupId switch
                    {
                        1 => "MOS演習問題文一覧.json",
                        2 => "MOS模擬試験①問題文一覧.json",
                        3 => "MOS模擬試験②問題文一覧.json",
                        _ => "MOS模擬アプリ問題文一覧.json"
                    };
                    
                    string jsonPath = DataPathHelper.ResolveJsonPath(jsonFileName);
                    System.Diagnostics.Debug.WriteLine($"[ResultWindow] Loading from: {jsonFileName} (GroupId: {_groupId})");
                    
                    if (!File.Exists(jsonPath))
                    {
                        System.Diagnostics.Debug.WriteLine($"[ResultWindow] JSON file not found: {jsonPath}");
                        return null;
                    }
                    
                    // JSONファイルを読み込む（バックグラウンドスレッド）
                    string jsonContent = File.ReadAllText(jsonPath);
                    return JsonConvert.DeserializeObject<ProjectData>(jsonContent);
                });
                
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
                                task.ResultColor = Brushes.Green;
                            }
                            else if (task.ResultMark == "×")
                            {
                                task.ResultColor = Brushes.Red;
                            }
                            else
                            {
                                task.ResultColor = Brushes.Gray;
                            }

                            ApplyPriorityBadgeColors(task);
                        }
                    }
                    
                    _allProjects = resultProjects;
                    ApplyWrongOnlyFilter();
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

        private async Task StartSeatChartSubmitAsync(int wrongTasks, int carelessCount)
        {
            if (_fromScoringLog || _seatChartSubmitStarted) return;
            _seatChartSubmitStarted = true;
            try
            {
                await MosPracticeClient.ResultSubmitBinder.BindAsync(
                    SeatChartSubmitStatusText,
                    SeatChartQrImage,
                    wrongTasks,
                    "Excel",
                    _isVariantMode,
                    TryResolvePracticeTotalScore(),
                    _isVariantMode ? (int?)null : carelessCount);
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

            var results = _fromScoringLog
                ? _allProjectResults
                : MOSExcelMogiApp.Models.ExamResultStorage.GetAllResults(_resultScope);
            if (results == null || results.Count == 0)
                results = _allProjectResults;
            if (!HasAllVariantProjects(results))
                return null;
            if (!PracticeScoreClient.TryCompute(VariantExam.FlattenResults(results), out int total, out _))
                return null;
            return total;
        }

        /// <summary>
        /// 指定された結果ディクショナリから正答率と合計問題数・誤答数を計算するヘルパー。
        /// </summary>
        private static void CalculateRate(
            Dictionary<int, List<bool>> projectResults,
            out double correctRate,
            out int totalTasks,
            out int wrongTasks)
        {
            totalTasks = 0;
            int correctTasks = 0;
            wrongTasks = 0;

            if (projectResults != null)
            {
                foreach (var projectResult in projectResults)
                {
                    foreach (var result in projectResult.Value)
                    {
                        totalTasks++;
                        if (result)
                        {
                            correctTasks++;
                        }
                        else
                        {
                            wrongTasks++;
                        }
                    }
                }
            }

            correctRate = totalTasks > 0 ? (double)correctTasks / totalTasks * 100.0 : 100.0;
        }

        private bool IsIncludedProject(int projectId)
        {
            if (_allProjectResults == null || _allProjectResults.Count == 0)
                return true;
            return _allProjectResults.ContainsKey(projectId);
        }

        // バックグラウンドで実行するバージョン（Brushesを使わない）
        private List<ResultProjectInfo> ProcessProjectDataRaw(ProjectData projectData)
        {
            var resultProjects = new List<ResultProjectInfo>();
            
            try
            {
                if (projectData?.Projects != null)
                {
                    foreach (var project in projectData.Projects.OrderBy(p => p.ProjectId))
                    {
                        if (!IsIncludedProject(project.ProjectId))
                            continue;

                        // 採点結果を取得
                        var projectResults = _allProjectResults.ContainsKey(project.ProjectId) 
                            ? _allProjectResults[project.ProjectId] 
                            : null;
                        
                        var resultProject = new ResultProjectInfo
                        {
                            ProjectTitle = $"プロジェクト {project.ProjectId}",
                            Tasks = project.Tasks?.Select(task =>
                            {
                                int arrayIndex = task.TaskId - 1;
                                bool? isCorrect = null;
                                if (projectResults != null && arrayIndex >= 0 && arrayIndex < projectResults.Count)
                                {
                                    isCorrect = projectResults[arrayIndex];
                                }

                                bool isCompleted = TaskReviewState.GetFlag(_completedStates, project.ProjectId, task.TaskId);
                                bool isFlagged = TaskReviewState.GetFlag(_flaggedStates, project.ProjectId, task.TaskId);
                                string resultMark = isCorrect.HasValue ? (isCorrect.Value ? "〇" : "×") : "";
                                
                                return new ResultTaskInfo
                                {
                                    TaskTitle = $"タスク {task.TaskId}",
                                    Description = RemoveQuotes(task.Description),
                                    GroupId = _groupId,
                                    ProjectId = project.ProjectId,
                                    TaskId = task.TaskId,
                                    ResultMark = resultMark,
                                    FailReason = isCorrect == false ? FailReasonFor(project.ProjectId, task.TaskId) : "",
                                    PriorityBadgeText = PriorityBadgeFor(project.ProjectId, task.TaskId),
                                    ResultColor = null,
                                    ShowDispositionColumns = ShowDispositionColumns,
                                    IsCompleted = isCompleted,
                                    IsFlagged = isFlagged,
                                    IsCompletedAndWrong = isCompleted && resultMark == "×"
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
        
        private List<ResultProjectInfo> ProcessProjectData(ProjectData projectData)
        {
            var resultProjects = ProcessProjectDataRaw(projectData);
            foreach (var project in resultProjects)
            {
                if (project.Tasks == null)
                    continue;
                foreach (var task in project.Tasks)
                {
                    if (task.ResultMark == "〇")
                        task.ResultColor = Brushes.Green;
                    else if (task.ResultMark == "×")
                        task.ResultColor = Brushes.Red;
                    else
                        task.ResultColor = Brushes.Gray;
                    ApplyPriorityBadgeColors(task);
                }
            }
            return resultProjects;
        }
        
        private void LoadProjectDataUI(ProjectData projectData)
        {
            try
            {
                if (projectData?.Projects != null)
                {
                    var resultProjects = ProcessProjectData(projectData);
                    ProjectsItemsControl.ItemsSource = resultProjects;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[ResultWindow] Error in LoadProjectDataUI: {ex.Message}\n{ex.StackTrace}");
                MessageBox.Show($"データの表示中にエラーが発生しました: {ex.Message}", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
            }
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

        private static void RestoreProjectSelectionAsMainWindow(MOSExcelMogiApp.MainWindow mainWindow)
        {
            if (mainWindow == null)
                return;
            Application.Current.MainWindow = mainWindow;
            mainWindow.Show();
            mainWindow.WindowState = WindowState.Normal;
            mainWindow.Activate();
            mainWindow.Focus();
        }

        private void CloseLeftoverExamWindows()
        {
            try
            {
                var windowsToClose = new List<Window>();
                foreach (Window window in Application.Current.Windows)
                {
                    if (window == null || ReferenceEquals(window, this))
                        continue;
                    string name = window.GetType().Name;
                    if (name == "AppBarWindow" || name == "UiTestAppBarWindow" || name == "ReviewPageWindow")
                        windowsToClose.Add(window);
                }

                foreach (var window in windowsToClose)
                {
                    System.Diagnostics.Debug.WriteLine($"[ResultWindow] Closing leftover window: {window.GetType().Name}");
                    try { window.Close(); } catch { }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[ResultWindow] Error closing leftover windows: {ex.Message}");
            }
        }

        /// <summary>
        /// 結果終了時の掃除（一度だけ）。採点ログは OnEndRequested、通常は Main 復帰＋試験 UI クローズ。
        /// </summary>
        private void EnsureExitCleanup()
        {
            if (_exitCleanupDone)
                return;
            _exitCleanupDone = true;

            if (_fromScoringLog)
            {
                RequestExitCleanup();
                return;
            }

            try
            {
                MOSExcelMogiApp.MainWindow mainWindow = null;
                try
                {
                    mainWindow = Application.Current.Windows.OfType<MOSExcelMogiApp.MainWindow>().FirstOrDefault();
                    if (mainWindow == null)
                    {
                        System.Diagnostics.Debug.WriteLine("[ResultWindow] Creating new MainWindow");
                        mainWindow = new MOSExcelMogiApp.MainWindow();
                    }
                    else
                    {
                        System.Diagnostics.Debug.WriteLine("[ResultWindow] Resetting MainViewModel state");
                        var viewModel = mainWindow.DataContext as Ui.ViewModels.MainViewModel;
                        if (viewModel != null)
                        {
                            viewModel.IsExcelOverlayVisible = false;
                            viewModel.CurrentProject = null;
                            viewModel.ResultMessage = "";
                            viewModel.EnableProjectSelection();
                        }
                    }

                    RestoreProjectSelectionAsMainWindow(mainWindow);
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"[ResultWindow] Error showing MainWindow: {ex.Message}");
                    try
                    {
                        mainWindow = new MOSExcelMogiApp.MainWindow();
                        RestoreProjectSelectionAsMainWindow(mainWindow);
                    }
                    catch (Exception ex2)
                    {
                        System.Diagnostics.Debug.WriteLine($"[ResultWindow] Error creating new MainWindow: {ex2.Message}");
                    }
                }

                CloseLeftoverExamWindows();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[ResultWindow] EnsureExitCleanup: " + ex.Message);
            }
        }

        private async void EndButton_Click(object sender, RoutedEventArgs e)
        {
            System.Diagnostics.Debug.WriteLine("[ResultWindow] EndButton_Click called");

            if (_fromScoringLog)
            {
                Close();
                return;
            }
            
            // 待機メッセージウィンドウを作成
            Window waitWindow = null;
            
            try
            {
                // 待機メッセージを表示
                waitWindow = new Window
                {
                    Title = "画面切替中",
                    Width = 300,
                    Height = 120,
                    WindowStyle = WindowStyle.None,
                    WindowStartupLocation = WindowStartupLocation.CenterScreen,
                    Owner = this,
                    ShowInTaskbar = false,
                    ResizeMode = ResizeMode.NoResize,
                    Background = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Colors.White),
                    BorderBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(30, 64, 175)),
                    BorderThickness = new Thickness(2)
                };
                
                var stackPanel = new System.Windows.Controls.StackPanel
                {
                    Margin = new Thickness(20),
                    HorizontalAlignment = HorizontalAlignment.Center,
                    VerticalAlignment = VerticalAlignment.Center
                };
                
                var textBlock = new System.Windows.Controls.TextBlock
                {
                    Text = "画面を切り替えています...",
                    FontSize = 16,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    Margin = new Thickness(0, 0, 0, 10),
                    Foreground = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(30, 64, 175))
                };
                
                var progressBar = new System.Windows.Controls.ProgressBar
                {
                    IsIndeterminate = true,
                    Height = 20,
                    Width = 250
                };
                
                stackPanel.Children.Add(textBlock);
                stackPanel.Children.Add(progressBar);
                waitWindow.Content = stackPanel;
                waitWindow.Show();
                
                // UI更新の機会を与える
                await Task.Delay(100);

                await Dispatcher.InvokeAsync(() => EnsureExitCleanup(), DispatcherPriority.Normal);
                await Task.Delay(300);
                
                // 待機メッセージウィンドウを閉じる
                if (waitWindow != null)
                {
                    waitWindow.Close();
                    waitWindow = null;
                }
                
                // 結果画面を閉じる（Closing でも EnsureExitCleanup するが二重実行は抑止済み）
                System.Diagnostics.Debug.WriteLine("[ResultWindow] Closing ResultWindow");
                this.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[ResultWindow] Error in EndButton_Click: {ex.Message}\n{ex.StackTrace}");
                
                // 待機メッセージウィンドウを閉じる
                if (waitWindow != null)
                {
                    try { waitWindow.Close(); } catch { }
                }
                
                // エラーが発生した場合でも、ResultWindowを閉じる
                try
                {
                    this.Close();
                }
                catch { }
            }
        }

        private async void CloseButton_Click(object sender, RoutedEventArgs e)
        {
            System.Diagnostics.Debug.WriteLine("[ResultWindow] CloseButton_Click called");

            if (_fromScoringLog)
            {
                Close();
                return;
            }
            
            // 待機メッセージウィンドウを作成
            Window waitWindow = null;
            
            try
            {
                // 待機メッセージを表示
                waitWindow = new Window
                {
                    Title = "画面切替中",
                    Width = 300,
                    Height = 120,
                    WindowStyle = WindowStyle.None,
                    WindowStartupLocation = WindowStartupLocation.CenterScreen,
                    Owner = this,
                    ShowInTaskbar = false,
                    ResizeMode = ResizeMode.NoResize,
                    Background = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Colors.White),
                    BorderBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(30, 64, 175)),
                    BorderThickness = new Thickness(2)
                };
                
                var stackPanel = new System.Windows.Controls.StackPanel
                {
                    Margin = new Thickness(20),
                    HorizontalAlignment = HorizontalAlignment.Center,
                    VerticalAlignment = VerticalAlignment.Center
                };
                
                var textBlock = new System.Windows.Controls.TextBlock
                {
                    Text = "画面を切り替えています...",
                    FontSize = 16,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    Margin = new Thickness(0, 0, 0, 10),
                    Foreground = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(30, 64, 175))
                };
                
                var progressBar = new System.Windows.Controls.ProgressBar
                {
                    IsIndeterminate = true,
                    Height = 20,
                    Width = 250
                };
                
                stackPanel.Children.Add(textBlock);
                stackPanel.Children.Add(progressBar);
                waitWindow.Content = stackPanel;
                waitWindow.Show();
                
                // UI更新の機会を与える
                await Task.Delay(100);

                await Dispatcher.InvokeAsync(() => EnsureExitCleanup(), DispatcherPriority.Normal);
                await Task.Delay(300);
                
                // 待機メッセージウィンドウを閉じる
                if (waitWindow != null)
                {
                    waitWindow.Close();
                    waitWindow = null;
                }
                
                System.Diagnostics.Debug.WriteLine("[ResultWindow] Closing ResultWindow");
                this.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[ResultWindow] Error in CloseButton_Click: {ex.Message}\n{ex.StackTrace}");
                
                // 待機メッセージウィンドウを閉じる
                if (waitWindow != null)
                {
                    try { waitWindow.Close(); } catch { }
                }
                
                // エラーが発生した場合でも、ResultWindowを閉じる
                try
                {
                    this.Close();
                }
                catch { }
            }
        }

        private void Header_MouseDown(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            if (e.ChangedButton == System.Windows.Input.MouseButton.Left)
            {
                this.DragMove();
            }
        }

        private void ShowWrongOnlyButton_Click(object sender, RoutedEventArgs e)
        {
            _showingWrongOnly = !_showingWrongOnly;
            ApplyWrongOnlyFilter();
        }

        private void ApplyWrongOnlyFilter()
        {
            if (_showingWrongOnly)
            {
                ProjectsItemsControl.ItemsSource = FilterWrongTasks(_allProjects);
                ShowWrongOnlyButton.Content = "全て表示";
                ShowWrongOnlyButton.Background = new SolidColorBrush(Color.FromRgb(30, 64, 175));
            }
            else
            {
                ProjectsItemsControl.ItemsSource = _allProjects;
                ShowWrongOnlyButton.Content = "間違えた問題のみ表示";
                ShowWrongOnlyButton.Background = new SolidColorBrush(Color.FromRgb(220, 38, 38));
            }
        }

        private List<ResultProjectInfo> FilterWrongTasks(List<ResultProjectInfo> projects)
        {
            if (projects == null) return new List<ResultProjectInfo>();
            
            var filteredProjects = new List<ResultProjectInfo>();
            
            foreach (var project in projects)
            {
                var wrongTasks = project.Tasks?.Where(t => t.ResultMark == "×").ToList();
                
                // ×のタスクがある場合のみプロジェクトを追加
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

        private string PriorityBadgeFor(int projectId, int taskId)
        {
            if (!_isVariantMode)
                return string.Empty;
            return VariantPriorityLookup.GetBadgeText(_variantSetNo, projectId, taskId);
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

        private const int PassingScoreThreshold = 700;

        private void UpdateTotalScoreDisplay(Dictionary<int, List<bool>> results)
        {
            if (TotalScorePanel == null || TotalScoreTextBlock == null)
            {
                UpdateDispositionSummaryDisplay(results);
                return;
            }

            if (PassingRangeBadge != null)
                PassingRangeBadge.Visibility = Visibility.Collapsed;

            if (!_isVariantMode)
            {
                TotalScorePanel.Visibility = Visibility.Collapsed;
                if (LostPointsTextBlock != null)
                    LostPointsTextBlock.Visibility = Visibility.Collapsed;
                UpdateDispositionSummaryDisplay(results);
                return;
            }

            TotalScorePanel.Visibility = Visibility.Visible;
            bool showPracticeTotal = HasAllVariantProjects(results);
            if (TotalScoreLabel != null)
                TotalScoreLabel.Visibility = showPracticeTotal ? Visibility.Visible : Visibility.Collapsed;
            TotalScoreTextBlock.Visibility = showPracticeTotal ? Visibility.Visible : Visibility.Collapsed;

            if (showPracticeTotal)
            {
                if (PracticeScoreClient.TryCompute(VariantExam.FlattenResults(results), out int total, out string error))
                {
                    TotalScoreTextBlock.Text = $"{total}点/1000点";
                    if (PassingRangeBadge != null && total >= PassingScoreThreshold)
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

            UpdateLostPointsDisplay(results);
            UpdateDispositionSummaryDisplay(results);
        }

        /// <summary>全プロジェクト採点時だけ 1000 点満点の総合点を出す（一部採点は未採点を不正解扱いするため）。</summary>
        private static bool HasAllVariantProjects(Dictionary<int, List<bool>> results)
        {
            var expected = VariantProblemWorkbook.GetProjectIds();
            if (expected == null || expected.Count == 0 || results == null)
                return false;

            foreach (int projectId in expected)
            {
                if (!results.ContainsKey(projectId))
                    return false;
            }

            return true;
        }

        private void UpdateLostPointsDisplay(Dictionary<int, List<bool>> results)
        {
            if (LostPointsTextBlock == null)
                return;

            if (!TaskReviewState.ShowLostPoints(_isVariantMode))
            {
                LostPointsTextBlock.Visibility = Visibility.Collapsed;
                return;
            }

            int completedWrongCount = TaskReviewState.CountCompletedWrong(results, _completedStates);
            string message = TaskReviewState.FormatLostPointsMessage(completedWrongCount);
            if (string.IsNullOrEmpty(message))
            {
                LostPointsTextBlock.Visibility = Visibility.Collapsed;
                return;
            }

            LostPointsTextBlock.Text = message;
            LostPointsTextBlock.Visibility = Visibility.Visible;
        }

        private void UpdateDispositionSummaryDisplay(Dictionary<int, List<bool>> results)
        {
            TaskReviewState.CountDispositions(
                results,
                _completedStates,
                _flaggedStates,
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

        private string FailReasonFor(int projectId, int taskId)
        {
            if (_isVariantMode)
                return "";
            return MOSExcelMogiApp.Models.ExamResultStorage.GetFailReason(_resultScope, projectId, taskId);
        }

        private void FailReason_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            e.Handled = true;
            if (sender is FrameworkElement element && element.DataContext is ResultTaskInfo taskInfo && taskInfo.HasFailReason)
                ScoreReasonWindow.Show(this, taskInfo.TaskId, taskInfo.FailReason);
        }

        private static bool IsFailReasonClick(MouseButtonEventArgs e)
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

        private async void TaskRow_MouseDown(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            if (IsFailReasonClick(e))
                return;

            if (sender is FrameworkElement element && element.DataContext is ResultTaskInfo taskInfo)
            {
                if (taskInfo.ProjectId > 0 && taskInfo.TaskId > 0)
                {
                    try
                    {
                        // 採点ログ起点: MainWindow 側で AppBar / モード / ファイルオープンを一括処理
                        if (OnNavigateToTask != null)
                        {
                            await Task.Delay(50);
                            OnNavigateToTask(taskInfo.ProjectId, taskInfo.TaskId);
                            this.Hide();
                            return;
                        }

                        // AppBarWindowを確実に表示してからNavigateToTaskを呼び出す
                        var appBarWindow = Application.Current.Windows.OfType<AppBarWindow>().FirstOrDefault();
                        
                        // AppBarWindowが存在しない、または閉じられている場合は新しく作成
                        if (appBarWindow == null || !appBarWindow.IsLoaded)
                        {
                            
                            // MainWindowからViewModelを取得
                            var mainWindow = Application.Current.Windows.OfType<MainWindow>().FirstOrDefault();
                            if (mainWindow == null)
                            {
                                mainWindow = new MainWindow();
                                Application.Current.MainWindow = mainWindow;
                            }
                            
                            var viewModel = mainWindow.DataContext as Ui.ViewModels.MainViewModel;
                            if (viewModel == null)
                            {
                                MessageBox.Show("ViewModelが見つかりませんでした。", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                                return;
                            }
                            
                            // 新しいAppBarWindowを作成
                            appBarWindow = new AppBarWindow(viewModel);
                        }

                        // 結果画面からの復習時は採点ボタンを強制表示
                        if (appBarWindow.DataContext is Ui.ViewModels.MainViewModel vm)
                        {
                            vm.ShowScoreButton = true;
                        }
                        
                        // 結果画面から来たことを記録
                        appBarWindow.SetFromResultWindow(true);
                        appBarWindow.SetResultWindow(this);
                        appBarWindow.PrepareResultRetry(taskInfo.ProjectId, taskInfo.TaskId, taskInfo.ResultMark == "×");
                        
                        // AppBarWindowを表示
                        if (!appBarWindow.IsVisible)
                        {
                            appBarWindow.Show();
                        }
                        appBarWindow.Activate();
                        
                        // UI更新の機会を与える
                        await Task.Delay(50);
                        // 重要: 表示しているAppBarWindowインスタンスに対して直接ナビゲートする
                        // （OnNavigateToTask は古いAppBarWindowのデリゲートを保持している可能性があるため）
                        var gid = taskInfo.GroupId > 0 ? taskInfo.GroupId : _groupId;
                        appBarWindow.NavigateToTask(taskInfo.ProjectId, taskInfo.TaskId, gid);
                        
                        // NavigateToTaskの処理が完了するまで少し待つ
                        await Task.Delay(100);
                        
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

        private void RequestExitCleanup()
        {
            var handler = OnEndRequested;
            OnEndRequested = null;
            handler?.Invoke();
        }

        /// <summary>結果一覧のコールバックから、×のタスクへ戻るときだけ再挑戦番号を予約する。</summary>
        public void PrepareAppBarForResultRetry(AppBarWindow appBar, int projectId, int taskId)
        {
            if (appBar == null)
                return;
            appBar.PrepareResultRetry(projectId, taskId, IsTaskCurrentlyWrong(projectId, taskId));
        }

        private bool IsTaskCurrentlyWrong(int projectId, int taskId)
        {
            Dictionary<int, List<bool>> results = _allProjectResults;
            if (!_fromScoringLog)
            {
                var stored = MOSExcelMogiApp.Models.ExamResultStorage.GetAllResults(_resultScope);
                if (stored != null && stored.Count > 0)
                    results = stored;
            }
            if (results == null || !results.TryGetValue(projectId, out var list) || list == null)
                return false;
            int index = taskId - 1;
            if (index < 0 || index >= list.Count)
                return false;
            return !list[index];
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
        public int GroupId { get; set; }
        public int ProjectId { get; set; }
        public int TaskId { get; set; }
        public string ResultMark { get; set; }
        public string FailReason { get; set; }
        public bool HasFailReason => !string.IsNullOrEmpty(FailReason);
        public Brush ResultColor { get; set; }
        public string PriorityBadgeText { get; set; }
        public bool HasPriorityBadge => !string.IsNullOrEmpty(PriorityBadgeText);
        public Brush PriorityBadgeBackground { get; set; }
        public Brush PriorityBadgeForeground { get; set; }
        public bool ShowDispositionColumns { get; set; }
        public bool IsCompleted { get; set; }
        public bool IsFlagged { get; set; }
        public bool IsCompletedAndWrong { get; set; }
    }

    // JSON デシリアライズ用のクラス
    public class ProjectData
    {
        public List<ProjectInfo> Projects { get; set; }
    }

    public class ProjectInfo
    {
        public int ProjectId { get; set; }
        public List<TaskInfo> Tasks { get; set; }
    }

    public class TaskInfo
    {
        public int TaskId { get; set; }
        public string Description { get; set; }
    }
}
