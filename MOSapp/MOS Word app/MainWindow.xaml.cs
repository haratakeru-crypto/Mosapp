using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using Libraries;
using MOS_Word_app.Views;

namespace MOS_Word_app
{
    /// <summary>
    /// MainWindow.xaml の相互作用ロジック
    /// </summary>
    public partial class MainWindow : Window
    {
        private MainViewModel _viewModel;
        private Views.UiTestAppBarWindow _appBarWindow;
        private bool _isExiting;

        /// <summary>タイマー無効化フラグ。デフォルトは一時停止（常時停止）。</summary>
        public static bool IsTimerDisabled { get; private set; } = true;

        public MainWindow()
        {
            InitializeComponent();

            _viewModel = new MainViewModel();
            DataContext = _viewModel;

            _viewModel.ShowAppBarRequested += OnShowAppBarRequested;
            _viewModel.HideMainWindowRequested += OnHideMainWindowRequested;
            _viewModel.ShowMainWindowRequested += OnShowMainWindowRequested;
            _viewModel.ExamEnded += OnExamEnded;

            ApplyExamineeTabState();
            MosPracticeClient.ExamineeStore.EnsureSessionWatch();
            Loaded += MainWindow_Loaded;
            Closing += MainWindow_Closing;
        }

        private void ApplyExamineeTabState()
        {
            ApplyIdConfirmTabHeader();
            ApplyCertiportNameDisplay();
            _viewModel.SelectedTabIndex = MosPracticeClient.ExamineeStore.IsRegistered
                ? MosPracticeClient.ExamineeStore.PracticeTabIndex
                : 0;
        }

        private void ApplyIdConfirmTabHeader()
        {
            if (IdConfirmationTab == null) return;
            IdConfirmationTab.Header = MosPracticeClient.ExamineeStore.IsCertiportVerified
                ? "ID確認 済"
                : "ID確認";
        }

        private void UniversityRegistration_Registered(object sender, EventArgs e)
        {
            _viewModel.SelectedTabIndex = MosPracticeClient.ExamineeStore.PracticeTabIndex;
        }

        private void UniversityRegistration_Deleted(object sender, EventArgs e)
        {
            WordTaskReviewStateStore.Discard();
            ScoringLogList?.Reload();
            IdConfirmation?.Reload();
            ApplyIdConfirmTabHeader();
            ApplyCertiportNameDisplay();
            _viewModel.SelectedTabIndex = 0;
        }

        private void IdConfirmation_Verified(object sender, EventArgs e)
        {
            ApplyIdConfirmTabHeader();
            ApplyCertiportNameDisplay();
        }

        private void IdConfirmation_NameCaptured(object sender, string name)
        {
            ApplyCertiportNameDisplay(name);
        }

        private void ApplyCertiportNameDisplay(string name = null)
        {
            if (CertiportNameDisplay == null) return;
            if (string.IsNullOrWhiteSpace(name) && MosPracticeClient.ExamineeStore.IsRegistered)
                name = MosPracticeClient.ExamineeStore.Load()?.CertiportDisplayName;
            if (string.IsNullOrWhiteSpace(name))
            {
                CertiportNameDisplay.Visibility = Visibility.Collapsed;
                return;
            }
            CertiportNameDisplay.Text = "Certiport: " + name;
            CertiportNameDisplay.Visibility = Visibility.Visible;
        }

        private void VariantPlaceholderButton_Click(object sender, RoutedEventArgs e)
        {
            _viewModel.ResultMessage = "類題は後から接続します";
        }

        private void ScoringLog_EntryClicked(object sender, MosPracticeClient.ScoringLogEntry entry)
        {
            if (entry == null) return;
            var window = new Views.ResultWindow(
                entry.ProjectResults,
                entry.GroupId,
                true,
                entry.IsVariantMode,
                completedStates: entry.GetCompletedStates(),
                flaggedStates: entry.GetFlaggedStates());
            window.Owner = this;
            window.WindowStartupLocation = WindowStartupLocation.CenterOwner;
            window.OnNavigateToTask = (projectId, taskId) =>
                NavigateFromScoringLogResult(window, entry, projectId, taskId);
            window.Show();
        }

        /// <summary>
        /// 採点ログの結果画面からタスク選択時: AppBar を用意し、該当 Project の Word を開いて操作可能にする。
        /// </summary>
        private void NavigateFromScoringLogResult(
            Views.ResultWindow resultWindow,
            MosPracticeClient.ScoringLogEntry entry,
            int projectId,
            int taskId)
        {
            if (entry == null || projectId <= 0 || taskId <= 0)
                return;

            var appBar = EnsureAppBarForScoringLog(entry.GroupId, entry.IsVariantMode, projectId);
            if (appBar == null)
                return;

            appBar.Show();
            appBar.Activate();
            if (resultWindow != null)
                appBar.SetReturnToResultMode(resultWindow);

            var wrongKeys = BuildWrongTaskKeysFromResults(entry.ProjectResults);
            appBar.SetInitialWrongTaskKeys(wrongKeys);
            appBar.TryEnqueueRetryTask(projectId, taskId);
            appBar.NavigateToTask(projectId, taskId);
            appBar.ApplyExamWindowLayout();

            Hide();
        }

        private Views.UiTestAppBarWindow EnsureAppBarForScoringLog(int groupId, bool isVariantMode, int projectId)
        {
            if (_appBarWindow != null && _appBarWindow.IsLoaded)
            {
                _appBarWindow.BindToExamSession(
                    projectId,
                    groupId,
                    isVariantMode,
                    showScoreButton: true);
                return _appBarWindow;
            }

            _appBarWindow = new Views.UiTestAppBarWindow(
                projectId,
                groupId,
                showScoreButton: true,
                showPauseButton: false,
                isVariantMode: isVariantMode,
                viewModel: _viewModel);
            _appBarWindow.Closed += OnAppBarWindowClosed;
            return _appBarWindow;
        }

        private static List<string> BuildWrongTaskKeysFromResults(Dictionary<int, List<bool>> projectResults)
        {
            var keys = new List<string>();
            if (projectResults == null)
                return keys;

            foreach (var kv in projectResults)
            {
                var list = kv.Value;
                if (list == null)
                    continue;
                for (int i = 0; i < list.Count; i++)
                {
                    if (!list[i])
                        keys.Add($"{kv.Key}-{i + 1}");
                }
            }
            return keys;
        }

        private void MainWindow_Closing(object sender, System.ComponentModel.CancelEventArgs e)
        {
            if (_isExiting)
                return;

            var result = MessageBox.Show("アプリ自体を終了します。本当にいいですか？", "確認", MessageBoxButton.YesNo, MessageBoxImage.Question);
            if (result != MessageBoxResult.Yes)
            {
                e.Cancel = true;
                return;
            }

            _isExiting = true;
            try
            {
                Cursor = Cursors.Wait;
                CloseAppBarForExit();
                CloseLeftoverReviewPages();
                WordApplicationManager.CloseWordApplicationForAppExit();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[MainWindow] Exit cleanup: " + ex.Message);
            }
            finally
            {
                Cursor = Cursors.Arrow;
            }
        }

        /// <summary>終了時に AppBar を閉じる（Closed で MainWindow を再表示しない）。</summary>
        private void CloseAppBarForExit()
        {
            var bar = _appBarWindow;
            _appBarWindow = null;
            if (bar == null)
                return;

            try { bar.Closed -= OnAppBarWindowClosed; } catch { /* ignore */ }
            try { bar.Close(); } catch { /* ignore */ }
        }

        private static void CloseLeftoverReviewPages()
        {
            foreach (var review in Application.Current.Windows.OfType<Views.ReviewPageWindow>().ToList())
            {
                try { review.Close(); } catch { /* ignore */ }
            }
        }

        private void OnShowAppBarRequested(object sender, EventArgs e)
        {
            var project = _viewModel.CurrentProject;
            if (project == null)
                return;

            bool createdNew = false;
            if (_appBarWindow == null || !_appBarWindow.IsLoaded)
            {
                _appBarWindow = new Views.UiTestAppBarWindow(
                    project.ProjectId,
                    project.GroupId,
                    _viewModel.ShowScoreButton,
                    false,
                    _viewModel.IsVariantMode,
                    _viewModel);
                _appBarWindow.Closed += OnAppBarWindowClosed;
                createdNew = true;
                WordLifecycleDiag.Log(
                    "MainWindow.OnShowAppBarRequested",
                    $"created P{project.ProjectId} variant={_viewModel.IsVariantMode}");
            }
            else
            {
                // Excel と同様: 作り直さずセッションだけ差し替える（差し替え Close による誤 Quit を根絶）
                _appBarWindow.BindToExamSession(
                    project.ProjectId,
                    project.GroupId,
                    _viewModel.IsVariantMode,
                    showScoreButton: _viewModel.ShowScoreButton);
                WordLifecycleDiag.Log(
                    "MainWindow.OnShowAppBarRequested",
                    $"reused P{project.ProjectId} variant={_viewModel.IsVariantMode}");
            }

            if (_appBarWindow != null)
            {
                if (!_appBarWindow.IsVisible)
                    _appBarWindow.Show();
                if (!createdNew)
                    _appBarWindow.ResumeChromeTimers();
                _appBarWindow.ApplyExamWindowLayout();
            }
        }

        private void OnAppBarWindowClosed(object sender, EventArgs e)
        {
            bool isCurrent = ReferenceEquals(sender, _appBarWindow);
            if (!isCurrent)
                return;
            _appBarWindow = null;
            if (_isExiting)
                return;
            try
            {
                _viewModel?.EnableProjectSelection();
                this.Show();
                this.Activate();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine(
                    "[MainWindow] OnAppBarWindowClosed restore Main: " + ex);
            }
        }

        private void OnHideMainWindowRequested(object sender, EventArgs e)
        {
            this.Hide();
        }

        private void OnShowMainWindowRequested(object sender, EventArgs e)
        {
            _viewModel?.EnableProjectSelection();
            this.Show();
            this.Activate();
        }

        private void OnExamEnded(object sender, EventArgs e)
        {
            // AppBar は自身の ExamEnded 購読で Close する。参照クリアは Closed で行う。
        }

        private void ProjectResetButton_Click(object sender, RoutedEventArgs e)
        {
            if (_viewModel != null && _viewModel.IsBulkResetInProgress)
                return;

            var dialog = new BulkResetScopeDialog { Owner = this };
            if (dialog.ShowDialog() != true)
                return;

            WordBulkResetScope scope = dialog.SelectedScope;
            List<WordResetTarget> targets = _viewModel.GetBulkResetTargets(scope);
            if (targets.Count == 0)
            {
                MessageBox.Show(
                    "リセット対象のプロジェクトが見つかりませんでした。",
                    "エラー",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
                return;
            }

            RunBulkReset(scope, targets);
        }

        private void RunBulkReset(WordBulkResetScope scope, List<WordResetTarget> targets)
        {
            var waitWindow = new Window
            {
                Title = "リセット中",
                Width = 320,
                Height = 160,
                WindowStyle = WindowStyle.ToolWindow,
                WindowStartupLocation = WindowStartupLocation.CenterOwner,
                Owner = this,
                ShowInTaskbar = false,
                ResizeMode = ResizeMode.NoResize
            };

            var stackPanel = new StackPanel
            {
                Margin = new Thickness(20),
                HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Center
            };
            var textBlock = new TextBlock
            {
                Text = "リセット中です...",
                FontSize = 16,
                HorizontalAlignment = HorizontalAlignment.Center,
                TextAlignment = TextAlignment.Center,
                Margin = new Thickness(0, 0, 0, 10)
            };
            var progressBar = new ProgressBar
            {
                IsIndeterminate = true,
                Height = 20,
                Width = 250
            };
            stackPanel.Children.Add(textBlock);
            stackPanel.Children.Add(progressBar);
            waitWindow.Content = stackPanel;

            _viewModel.SetBulkResetInProgress(true);
            if (ProjectResetButton != null)
                ProjectResetButton.IsEnabled = false;
            waitWindow.Show();

            try
            {
                int groupId = _viewModel.CurrentGroupIdForReset;
                string closeProbePath = targets[0].WorkingPath;

                MainViewModel.CloseAllOpenWordDocuments();
                if (!string.IsNullOrEmpty(closeProbePath) && MainViewModel.IsWordFileLocked(closeProbePath))
                {
                    WordApplicationManager.CloseWordApplicationForAppExit();
                    Thread.Sleep(500);
                }
                else
                {
                    Thread.Sleep(300);
                }

                WordProjectResetHelper.UnblockResetReferenceFolders(
                    groupId,
                    WordBulkResetCoordinator.DefaultVariantSetNo,
                    scope == WordBulkResetScope.Textbook || scope == WordBulkResetScope.All,
                    scope == WordBulkResetScope.Variant || scope == WordBulkResetScope.All);

                WordBulkResetResult result = WordBulkResetCoordinator.CopyTargets(
                    targets,
                    progress =>
                    {
                        textBlock.Text = "リセット中です...\n" + progress;
                        Dispatcher.Invoke(() => { }, System.Windows.Threading.DispatcherPriority.Background);
                    });

                var uiTestBar = Application.Current.Windows.OfType<UiTestAppBarWindow>().FirstOrDefault();
                if (uiTestBar != null)
                {
                    uiTestBar.ClearAllProjectStates(
                        clearTextbook: scope == WordBulkResetScope.Textbook || scope == WordBulkResetScope.All,
                        clearVariant: scope == WordBulkResetScope.Variant || scope == WordBulkResetScope.All);
                }
                var appBar = Application.Current.Windows.OfType<AppBarWindow>().FirstOrDefault();
                if (appBar != null)
                    appBar.ClearAllProjectStates();

                waitWindow.Close();
                ShowBulkResetResult(scope, result);
                _viewModel.ResultMessage = result.TotalFail == 0
                    ? "すべてリセットしました。"
                    : "リセットが完了しました（一部失敗あり）。";
            }
            catch (Exception ex)
            {
                try { waitWindow.Close(); } catch { }
                System.Diagnostics.Debug.WriteLine("[RunBulkReset] " + ex.Message);
                MessageBox.Show(
                    $"プロジェクトリセット中にエラーが発生しました: {ex.Message}",
                    "エラー",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
                _viewModel.ResultMessage = $"リセット中にエラー: {ex.Message}";
            }
            finally
            {
                _viewModel.SetBulkResetInProgress(false);
                if (ProjectResetButton != null)
                    ProjectResetButton.IsEnabled = true;
            }
        }

        private static void ShowBulkResetResult(WordBulkResetScope scope, WordBulkResetResult result)
        {
            if (result.TotalFail == 0)
            {
                MessageBox.Show("すべてリセットしました", "完了", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            var message = new StringBuilder();
            message.AppendLine("リセットが完了しました。");
            message.AppendLine();
            if (scope == WordBulkResetScope.Textbook || scope == WordBulkResetScope.All)
                message.AppendLine($"演習 成功: {result.TextbookSuccess} / 失敗: {result.TextbookFail}");
            if (scope == WordBulkResetScope.Variant || scope == WordBulkResetScope.All)
                message.AppendLine($"類題 成功: {result.VariantSuccess} / 失敗: {result.VariantFail}");
            if (result.FailedProjects.Count > 0)
            {
                message.AppendLine();
                message.Append("失敗したプロジェクト: ");
                message.Append(string.Join(", ", result.FailedProjects));
            }

            MessageBox.Show(message.ToString(), "完了", MessageBoxButton.OK, MessageBoxImage.Warning);
        }

        protected override void OnClosed(EventArgs e)
        {
            if (_viewModel != null)
            {
                _viewModel.ShowAppBarRequested -= OnShowAppBarRequested;
                _viewModel.HideMainWindowRequested -= OnHideMainWindowRequested;
                _viewModel.ShowMainWindowRequested -= OnShowMainWindowRequested;
                _viewModel.ExamEnded -= OnExamEnded;
            }
            if (!_isExiting)
                CloseAppBarForExit();
            base.OnClosed(e);
        }

        private void MainWindow_Loaded(object sender, RoutedEventArgs e)
        {
            // 起動スプラッシュ（Topmost）閉鎖後に確認を出す
            Dispatcher.BeginInvoke(new Action(() =>
            {
                TryPromptStartupReset();
                TryAutoOpenProject();
            }), System.Windows.Threading.DispatcherPriority.ApplicationIdle);
        }

        private void TryPromptStartupReset()
        {
            if (!MosPracticeClient.StartupResetPrompt.Ask(this))
                return;

            if (_viewModel != null && _viewModel.IsBulkResetInProgress)
                return;

            List<WordResetTarget> targets = _viewModel.GetBulkResetTargets(WordBulkResetScope.All);
            if (targets.Count == 0)
            {
                MessageBox.Show(
                    "リセット対象のプロジェクトが見つかりませんでした。",
                    "エラー",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
                return;
            }

            RunBulkReset(WordBulkResetScope.All, targets);
        }

        private void TryAutoOpenProject()
        {
            if (!App.AutoOpenGroupId.HasValue || !App.AutoOpenProjectId.HasValue)
                return;

            int groupId = App.AutoOpenGroupId.Value;
            int projectId = App.AutoOpenProjectId.Value;
            App.ClearAutoOpen();

            var group = _viewModel.ProjectGroups?.FirstOrDefault(g => g.GroupId == groupId);
            var project = group?.Projects?.FirstOrDefault(p => p.ProjectId == projectId);
            if (project == null)
                return;

            if (_viewModel.OpenProjectCommand.CanExecute(project))
                _viewModel.OpenProjectCommand.Execute(project);
        }
    }
}
