using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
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

namespace MOS_PowerPoint_app
{
    /// <summary>
    /// MainWindow.xaml の相互作用ロジック
    /// </summary>
    public partial class MainWindow : Window
    {
        private MainViewModel _viewModel;
        private Views.UiTestAppBarWindow _appBarWindow;
        private bool _isExiting;

        // タイマー無効化フラグ（静的プロパティ）。デフォルトは一時停止。
        public static bool IsTimerDisabled { get; private set; } = true;

        public MainWindow()
        {
            try
            {
                InitializeComponent();

                _viewModel = new MainViewModel();
                DataContext = _viewModel;

                // ViewModelのイベントを購読
                _viewModel.ShowAppBarRequested += OnShowAppBarRequested;
                _viewModel.HideMainWindowRequested += OnHideMainWindowRequested;
                _viewModel.ShowMainWindowRequested += OnShowMainWindowRequested;
                _viewModel.ExamEnded += OnExamEnded;
                _viewModel.ScoreCompleted += OnScoreCompleted;

                ApplyExamineeTabState();
                MosPracticeClient.ExamineeStore.EnsureSessionWatch();
                Loaded += MainWindow_Loaded;
                Closing += MainWindow_Closing;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"MainWindowの初期化中にエラーが発生しました:\n\n{ex.Message}\n\nスタックトレース:\n{ex.StackTrace}",
                    "初期化エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                System.Diagnostics.Debug.WriteLine($"MainWindow初期化エラー: {ex}");
                throw;
            }
        }

        private void MainWindow_Loaded(object sender, RoutedEventArgs e)
        {
            Loaded -= MainWindow_Loaded;
            // 起動スプラッシュ（Topmost）閉鎖後に確認を出す
            Dispatcher.BeginInvoke(
                new Action(TryPromptStartupReset),
                System.Windows.Threading.DispatcherPriority.ApplicationIdle);
        }

        private void TryPromptStartupReset()
        {
            if (!MosPracticeClient.StartupResetPrompt.Ask(this))
                return;

            RunBulkReset(Libraries.PowerPointBulkResetScope.All);
        }

        private void ProjectResetButton_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new Views.BulkResetScopeDialog { Owner = this };
            if (dialog.ShowDialog() != true)
                return;

            RunBulkReset(dialog.SelectedScope);
        }

        private void RunBulkReset(Libraries.PowerPointBulkResetScope scope)
        {
            if (_viewModel == null)
                return;

            var targets = _viewModel.GetBulkResetTargets(scope);
            if (targets.Count == 0)
            {
                MessageBox.Show(
                    "リセット対象のプロジェクトが見つかりませんでした。",
                    "エラー",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
                return;
            }

            if (ProjectResetButton != null)
                ProjectResetButton.IsEnabled = false;
            try
            {
                Libraries.PowerPointBulkResetResult result = _viewModel.RunBulkReset(scope);
                try
                {
                    var appBar = System.Windows.Application.Current?.Windows
                        .OfType<Views.UiTestAppBarWindow>()
                        .FirstOrDefault();
                    appBar?.RefreshTaskReviewDisplayAfterBulkReset();
                }
                catch { }
                ShowBulkResetResult(scope, result);
                _viewModel.ResultMessage = result.TotalFail == 0
                    ? "すべてリセットしました。"
                    : "リセットが完了しました（一部失敗あり）。";
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"プロジェクトリセット中にエラーが発生しました: {ex.Message}",
                    "エラー",
                    MessageBoxButton.OK,
                    MessageBoxImage.Error);
            }
            finally
            {
                if (ProjectResetButton != null)
                    ProjectResetButton.IsEnabled = true;
            }
        }

        private static void ShowBulkResetResult(
            Libraries.PowerPointBulkResetScope scope,
            Libraries.PowerPointBulkResetResult result)
        {
            if (result.TotalFail == 0)
            {
                MessageBox.Show("すべてリセットしました", "完了", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            var message = new StringBuilder();
            message.AppendLine("リセットが完了しました。");
            message.AppendLine();
            if (scope == Libraries.PowerPointBulkResetScope.Textbook || scope == Libraries.PowerPointBulkResetScope.All)
                message.AppendLine($"演習 成功: {result.TextbookSuccess} / 失敗: {result.TextbookFail}");
            if (scope == Libraries.PowerPointBulkResetScope.Variant || scope == Libraries.PowerPointBulkResetScope.All)
                message.AppendLine($"類題 成功: {result.VariantSuccess} / 失敗: {result.VariantFail}");
            if (result.FailedProjects.Count > 0)
            {
                message.AppendLine();
                message.Append("失敗したプロジェクト: ");
                message.Append(string.Join(", ", result.FailedProjects));
            }

            MessageBox.Show(message.ToString(), "完了", MessageBoxButton.OK, MessageBoxImage.Warning);
        }

        private void ApplyExamineeTabState()
        {
            ApplyIdConfirmTabStyle();
            ApplyCertiportNameDisplay();
            _viewModel.SelectedTabIndex = MosPracticeClient.ExamineeStore.IsRegistered
                ? MosPracticeClient.ExamineeStore.PracticeTabIndex
                : 0;
        }

        private void ApplyIdConfirmTabStyle()
        {
            if (IdConfirmationTab == null) return;
            bool verified = MosPracticeClient.ExamineeStore.IsCertiportVerified;
            IdConfirmationTab.Header = verified ? "ID確認 済" : "ID確認";
            var pending = TryFindResource("IdConfirmPendingTabStyle") as Style;
            var done = TryFindResource("IdConfirmDoneTabStyle") as Style;
            if (verified)
            {
                if (done != null) IdConfirmationTab.Style = done;
            }
            else if (pending != null)
            {
                IdConfirmationTab.Style = pending;
            }
        }

        private void UniversityRegistration_Registered(object sender, EventArgs e)
        {
            _viewModel.SelectedTabIndex = MosPracticeClient.ExamineeStore.PracticeTabIndex;
        }

        private void UniversityRegistration_Deleted(object sender, EventArgs e)
        {
            PowerPointTaskReviewStateStore.Discard();
            ScoringLogList?.Reload();
            IdConfirmation?.Reload();
            ApplyIdConfirmTabStyle();
            ApplyCertiportNameDisplay();
            _viewModel.SelectedTabIndex = 0;
        }

        private void IdConfirmation_Verified(object sender, EventArgs e)
        {
            ApplyIdConfirmTabStyle();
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
                entry.GetCompletedStates(),
                entry.GetFlaggedStates(),
                null,
                entry.GroupId,
                entry.ProjectResults ?? new Dictionary<int, List<bool>>(),
                fromScoringLog: true,
                isVariantMode: entry.IsVariantMode);
            window.Owner = this;
            window.WindowStartupLocation = WindowStartupLocation.CenterOwner;
            window.OnNavigateToTask = (projectId, taskId) =>
                NavigateFromScoringLogResult(window, entry, projectId, taskId);
            window.OnEndRequested = ExitFromScoringLogResult;
            window.Show();
        }

        /// <summary>
        /// 採点ログ起点の結果画面終了時の追加フック（本体は ResultWindow.PerformExitCleanup）。
        /// </summary>
        private void ExitFromScoringLogResult()
        {
            // ResultWindow 側で skip-Quit / ClearExamSession / AppBar 片付けを行う。
            // ここでは参照だけ落とす。
            try
            {
                if (_appBarWindow != null)
                {
                    try { _appBarWindow.SetFromResultWindow(false); } catch { /* ignore */ }
                    try { _appBarWindow.SetResultWindow(null); } catch { /* ignore */ }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("[ExitFromScoringLogResult] " + ex.Message);
            }
        }

        /// <summary>
        /// 採点ログの結果画面からタスク選択時: AppBar を用意し、該当 Project の PowerPoint を開いて操作可能にする。
        /// </summary>
        private void NavigateFromScoringLogResult(
            Views.ResultWindow resultWindow,
            MosPracticeClient.ScoringLogEntry entry,
            int projectId,
            int taskId)
        {
            if (entry == null || projectId <= 0 || taskId <= 0)
                return;

            if (_viewModel != null && !_viewModel.WaitForPowerPointShutdownToCompleteBeforeOpeningProject())
            {
                System.Diagnostics.Debug.WriteLine(
                    "[MainWindow] NavigateFromScoringLogResult blocked by PowerPoint shutdown gate");
                return;
            }

            var appBar = EnsureAppBarForScoringLog(entry.GroupId, entry.IsVariantMode, projectId);
            if (appBar == null)
                return;

            appBar.Show();
            appBar.Activate();
            appBar.SetFromResultWindow(true);
            if (resultWindow != null)
                appBar.SetResultWindow(resultWindow);

            var wrongKeys = BuildWrongTaskKeysFromResults(entry.ProjectResults);
            appBar.SetInitialWrongTaskKeys(wrongKeys);
            appBar.TryPrepareRetryAttemptFromResult(projectId, taskId);
            appBar.NavigateToTask(projectId, taskId);

            Hide();
        }

        private Views.UiTestAppBarWindow EnsureAppBarForScoringLog(int groupId, bool isVariantMode, int projectId)
        {
            bool needRecreate =
                _appBarWindow == null ||
                !_appBarWindow.IsLoaded ||
                _appBarWindow.CurrentGroupId != groupId ||
                _appBarWindow.IsVariantMode != isVariantMode;

            if (!needRecreate)
                return _appBarWindow;

            var oldAppBar = _appBarWindow;
            _appBarWindow = new Views.UiTestAppBarWindow(
                projectId,
                groupId,
                showScoreButton: true,
                showPauseButton: false,
                onScoreClick: () => _viewModel?.ScoreCommand?.Execute(null),
                isVariantMode: isVariantMode,
                viewModel: _viewModel);
            _appBarWindow.Closed += OnAppBarWindowClosed;
            try { oldAppBar?.CloseReplacingWithNewAppBar(); } catch { /* ignore */ }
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
                PowerPointApplicationManager.ClosePowerPointApplicationForAppExit();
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

        private void OnShowAppBarRequested(object sender, EventArgs e)
        {
            if (_isExiting)
                return;

            var project = _viewModel.CurrentProject;
            if (project == null)
                return;

            bool needRecreate =
                _appBarWindow == null ||
                !_appBarWindow.IsLoaded ||
                _appBarWindow.CurrentProjectId != project.ProjectId ||
                _appBarWindow.CurrentGroupId != project.GroupId ||
                _appBarWindow.IsVariantMode != _viewModel.IsVariantMode;

            if (needRecreate)
            {
                var oldAppBar = _appBarWindow;
                _appBarWindow = new Views.UiTestAppBarWindow(project.ProjectId, project.GroupId, _viewModel.ShowScoreButton, false, () => _viewModel.ScoreCommand.Execute(null), _viewModel.IsVariantMode, _viewModel);
                _appBarWindow.Closed += OnAppBarWindowClosed;
                try { oldAppBar?.CloseReplacingWithNewAppBar(); } catch { /* ignore */ }
            }
            if (_appBarWindow != null)
            {
                _appBarWindow.Show();
            }
        }

        private void OnAppBarWindowClosed(object sender, EventArgs e)
        {
            if (!ReferenceEquals(sender, _appBarWindow))
                return;
            _appBarWindow = null;
            if (_isExiting)
                return;
            _viewModel?.EnableProjectSelection();
            this.Show();
            this.Activate();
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

        private void OnScoreCompleted(object sender, EventArgs e)
        {
            var results = _viewModel?.TaskResults;
            if (results == null || results.Count == 0)
                return;
            // その場採点オーバーレイを閉じる。解答済みはユーザー自己判定のため採点結果で上書きしない。
            if (_appBarWindow != null)
            {
                try { _appBarWindow.CloseInstantScoringOverlay(); }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"[OnScoreCompleted] CloseInstantScoringOverlay: {ex.Message}");
                }
            }
            if (_appBarWindow != null)
                _appBarWindow.ShowScoreResult(results);
            else
                Views.ScoreResultWindow.ShowResults(this, results);
        }

        protected override void OnClosed(EventArgs e)
        {
            // イベント購読を解除
            if (_viewModel != null)
            {
                _viewModel.ShowAppBarRequested -= OnShowAppBarRequested;
                _viewModel.HideMainWindowRequested -= OnHideMainWindowRequested;
                _viewModel.ShowMainWindowRequested -= OnShowMainWindowRequested;
                _viewModel.ExamEnded -= OnExamEnded;
                _viewModel.ScoreCompleted -= OnScoreCompleted;
            }

            if (!_isExiting)
                CloseAppBarForExit();

            base.OnClosed(e);
        }
    }
}
