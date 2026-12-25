using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using InkCraft.Core.Wizard;
using InkCraft.Excel.UI;

namespace InkCraft.Excel.Dialogs;

public partial class ChartWizardDialog : Window
{
    private readonly IReadOnlyList<DecisionGoal> _goals;
    private readonly SelectionProfile _selectionProfile;
    private IReadOnlyList<DecisionBranch> _currentBranches = Array.Empty<DecisionBranch>();
    private IReadOnlyList<ChartRecommendation> _currentCharts = Array.Empty<ChartRecommendation>();

    public string? SelectedChartKey { get; private set; }
    public string? SelectedChartName { get; private set; }
    public string SelectedAction { get; private set; } = "create"; // "create" | "insertSample" | "insertSampleAndCreate"

    public ChartWizardDialog(SelectionProfile? selectionProfile = null)
    {
        InitializeComponent();
        Win11WindowChrome.Apply(this, resizable: true, closeOnEscape: true);

        _selectionProfile = selectionProfile ?? new SelectionProfile();
        _goals = DecisionTreeEngine.GetGoals();

        SelectionInfoText.Text = _selectionProfile.FormatSummary();
        if (_selectionProfile.HasSelection)
        {
            SelectionInfoBar.Background = (Brush)FindResource("WinUiSuccessBgBrush");
            SelectionInfoText.Foreground = (Brush)FindResource("WinUiSuccessTextBrush");
        }

        var compatibleCount = GetCompatibleCharts().Count;
        FilterMatchRadio.Content = _selectionProfile.HasSelection
            ? $"仅看兼容当前选区 ({compatibleCount})"
            : "仅看兼容当前选区";
        FilterMatchRadio.IsEnabled = _selectionProfile.HasSelection && compatibleCount > 0;

        foreach (var g in _goals)
        {
            GoalList.Items.Add(g.Label);
        }
        if (GoalList.Items.Count > 0)
        {
            GoalList.SelectedIndex = 0;
        }
    }

    private List<ChartRecommendation> GetCompatibleCharts()
    {
        if (!_selectionProfile.HasSelection) return new List<ChartRecommendation>();
        return DecisionTreeEngine.Search(string.Empty)
            .Where(c => c.CanCreateDirectly && DecisionTreeEngine.EvaluateSelectionMatch(c.Key, _selectionProfile).IsCompatible)
            .ToList();
    }

    private void FilterMode_Changed(object sender, RoutedEventArgs e)
    {
        if (GoalList == null || BranchList == null) return;
        if (FilterMatchRadio.IsChecked == true)
        {
            GoalList.IsEnabled = false;
            BranchList.IsEnabled = false;
            BranchHeaderText.Text = "已按当前选区自动筛选";
            var hits = GetCompatibleCharts();
            ChartListHeaderText.Text = $"兼容图表（{hits.Count} 款）";
            PopulateChartList(hits);
        }
        else
        {
            GoalList.IsEnabled = true;
            BranchList.IsEnabled = true;
            BranchHeaderText.Text = "2. 数据与业务场景";
            if (!string.IsNullOrWhiteSpace(SearchBox.Text))
            {
                ApplySearch(SearchBox.Text.Trim());
            }
            else if (GoalList.SelectedIndex >= 0)
            {
                PopulateBranches(GoalList.SelectedIndex);
            }
        }
    }

    private void SearchBox_TextChanged(object sender, TextChangedEventArgs e)
    {
        var q = SearchBox.Text?.Trim() ?? string.Empty;
        ClearSearchBtn.Visibility = string.IsNullOrEmpty(q) ? Visibility.Collapsed : Visibility.Visible;
        if (string.IsNullOrEmpty(q))
        {
            if (FilterMatchRadio.IsChecked == true)
            {
                FilterMode_Changed(sender, e);
            }
            else
            {
                BranchHeaderText.Text = "2. 数据与业务场景";
                BranchList.IsEnabled = true;
                if (GoalList.SelectedIndex >= 0) PopulateBranches(GoalList.SelectedIndex);
            }
            return;
        }
        ApplySearch(q);
    }

    private void ApplySearch(string q)
    {
        BranchHeaderText.Text = "检索模式（按名称与别名匹配）";
        BranchList.IsEnabled = false;
        var hits = DecisionTreeEngine.Search(q);
        if (FilterMatchRadio.IsChecked == true)
        {
            hits = hits.Where(c => c.CanCreateDirectly && DecisionTreeEngine.EvaluateSelectionMatch(c.Key, _selectionProfile).IsCompatible).ToList();
        }
        ChartListHeaderText.Text = $"匹配结果（{hits.Count} 项）";
        PopulateChartList(hits);
    }

    private void ClearSearchBtn_Click(object sender, RoutedEventArgs e)
    {
        SearchBox.Text = string.Empty;
        SearchBox.Focus();
    }

    private void GoalList_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (FilterMatchRadio.IsChecked == true || !string.IsNullOrWhiteSpace(SearchBox.Text)) return;
        PopulateBranches(GoalList.SelectedIndex);
    }

    private void PopulateBranches(int goalIdx)
    {
        BranchList.Items.Clear();
        ChartList.Items.Clear();
        if (goalIdx < 0 || goalIdx >= _goals.Count) return;

        _currentBranches = _goals[goalIdx].Branches;
        foreach (var b in _currentBranches)
        {
            BranchList.Items.Add(b.Condition);
        }
        if (BranchList.Items.Count > 0)
        {
            BranchList.SelectedIndex = 0;
        }
    }

    private void BranchList_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        var idx = BranchList.SelectedIndex;
        if (idx < 0 || idx >= _currentBranches.Count) return;
        ChartListHeaderText.Text = "3. 推荐图表";
        PopulateChartList(_currentBranches[idx].Charts);
    }

    private void PopulateChartList(IReadOnlyList<ChartRecommendation> charts)
    {
        _currentCharts = charts;
        ChartList.Items.Clear();

        foreach (var rec in charts)
        {
            var match = DecisionTreeEngine.EvaluateSelectionMatch(rec.Key, _selectionProfile);
            var row = new DockPanel { LastChildFill = true };

            var icon = LoadChartIcon(rec.Key);
            if (icon != null)
            {
                var img = new Image { Source = icon, Width = 20, Height = 20, Margin = new Thickness(0, 0, 8, 0) };
                RenderOptions.SetBitmapScalingMode(img, BitmapScalingMode.HighQuality);
                DockPanel.SetDock(img, Dock.Left);
                row.Children.Add(img);
            }

            if (rec.CanCreateDirectly && match.IsCompatible)
            {
                var badge = new Border
                {
                    Background = (Brush)FindResource("WinUiSuccessBgBrush"),
                    CornerRadius = new CornerRadius(8),
                    Padding = new Thickness(6, 1, 6, 1),
                    Margin = new Thickness(6, 0, 0, 0),
                    VerticalAlignment = VerticalAlignment.Center,
                    Child = new TextBlock
                    {
                        Text = "已匹配",
                        FontSize = 10,
                        FontWeight = FontWeights.SemiBold,
                        Foreground = (Brush)FindResource("WinUiSuccessTextBrush")
                    }
                };
                DockPanel.SetDock(badge, Dock.Right);
                row.Children.Add(badge);
            }

            var labelStack = new StackPanel { VerticalAlignment = VerticalAlignment.Center };
            labelStack.Children.Add(new TextBlock { Text = rec.Name, FontSize = 12.5 });
            if (rec.Aliases.Count > 0)
            {
                labelStack.Children.Add(new TextBlock
                {
                    Text = string.Join(" / ", rec.Aliases.Take(2)),
                    FontSize = 10.5,
                    Foreground = (Brush)FindResource("WinUiTextMutedBrush")
                });
            }
            row.Children.Add(labelStack);
            ChartList.Items.Add(row);
        }

        if (ChartList.Items.Count > 0)
        {
            ChartList.SelectedIndex = 0;
        }
        else
        {
            RenderDetail(null);
        }
    }

    private void ChartList_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        var idx = ChartList.SelectedIndex;
        RenderDetail(idx >= 0 && idx < _currentCharts.Count ? _currentCharts[idx] : null);
    }

    private void RenderDetail(ChartRecommendation? rec)
    {
        if (rec == null)
        {
            DetailTitle.Text = "未找到匹配图表";
            DetailAliases.Text = string.Empty;
            DetailSummary.Text = "请尝试其他关键词或切换回「按分析目的浏览」。";
            DetailColumns.Text = string.Empty;
            DetailMatchHint.Text = string.Empty;
            DetailActionHint.Text = string.Empty;
            DetailIcon.Source = null;
            SchematicPreviewHost.Content = null;
            MatchBadge.Visibility = Visibility.Collapsed;
            SampleTableGrid.Children.Clear();
            CreateBtn.IsEnabled = false;
            InsertSampleBtn.IsEnabled = false;
            InsertAndCreateBtn.IsEnabled = false;
            return;
        }

        DetailTitle.Text = rec.Name;
        DetailAliases.Text = rec.Aliases.Count > 0 ? $"常见称谓：{string.Join(" · ", rec.Aliases)}" : (rec.CanCreateDirectly ? "墨语内置引擎支持" : "表格原生图表");
        DetailSummary.Text = string.IsNullOrWhiteSpace(rec.Summary) ? rec.ActionHint : rec.Summary;
        DetailColumns.Text = rec.RequiredColumnsHint;
        DetailActionHint.Text = rec.ActionHint;
        DetailIcon.Source = LoadChartIcon(rec.Key);
        SchematicPreviewHost.Content = ChartSchematicPreview.Build(rec.Key);

        var match = DecisionTreeEngine.EvaluateSelectionMatch(rec.Key, _selectionProfile);
        MatchBadge.Visibility = Visibility.Visible;
        MatchBadgeText.Text = rec.CanCreateDirectly ? match.BadgeText : "原生插入";
        MatchBadge.Background = rec.CanCreateDirectly && match.IsCompatible
            ? (Brush)FindResource("WinUiSuccessBgBrush")
            : (Brush)FindResource("WinUiAccentTintBrush");
        MatchBadgeText.Foreground = rec.CanCreateDirectly && match.IsCompatible
            ? (Brush)FindResource("WinUiSuccessTextBrush")
            : (Brush)FindResource("WinUiAccentPressedBrush");
        DetailMatchHint.Text = rec.CanCreateDirectly
            ? match.DetailHint
            : "该图表为表格原生类型，可通过「插入 → 图表」创建后再使用墨语「原生增强 / 样式提纯」一键美化。";

        RenderSampleTable(rec.SampleTable);

        var hasSample = rec.SampleTable.Count >= 2;
        CreateBtn.IsEnabled = rec.CanCreateDirectly;
        CreateBtn.Content = rec.CanCreateDirectly ? $"生成「{rec.Name}」" : "请使用表格原生插入";
        InsertSampleBtn.IsEnabled = hasSample;
        InsertAndCreateBtn.IsEnabled = hasSample && rec.CanCreateDirectly;
    }

    private void RenderSampleTable(List<List<object>> rows)
    {
        SampleTableGrid.Children.Clear();
        SampleTableGrid.RowDefinitions.Clear();
        SampleTableGrid.ColumnDefinitions.Clear();
        if (rows.Count == 0) return;

        var takeRows = Math.Min(rows.Count, 5);
        var cols = rows[0].Count;
        for (var c = 0; c < cols; c++) SampleTableGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        for (var r = 0; r < takeRows; r++) SampleTableGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

        var headerBg = new SolidColorBrush(Color.FromRgb(0xEE, 0xF4, 0xFA));
        var zebraBg = new SolidColorBrush(Color.FromRgb(0xF9, 0xFB, 0xFD));
        var accentBorder = (Brush)FindResource("WinUiAccentBrush");
        var lightBorder = (Brush)FindResource("WinUiBorderBrush");
        var textPrimary = (Brush)FindResource("WinUiTextPrimaryBrush");
        var textSecondary = (Brush)FindResource("WinUiTextSecondaryBrush");

        for (var r = 0; r < takeRows; r++)
        {
            for (var c = 0; c < cols && c < rows[r].Count; c++)
            {
                var cell = new Border
                {
                    Background = r == 0 ? headerBg : (r % 2 == 0 ? zebraBg : Brushes.White),
                    BorderBrush = r == 0 ? accentBorder : lightBorder,
                    BorderThickness = r == 0 ? new Thickness(0, 0, 0, 1.5) : new Thickness(0, 0, 0, 0.75),
                    Padding = new Thickness(7, 4, 7, 4),
                    Child = new TextBlock
                    {
                        Text = Convert.ToString(rows[r][c]) ?? string.Empty,
                        FontSize = 11.5,
                        FontWeight = r == 0 ? FontWeights.SemiBold : FontWeights.Normal,
                        Foreground = r == 0 ? textPrimary : textSecondary,
                        TextTrimming = TextTrimming.CharacterEllipsis
                    }
                };
                Grid.SetRow(cell, r);
                Grid.SetColumn(cell, c);
                SampleTableGrid.Children.Add(cell);
            }
        }
    }

    private static BitmapImage? LoadChartIcon(string chartKey) =>
        Win11WindowChrome.LoadEmbeddedImage($"{chartKey.ToLowerInvariant()}.png")
        ?? Win11WindowChrome.LoadEmbeddedImage("wizard.png");

    private void CommitAction(string action, bool requireDirectCreate)
    {
        var idx = ChartList.SelectedIndex;
        if (idx < 0 || idx >= _currentCharts.Count) return;
        var rec = _currentCharts[idx];
        if (requireDirectCreate && !rec.CanCreateDirectly) return;
        if (action != "create" && rec.SampleTable.Count < 2) return;

        SelectedChartKey = rec.Key;
        SelectedChartName = rec.Name;
        SelectedAction = action;
        DialogResult = true;
        Close();
    }

    private void CreateBtn_Click(object sender, RoutedEventArgs e) => CommitAction("create", requireDirectCreate: true);
    private void InsertSampleBtn_Click(object sender, RoutedEventArgs e) => CommitAction("insertSample", requireDirectCreate: false);
    private void InsertAndCreateBtn_Click(object sender, RoutedEventArgs e) => CommitAction("insertSampleAndCreate", requireDirectCreate: true);

    private void CancelBtn_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }
}
