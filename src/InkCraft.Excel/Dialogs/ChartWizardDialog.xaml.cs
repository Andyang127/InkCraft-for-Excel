using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using InkCraft.Core.Wizard;

namespace InkCraft.Excel.Dialogs;

public partial class ChartWizardDialog : Window
{
    private readonly IReadOnlyList<DecisionGoal> _goals;
    private readonly SelectionProfile _selectionProfile;
    private IReadOnlyList<DecisionBranch> _currentBranches = Array.Empty<DecisionBranch>();
    private IReadOnlyList<ChartRecommendation> _currentCharts = Array.Empty<ChartRecommendation>();

    public string? SelectedChartKey { get; private set; }
    public string? SelectedChartName { get; private set; }
    public string SelectedAction { get; private set; } = "create"; // "create" | "insertSample"

    public ChartWizardDialog(SelectionProfile? selectionProfile = null)
    {
        InitializeComponent();
        _selectionProfile = selectionProfile ?? new SelectionProfile();
        _goals = DecisionTreeEngine.GetGoals();

        SelectionInfoText.Text = _selectionProfile.FormatSummary();
        if (_selectionProfile.HasSelection)
        {
            SelectionInfoBar.Background = (Brush)FindResource("WinUiSuccessBgBrush");
            SelectionInfoText.Foreground = (Brush)FindResource("WinUiSuccessTextBrush");
        }

        foreach (var g in _goals)
        {
            GoalList.Items.Add(g.Label);
        }
        if (GoalList.Items.Count > 0)
        {
            GoalList.SelectedIndex = 0;
        }
    }

    private void SearchBox_TextChanged(object sender, TextChangedEventArgs e)
    {
        var q = SearchBox.Text?.Trim() ?? string.Empty;
        ClearSearchBtn.Visibility = string.IsNullOrEmpty(q) ? Visibility.Collapsed : Visibility.Visible;
        if (string.IsNullOrEmpty(q))
        {
            BranchHeaderText.Text = "2. 数据与业务场景";
            BranchList.IsEnabled = true;
            if (GoalList.SelectedIndex >= 0) PopulateBranches(GoalList.SelectedIndex);
            return;
        }

        BranchHeaderText.Text = "检索模式（按名称与别名匹配）";
        BranchList.IsEnabled = false;
        var hits = DecisionTreeEngine.Search(q);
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
        if (!string.IsNullOrWhiteSpace(SearchBox.Text)) return;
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
            DetailSummary.Text = "请尝试其他关键词或从左侧选择分析目的。";
            DetailColumns.Text = string.Empty;
            DetailMatchHint.Text = string.Empty;
            DetailActionHint.Text = string.Empty;
            DetailIcon.Source = null;
            MatchBadge.Visibility = Visibility.Collapsed;
            SampleTableGrid.Children.Clear();
            CreateBtn.IsEnabled = false;
            InsertSampleBtn.IsEnabled = false;
            return;
        }

        DetailTitle.Text = rec.Name;
        DetailAliases.Text = rec.Aliases.Count > 0 ? $"常见称谓：{string.Join(" · ", rec.Aliases)}" : (rec.CanCreateDirectly ? "墨语内置引擎支持" : "表格原生图表");
        DetailSummary.Text = string.IsNullOrWhiteSpace(rec.Summary) ? rec.ActionHint : rec.Summary;
        DetailColumns.Text = rec.RequiredColumnsHint;
        DetailActionHint.Text = rec.ActionHint;
        DetailIcon.Source = LoadChartIcon(rec.Key);

        var match = DecisionTreeEngine.EvaluateSelectionMatch(rec.Key, _selectionProfile);
        MatchBadge.Visibility = Visibility.Visible;
        MatchBadgeText.Text = rec.CanCreateDirectly ? match.BadgeText : "原生插入";
        MatchBadge.Background = rec.CanCreateDirectly && match.IsCompatible
            ? (Brush)FindResource("WinUiSuccessBgBrush")
            : (Brush)FindResource("WinUiAccentTintBrush");
        MatchBadgeText.Foreground = rec.CanCreateDirectly && match.IsCompatible
            ? (Brush)FindResource("WinUiSuccessTextBrush")
            : (Brush)FindResource("WinUiAccentPressedBrush");
        DetailMatchHint.Text = match.DetailHint;

        RenderSampleTable(rec.SampleTable);

        CreateBtn.IsEnabled = rec.CanCreateDirectly;
        CreateBtn.Content = rec.CanCreateDirectly ? $"生成「{rec.Name}」" : "请使用表格原生插入";
        InsertSampleBtn.IsEnabled = rec.SampleTable.Count >= 2;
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

    private static BitmapImage? LoadChartIcon(string chartKey)
    {
        try
        {
            var asm = Assembly.GetExecutingAssembly();
            var resName = $"InkCraft.Excel.Icons.{chartKey.ToLowerInvariant()}.png";
            using var stream = asm.GetManifestResourceStream(resName)
                ?? asm.GetManifestResourceStream("InkCraft.Excel.Icons.wizard.png");
            if (stream == null) return null;
            var bmp = new BitmapImage();
            bmp.BeginInit();
            bmp.CacheOption = BitmapCacheOption.OnLoad;
            bmp.StreamSource = stream;
            bmp.EndInit();
            bmp.Freeze();
            return bmp;
        }
        catch
        {
            return null;
        }
    }

    private void CreateBtn_Click(object sender, RoutedEventArgs e)
    {
        var idx = ChartList.SelectedIndex;
        if (idx < 0 || idx >= _currentCharts.Count) return;
        var rec = _currentCharts[idx];
        if (!rec.CanCreateDirectly) return;

        SelectedChartKey = rec.Key;
        SelectedChartName = rec.Name;
        SelectedAction = "create";
        DialogResult = true;
        Close();
    }

    private void InsertSampleBtn_Click(object sender, RoutedEventArgs e)
    {
        var idx = ChartList.SelectedIndex;
        if (idx < 0 || idx >= _currentCharts.Count) return;
        var rec = _currentCharts[idx];
        if (rec.SampleTable.Count < 2) return;

        SelectedChartKey = rec.Key;
        SelectedChartName = rec.Name;
        SelectedAction = "insertSample";
        DialogResult = true;
        Close();
    }

    private void CancelBtn_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }
}
