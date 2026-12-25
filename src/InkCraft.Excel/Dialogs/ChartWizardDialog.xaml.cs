using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using InkCraft.Core.Wizard;

namespace InkCraft.Excel.Dialogs;

public partial class ChartWizardDialog : Window
{
    private readonly IReadOnlyList<DecisionGoal> _goals;
    private IReadOnlyList<DecisionBranch> _currentBranches = new List<DecisionBranch>();
    private IReadOnlyList<ChartRecommendation> _currentCharts = new List<ChartRecommendation>();

    public string? SelectedChartKey { get; private set; }
    public string? SelectedChartName { get; private set; }

    public ChartWizardDialog()
    {
        InitializeComponent();
        _goals = DecisionTreeEngine.GetGoals();
        foreach (var g in _goals)
        {
            GoalList.Items.Add(g.Label);
        }
        if (GoalList.Items.Count > 0)
        {
            GoalList.SelectedIndex = 0;
        }
    }

    private void GoalList_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        BranchList.Items.Clear();
        ChartList.Items.Clear();
        var idx = GoalList.SelectedIndex;
        if (idx < 0 || idx >= _goals.Count) return;

        _currentBranches = _goals[idx].Branches;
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
        ChartList.Items.Clear();
        var idx = BranchList.SelectedIndex;
        if (idx < 0 || idx >= _currentBranches.Count) return;

        _currentCharts = _currentBranches[idx].Charts;
        foreach (var c in _currentCharts)
        {
            var tag = c.CanCreateDirectly ? "[墨语一键生成]" : "[原生插入建议]";
            ChartList.Items.Add($"{c.Name}  {tag}");
        }
        if (ChartList.Items.Count > 0)
        {
            ChartList.SelectedIndex = 0;
        }
    }

    private void ChartList_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        var idx = ChartList.SelectedIndex;
        if (idx < 0 || idx >= _currentCharts.Count)
        {
            CreateBtn.IsEnabled = false;
            return;
        }

        var rec = _currentCharts[idx];
        DetailTitle.Text = rec.Name;
        DetailTier.Text = rec.CanCreateDirectly
            ? $"墨语内置引擎支持（类别：{rec.Tier}）"
            : "Excel 原生图表（配合墨语「原生增强」使用）";
        DetailColumns.Text = rec.RequiredColumnsHint;
        DetailActionHint.Text = rec.ActionHint;
        CreateBtn.IsEnabled = rec.CanCreateDirectly;
        CreateBtn.Content = rec.CanCreateDirectly ? $"一键生成「{rec.Name}」" : "请使用表格原生插入";
    }

    private void CreateBtn_Click(object sender, RoutedEventArgs e)
    {
        var idx = ChartList.SelectedIndex;
        if (idx < 0 || idx >= _currentCharts.Count) return;
        var rec = _currentCharts[idx];
        if (!rec.CanCreateDirectly) return;

        SelectedChartKey = rec.Key;
        SelectedChartName = rec.Name;
        DialogResult = true;
        Close();
    }

    private void CancelBtn_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }
}
