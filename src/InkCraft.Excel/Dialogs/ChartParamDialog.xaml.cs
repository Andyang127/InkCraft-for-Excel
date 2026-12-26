using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using InkCraft.Core.Config;
using InkCraft.Core.Metadata;
using InkCraft.Core.Schemas;
using InkCraft.Excel.Engine;
using InkCraft.Excel.UI;

namespace InkCraft.Excel.Dialogs;

public enum ChartParamDialogAction
{
    Cancel,
    CreateNew,
    ReEditExisting,
    DeleteExisting
}

public partial class ChartParamDialog : Window
{
    private readonly ChartParamSchema _schema;
    private readonly Dictionary<string, object> _values = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, FrameworkElement> _fieldContainers = new(StringComparer.OrdinalIgnoreCase);

    public ChartParamDialogAction Action { get; private set; } = ChartParamDialogAction.Cancel;

    public ChartParamDialog(ChartParamSchema schema, InkCraftSettings defaults, InkCraftMetadata? existingMeta = null)
    {
        _schema = schema;
        InitializeComponent();
        Win11WindowChrome.Apply(this, resizable: false, closeOnEscape: true);

        TitleBar.TitleText = $"墨语 · {schema.Title}";
        TitleBar.SubtitleText = "配置驱动三段式参数 · 默认项可直接确定出图";
        MappingHintText.Text = schema.MappingHint;

        if (existingMeta != null)
        {
            ReEditBanner.Visibility = Visibility.Visible;
            ReEditTitle.Text = !string.IsNullOrWhiteSpace(existingMeta.GroupId)
                ? $"检测到已选中的受控图表组（{schema.Title}）"
                : $"检测到已选中的受控图表（{schema.Title} · 源区 {existingMeta.SourceRange}）";
            DeleteManagedBtn.Visibility = Visibility.Visible;
            ConfirmBtn.Content = "应用并执行";
        }

        // Seed defaults from schema
        foreach (var f in schema.Fields)
        {
            if (f.DefaultValue != null) _values[f.Key] = f.DefaultValue;
        }

        // Build dynamic parameter controls for Section == "params"
        var paramFields = schema.Fields.Where(f => string.Equals(f.Section, "params", StringComparison.OrdinalIgnoreCase)).ToList();
        if (paramFields.Count == 0)
        {
            ParamsCard.Visibility = Visibility.Collapsed;
        }
        else
        {
            foreach (var field in paramFields)
            {
                var container = BuildFieldControl(field);
                _fieldContainers[field.Key] = container;
                DynamicParamsHost.Children.Add(container);
            }
            RefreshVisibleWhen();
        }

        // Section 3 defaults from user settings
        SelectAuxMode(defaults.DefaultAuxMode);
        IncludeHiddenCheck.IsChecked = defaults.IncludeHiddenRows;
    }

    public void ApplyToRequest(CreateChartRequest req)
    {
        req.AuxMode = (AuxModeCombo.SelectedItem as ComboBoxItem)?.Tag as string ?? req.AuxMode;
        req.IncludeHiddenRows = IncludeHiddenCheck.IsChecked == true;

        if (_values.TryGetValue("spcMode", out var spcMode))
            req.SpcMode = string.Equals(Convert.ToString(spcMode), "sigma3", StringComparison.OrdinalIgnoreCase) ? "ThreeSigma" : "IMR";
        if (_values.TryGetValue("includeMrChart", out var incMr))
            req.IncludeMrChart = Convert.ToBoolean(incMr);
        if (_values.TryGetValue("clampLclZero", out var clamp))
            req.ClampLclToZero = Convert.ToBoolean(clamp);
        if (_values.TryGetValue("binMode", out var bm))
            req.HistBinMode = Convert.ToString(bm) ?? "scott";
        if (_values.TryGetValue("binWidth", out var bw) && double.TryParse(Convert.ToString(bw), NumberStyles.Float, CultureInfo.InvariantCulture, out var bwVal) && bwVal > 0)
            req.HistBinWidth = bwVal;
        if (_values.TryGetValue("binCount", out var bc) && int.TryParse(Convert.ToString(bc), out var bcVal) && bcVal >= 2)
            req.HistBinCount = bcVal;
        if (_values.TryGetValue("quartileMode", out var qm))
            req.QuartileMode = Convert.ToString(qm) ?? "INC";
        if (_values.TryGetValue("splitMethod", out var qSplit))
            req.QuadrantCrosshairMode = Convert.ToString(qSplit) ?? "mean";
        if (_values.TryGetValue("stepMode", out var sm))
            req.StepMode = Convert.ToString(sm) ?? "step-after";
        if (_values.TryGetValue("scaleMode", out var rs))
            req.RoseScaleMode = Convert.ToString(rs) ?? "area";
        if (_values.TryGetValue("segmentCount", out var seg) && int.TryParse(Convert.ToString(seg), out var segVal))
            req.GaugeSegments = segVal == 5 ? 5 : 3;
        if (_values.TryGetValue("panelSubtype", out var ps))
            req.PanelSubtype = Convert.ToString(ps) ?? "line";
        if (_values.TryGetValue("panelColumns", out var pc) && int.TryParse(Convert.ToString(pc), out var pcVal) && pcVal >= 0)
            req.PanelColumns = pcVal;
    }

    private FrameworkElement BuildFieldControl(ChartSchemaField field)
    {
        var panel = new StackPanel { Margin = new Thickness(0, 0, 0, 10) };
        if (field.Control != "checkbox")
        {
            panel.Children.Add(new TextBlock
            {
                Text = field.Title,
                Style = (Style)FindResource("WinUiLabelText"),
                Margin = new Thickness(0, 0, 0, 4)
            });
        }

        switch (field.Control)
        {
            case "radioGroup":
            {
                var groupName = field.ExclusiveGroup ?? $"grp_{field.Key}";
                var vals = field.EnumValues ?? new List<object>();
                var labels = field.EnumLabels ?? vals.Select(v => Convert.ToString(v) ?? string.Empty).ToList();
                var currentStr = Convert.ToString(_values.TryGetValue(field.Key, out var cur) ? cur : field.DefaultValue) ?? string.Empty;
                for (var i = 0; i < vals.Count; i++)
                {
                    var valObj = vals[i];
                    var valStr = Convert.ToString(valObj) ?? string.Empty;
                    var rb = new RadioButton
                    {
                        GroupName = groupName,
                        Content = i < labels.Count ? labels[i] : valStr,
                        IsChecked = string.Equals(valStr, currentStr, StringComparison.OrdinalIgnoreCase),
                        Margin = new Thickness(0, 2, 0, 3)
                    };
                    rb.Checked += (_, _) =>
                    {
                        _values[field.Key] = valObj;
                        RefreshVisibleWhen();
                    };
                    panel.Children.Add(rb);
                }
                break;
            }
            case "checkbox":
            {
                var cb = new CheckBox
                {
                    Content = field.Title,
                    IsChecked = _values.TryGetValue(field.Key, out var cur) && Convert.ToBoolean(cur)
                };
                cb.Checked += (_, _) => { _values[field.Key] = true; RefreshVisibleWhen(); };
                cb.Unchecked += (_, _) => { _values[field.Key] = false; RefreshVisibleWhen(); };
                panel.Children.Add(cb);
                break;
            }
            case "number":
            case "thresholds":
            {
                var tb = new TextBox
                {
                    Text = Convert.ToString(_values.TryGetValue(field.Key, out var cur) ? cur : field.DefaultValue) ?? string.Empty
                };
                tb.TextChanged += (_, _) => { _values[field.Key] = tb.Text.Trim(); };
                panel.Children.Add(tb);
                break;
            }
            default:
            {
                var combo = new ComboBox();
                var vals = field.EnumValues ?? new List<object>();
                var labels = field.EnumLabels ?? vals.Select(v => Convert.ToString(v) ?? string.Empty).ToList();
                var currentStr = Convert.ToString(_values.TryGetValue(field.Key, out var cur) ? cur : field.DefaultValue) ?? string.Empty;
                for (var i = 0; i < vals.Count; i++)
                {
                    var item = new ComboBoxItem { Tag = vals[i], Content = i < labels.Count ? labels[i] : Convert.ToString(vals[i]) };
                    combo.Items.Add(item);
                    if (string.Equals(Convert.ToString(vals[i]), currentStr, StringComparison.OrdinalIgnoreCase))
                        combo.SelectedItem = item;
                }
                if (combo.SelectedIndex < 0 && combo.Items.Count > 0) combo.SelectedIndex = 0;
                combo.SelectionChanged += (_, _) =>
                {
                    if (combo.SelectedItem is ComboBoxItem ci && ci.Tag != null)
                    {
                        _values[field.Key] = ci.Tag;
                        RefreshVisibleWhen();
                    }
                };
                panel.Children.Add(combo);
                break;
            }
        }
        return panel;
    }

    private void RefreshVisibleWhen()
    {
        foreach (var field in _schema.Fields)
        {
            if (field.VisibleWhen == null || !_fieldContainers.TryGetValue(field.Key, out var el)) continue;
            var cur = _values.TryGetValue(field.VisibleWhen.Field, out var v) ? Convert.ToString(v) : string.Empty;
            var target = Convert.ToString(field.VisibleWhen.EqualsValue) ?? string.Empty;
            el.Visibility = string.Equals(cur, target, StringComparison.OrdinalIgnoreCase)
                ? Visibility.Visible
                : Visibility.Collapsed;
        }
    }

    private void SelectAuxMode(string auxMode)
    {
        foreach (ComboBoxItem item in AuxModeCombo.Items)
        {
            if (string.Equals(item.Tag as string, auxMode, StringComparison.OrdinalIgnoreCase))
            {
                AuxModeCombo.SelectedItem = item;
                return;
            }
        }
        if (AuxModeCombo.Items.Count > 0) AuxModeCombo.SelectedIndex = 0;
    }

    private void OnConfirmClick(object sender, RoutedEventArgs e)
    {
        Action = ReEditBanner.Visibility == Visibility.Visible && RbActionReedit.IsChecked == true
            ? ChartParamDialogAction.ReEditExisting
            : ChartParamDialogAction.CreateNew;
        DialogResult = true;
        Close();
    }

    private void OnDeleteManagedClick(object sender, RoutedEventArgs e)
    {
        Action = ChartParamDialogAction.DeleteExisting;
        DialogResult = true;
        Close();
    }

    private void OnCancelClick(object sender, RoutedEventArgs e)
    {
        Action = ChartParamDialogAction.Cancel;
        DialogResult = false;
        Close();
    }
}
