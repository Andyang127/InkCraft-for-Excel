using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using InkCraft.Core.Native;
using InkCraft.Excel.Native;
using InkCraft.Excel.UI;

namespace InkCraft.Excel.Dialogs;

public partial class TrendErrorDialog : Window
{
    public TrendlineOrErrorBarRequest? ResultRequest { get; private set; }

    public TrendErrorDialog(bool is2DStackedChart)
    {
        InitializeComponent();
        Win11WindowChrome.Apply(this, resizable: false, closeOnEscape: true);
        if (is2DStackedChart)
        {
            RbTrendline.IsEnabled = false;
            RbErrorBar.IsChecked = true;
            StackedHintText.Visibility = Visibility.Visible;
        }
        UpdatePanels();
    }

    private void ModeChanged(object sender, RoutedEventArgs e) => UpdatePanels();

    private void UpdatePanels()
    {
        if (TrendPanel == null || ErrorPanel == null) return;
        var isTrend = RbTrendline.IsChecked == true;
        TrendPanel.Visibility = isTrend ? Visibility.Visible : Visibility.Collapsed;
        ErrorPanel.Visibility = isTrend ? Visibility.Collapsed : Visibility.Visible;
    }

    private void TrendKindCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (PolyOrderRow == null) return;
        var tag = (TrendKindCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString();
        PolyOrderRow.Visibility = tag == "polynomial" ? Visibility.Visible : Visibility.Collapsed;
    }

    private void ErrorKindCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (ErrorAmountRow == null) return;
        var tag = (ErrorKindCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString();
        ErrorAmountRow.Visibility = tag == "stdError" ? Visibility.Collapsed : Visibility.Visible;
        if (tag == "percent" && ErrorAmountBox.Text == "1") ErrorAmountBox.Text = "5";
    }

    private void Apply_Click(object sender, RoutedEventArgs e)
    {
        if (RbTrendline.IsChecked == true)
        {
            var tag = (TrendKindCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "linear";
            var kind = tag switch
            {
                "logarithmic" => TrendlineKind.Logarithmic,
                "exponential" => TrendlineKind.Exponential,
                "power" => TrendlineKind.Power,
                "polynomial" => TrendlineKind.Polynomial,
                "movingAvg" => TrendlineKind.MovingAvg,
                _ => TrendlineKind.Linear
            };
            var order = 2;
            if (PolyOrderCombo.SelectedItem is ComboBoxItem oi && int.TryParse(oi.Content?.ToString(), out var parsed))
            {
                order = parsed;
            }
            ResultRequest = new TrendlineOrErrorBarRequest
            {
                Mode = "trendline",
                TrendlineKind = kind,
                PolynomialOrder = order,
                DisplayEquation = ChkEquation.IsChecked == true,
                DisplayRSquared = ChkRSquared.IsChecked == true
            };
        }
        else
        {
            var tag = (ErrorKindCombo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "stdDev";
            var kind = tag switch
            {
                "stdError" => ErrorBarKind.StandardError,
                "percent" => ErrorBarKind.Percentage,
                "fixedValue" => ErrorBarKind.FixedValue,
                _ => ErrorBarKind.StandardDeviation
            };
            if (!double.TryParse(ErrorAmountBox.Text?.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out var amt) || amt <= 0)
            {
                amt = 1.0;
            }
            ResultRequest = new TrendlineOrErrorBarRequest
            {
                Mode = "errorBar",
                ErrorBarKind = kind,
                ErrorBarAmount = amt
            };
        }

        DialogResult = true;
        Close();
    }

    private void Cancel_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }
}
