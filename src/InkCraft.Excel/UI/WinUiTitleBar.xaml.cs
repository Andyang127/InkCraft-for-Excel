using System;
using System.Windows;
using System.Windows.Controls;

namespace InkCraft.Excel.UI;

public partial class WinUiTitleBar : UserControl
{
    public static readonly DependencyProperty TitleTextProperty =
        DependencyProperty.Register(nameof(TitleText), typeof(string), typeof(WinUiTitleBar),
            new PropertyMetadata("墨语 · InkCraft", (d, e) => ((WinUiTitleBar)d).TitleBlock.Text = Convert.ToString(e.NewValue) ?? string.Empty));

    public static readonly DependencyProperty SubtitleTextProperty =
        DependencyProperty.Register(nameof(SubtitleText), typeof(string), typeof(WinUiTitleBar),
            new PropertyMetadata(string.Empty, (d, e) =>
            {
                var ctrl = (WinUiTitleBar)d;
                var val = Convert.ToString(e.NewValue) ?? string.Empty;
                ctrl.SubtitleBlock.Text = val;
                ctrl.BadgeBorder.Visibility = string.IsNullOrWhiteSpace(val) ? Visibility.Collapsed : Visibility.Visible;
            }));

    public event RoutedEventHandler? CloseRequested;

    public string TitleText
    {
        get => (string)GetValue(TitleTextProperty);
        set => SetValue(TitleTextProperty, value);
    }

    public string SubtitleText
    {
        get => (string)GetValue(SubtitleTextProperty);
        set => SetValue(SubtitleTextProperty, value);
    }

    public WinUiTitleBar()
    {
        InitializeComponent();
        BrandIcon.Source = Win11WindowChrome.LoadEmbeddedImage("brand_logo.png");
    }

    private void CloseBtn_Click(object sender, RoutedEventArgs e)
    {
        if (CloseRequested != null)
        {
            CloseRequested.Invoke(this, e);
            return;
        }
        Window.GetWindow(this)?.Close();
    }
}
