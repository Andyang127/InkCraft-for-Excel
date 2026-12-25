using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace InkCraft.Excel.UI;

public enum WinUiDialogSeverity
{
    Info,
    Success,
    Warning,
    Error
}

public sealed class WinUiChoiceOption
{
    public string Key { get; set; } = string.Empty;
    public string Title { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
    public string? Badge { get; set; }
}

public partial class WinUiContentDialog : Window
{
    public bool PrimaryConfirmed { get; private set; }
    public string? SelectedChoiceKey { get; private set; }

    public WinUiContentDialog(
        string windowTitle,
        string heading,
        string body,
        WinUiDialogSeverity severity = WinUiDialogSeverity.Info,
        string? primaryText = "确定",
        string? secondaryText = null,
        bool isPrimaryDestructive = false,
        IReadOnlyList<string>? warnings = null,
        IReadOnlyList<WinUiChoiceOption>? choices = null)
    {
        InitializeComponent();
        Win11WindowChrome.Apply(this, resizable: false, closeOnEscape: true);

        Title = windowTitle;
        TitleBar.TitleText = windowTitle;
        HeadingText.Text = heading;
        BodyText.Text = body;
        BodyText.Visibility = string.IsNullOrWhiteSpace(body) ? Visibility.Collapsed : Visibility.Visible;

        ApplySeverityVisual(severity);

        if (warnings != null && warnings.Count > 0)
        {
            WarningsCard.Visibility = Visibility.Visible;
            WarningsText.Text = "提示：\n• " + string.Join("\n• ", warnings);
        }

        if (choices != null && choices.Count > 0)
        {
            ChoiceCardsPanel.Visibility = Visibility.Visible;
            foreach (var opt in choices)
            {
                var btn = new Button
                {
                    Style = (Style)FindResource("WinUiChoiceCardButton"),
                    Margin = new Thickness(0, 0, 0, 8),
                    Tag = opt.Key
                };

                var content = new StackPanel();
                var topRow = new DockPanel();
                topRow.Children.Add(new TextBlock
                {
                    Text = opt.Title,
                    FontSize = 13,
                    FontWeight = FontWeights.SemiBold,
                    Foreground = (Brush)FindResource("WinUiTextPrimaryBrush")
                });
                if (!string.IsNullOrWhiteSpace(opt.Badge))
                {
                    var badge = new Border
                    {
                        Background = (Brush)FindResource("WinUiAccentTintBrush"),
                        CornerRadius = new CornerRadius(9),
                        Padding = new Thickness(7, 1.5, 7, 1.5),
                        HorizontalAlignment = HorizontalAlignment.Right,
                        Child = new TextBlock
                        {
                            Text = opt.Badge,
                            FontSize = 10.5,
                            FontWeight = FontWeights.SemiBold,
                            Foreground = (Brush)FindResource("WinUiAccentPressedBrush")
                        }
                    };
                    DockPanel.SetDock(badge, Dock.Right);
                    topRow.Children.Add(badge);
                }
                content.Children.Add(topRow);

                if (!string.IsNullOrWhiteSpace(opt.Description))
                {
                    content.Children.Add(new TextBlock
                    {
                        Text = opt.Description,
                        FontSize = 11.5,
                        Foreground = (Brush)FindResource("WinUiTextSecondaryBrush"),
                        TextWrapping = TextWrapping.Wrap,
                        Margin = new Thickness(0, 3, 0, 0)
                    });
                }

                btn.Content = content;
                btn.Click += (_, _) =>
                {
                    SelectedChoiceKey = opt.Key;
                    PrimaryConfirmed = true;
                    DialogResult = true;
                    Close();
                };
                ChoiceCardsPanel.Children.Add(btn);
            }

            PrimaryBtn.Visibility = Visibility.Collapsed;
            SecondaryBtn.Visibility = Visibility.Visible;
            SecondaryBtn.Content = secondaryText ?? "取消";
        }
        else
        {
            if (string.IsNullOrWhiteSpace(primaryText))
            {
                PrimaryBtn.Visibility = Visibility.Collapsed;
            }
            else
            {
                PrimaryBtn.Content = primaryText;
                if (isPrimaryDestructive)
                {
                    PrimaryBtn.Style = (Style)FindResource("WinUiDangerButton");
                }
            }

            if (!string.IsNullOrWhiteSpace(secondaryText))
            {
                SecondaryBtn.Content = secondaryText;
                SecondaryBtn.Visibility = Visibility.Visible;
            }
        }
    }

    private void ApplySeverityVisual(WinUiDialogSeverity severity)
    {
        switch (severity)
        {
            case WinUiDialogSeverity.Success:
                IconBadge.Background = (Brush)FindResource("WinUiSuccessBgBrush");
                IconGlyph.Foreground = (Brush)FindResource("WinUiSuccessTextBrush");
                IconGlyph.Text = "✓";
                break;
            case WinUiDialogSeverity.Warning:
                IconBadge.Background = (Brush)FindResource("WinUiWarningBgBrush");
                IconGlyph.Foreground = (Brush)FindResource("WinUiWarningTextBrush");
                IconGlyph.Text = "!";
                break;
            case WinUiDialogSeverity.Error:
                IconBadge.Background = (Brush)FindResource("WinUiErrorBgBrush");
                IconGlyph.Foreground = (Brush)FindResource("WinUiErrorTextBrush");
                IconGlyph.Text = "×";
                break;
            default:
                IconBadge.Background = (Brush)FindResource("WinUiAccentTintBrush");
                IconGlyph.Foreground = (Brush)FindResource("WinUiAccentPressedBrush");
                IconGlyph.Text = "i";
                break;
        }
    }

    private void PrimaryBtn_Click(object sender, RoutedEventArgs e)
    {
        PrimaryConfirmed = true;
        DialogResult = true;
        Close();
    }

    private void SecondaryBtn_Click(object sender, RoutedEventArgs e)
    {
        PrimaryConfirmed = false;
        DialogResult = false;
        Close();
    }

    private void CloseRequested_Click(object sender, RoutedEventArgs e)
    {
        PrimaryConfirmed = false;
        DialogResult = false;
        Close();
    }
}
