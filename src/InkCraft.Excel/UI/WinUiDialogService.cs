using System;
using System.Collections.Generic;
using InkCraft.Core.Config;

namespace InkCraft.Excel.UI;

/// <summary>
/// Centralized WinUI 3 frameless dialog & non-blocking toast service.
/// Replaces 100% of legacy Win32 MessageBox.Show calls across InkCraft.Excel.
/// </summary>
public static class WinUiDialogService
{
    public static void ShowInfo(string title, string message, IReadOnlyList<string>? warnings = null)
    {
        var dlg = new WinUiContentDialog(title, title, message, WinUiDialogSeverity.Info, "知道了", null, false, warnings);
        dlg.ShowDialog();
    }

    public static void ShowSuccess(string title, string message, string feedbackMode = "toast", IReadOnlyList<string>? warnings = null)
    {
        if (string.Equals(feedbackMode, "toast", StringComparison.OrdinalIgnoreCase) && (warnings == null || warnings.Count == 0))
        {
            try
            {
                var toast = new WinUiToastWindow(title, message, WinUiDialogSeverity.Success, 3600);
                toast.Show();
                return;
            }
            catch
            {
                // Fall back to modal ContentDialog cleanly
            }
        }
        var dlg = new WinUiContentDialog(title, title, message, WinUiDialogSeverity.Success, "确定", null, false, warnings);
        dlg.ShowDialog();
    }

    public static void ShowWarning(string title, string message, IReadOnlyList<string>? warnings = null)
    {
        var dlg = new WinUiContentDialog(title, title, message, WinUiDialogSeverity.Warning, "知道了", null, false, warnings);
        dlg.ShowDialog();
    }

    public static void ShowError(string title, string message)
    {
        var dlg = new WinUiContentDialog(title, title, message, WinUiDialogSeverity.Error, "知道了");
        dlg.ShowDialog();
    }

    public static bool ShowConfirm(
        string title,
        string heading,
        string message,
        string primaryText = "确认",
        string secondaryText = "取消",
        bool isDestructive = false)
    {
        var dlg = new WinUiContentDialog(
            title,
            heading,
            message,
            isDestructive ? WinUiDialogSeverity.Warning : WinUiDialogSeverity.Info,
            primaryText,
            secondaryText,
            isDestructive);
        return dlg.ShowDialog() == true && dlg.PrimaryConfirmed;
    }

    public static string? ShowChoiceCards(
        string title,
        string heading,
        string subtitle,
        IReadOnlyList<WinUiChoiceOption> options,
        string cancelText = "取消")
    {
        var dlg = new WinUiContentDialog(
            title,
            heading,
            subtitle,
            WinUiDialogSeverity.Info,
            primaryText: null,
            secondaryText: cancelText,
            choices: options);
        return dlg.ShowDialog() == true ? dlg.SelectedChoiceKey : null;
    }

    public static void ShowToast(string title, string message, WinUiDialogSeverity severity = WinUiDialogSeverity.Success)
    {
        try
        {
            var toast = new WinUiToastWindow(title, message, severity);
            toast.Show();
        }
        catch
        {
            ShowInfo(title, message);
        }
    }

    public static string ResolveFeedbackMode(SettingsStore store)
    {
        try
        {
            return store.Load().SuccessFeedbackMode;
        }
        catch
        {
            return "toast";
        }
    }
}
