using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using InkCraft.Core.Diagnostics;
using InkCraft.Excel.TaskPane;
using Newtonsoft.Json.Linq;

namespace InkCraft.Excel.Ribbon;

[ComVisible(true)]
public sealed class InkCraftRibbon : ExcelRibbon
{
    private IRibbonUI? _ribbonUi;
    private readonly HashSet<string> _excludedIds = new(StringComparer.OrdinalIgnoreCase);

    public InkCraftRibbon()
    {
        LoadExcludedControlIds();
    }

    public override string GetCustomUI(string ribbonId)
    {
        var asm = Assembly.GetExecutingAssembly();
        using var stream = asm.GetManifestResourceStream("InkCraft.Excel.Ribbon.Ribbon.xml");
        if (stream == null)
        {
            throw new InvalidOperationException("Embedded Ribbon.xml resource not found.");
        }
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    public void OnRibbonLoad(IRibbonUI ribbonUi)
    {
        _ribbonUi = ribbonUi;
    }

    public bool GetVisible(IRibbonControl control)
    {
        if (control == null || string.IsNullOrEmpty(control.Id))
        {
            return true;
        }
        return !_excludedIds.Contains(control.Id);
    }

    public void OnToggleTaskPane(IRibbonControl control)
    {
        PocTaskPaneHost.Toggle();
    }

    public void OnInspectSelection(IRibbonControl control)
    {
        var result = AddInEntry.Guard.Execute(() => AddInEntry.InspectActiveContext());
        if (!result.Success)
        {
            MessageBox.Show(
                $"[{result.ErrorCode}] {result.ErrorMessage}",
                "墨语 · InkCraft",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
            return;
        }

        MessageBox.Show(
            result.Value,
            "墨语 · InkCraft (PoC-9 探活结果)",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information);
    }

    public void OnAbout(IRibbonControl control)
    {
        var diag = BuildRedactedDiagnostics();
        var msg =
            "墨语 · InkCraft  v0.1.0-poc1\n" +
            "Excel / WPS 专业图表增强插件\n" +
            "核心功能：原生图表增强、统计与高阶衍生图表、动态交互辅助、制图规范自检、高清矢量导出\n" +
            "隐私承诺：纯本地离线运行 · 零联网请求 · 零数据上传\n" +
            "By：【浅醉·墨语】Andy_127\n" +
            "Email：ypj127@163.com\n" +
            "GitHub：https://github.com/Andyang127/\n" +
            "Copyright © 2026 andy127\n\n" +
            "--- 环境诊断（已脱敏，点击「是」复制到剪贴板）---\n" + diag;

        if (MessageBox.Show(msg, "关于墨语 · InkCraft", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
        {
            try { Clipboard.SetText(diag); } catch { /* clipboard may be locked */ }
        }
    }

    private void LoadExcludedControlIds()
    {
        try
        {
            var asm = Assembly.GetExecutingAssembly();
            using var stream = asm.GetManifestResourceStream("InkCraft.Excel.Resources.ribbon-config.json");
            if (stream == null) return;
            using var reader = new StreamReader(stream);
            var obj = JObject.Parse(reader.ReadToEnd());
            if (obj["excludedControlIds"] is JArray arr)
            {
                foreach (var item in arr)
                {
                    var id = item.Value<string>();
                    if (!string.IsNullOrWhiteSpace(id))
                    {
                        _excludedIds.Add(id!);
                    }
                }
            }
        }
        catch
        {
            // Keep empty exclusion set on PoC fallback
        }
    }

    internal static string BuildRedactedDiagnostics()
    {
        string excelVersion = "unknown";
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            excelVersion = $"{app.Version} (Build {app.Build})";
        }
        catch { /* ignore */ }

        var raw =
            $"Plugin: InkCraft v0.1.0-poc1\n" +
            $"OS: {Environment.OSVersion}\n" +
            $"Host: Microsoft Excel {excelVersion} ({(Environment.Is64BitProcess ? "x64" : "x86")})\n" +
            $"XllPath: {ExcelDnaUtil.XllPath}\n" +
            $"Process: {Process.GetCurrentProcess().ProcessName}";

        return PathRedactor.Redact(raw);
    }
}
