namespace InkCraft.Core.Config;

public sealed class InkCraftSettings
{
    public int SchemaVersion { get; set; } = 1;
    public string DefaultAuxMode { get; set; } = "sameSheetRight";
    public bool IncludeHiddenRows { get; set; }
    public string DefaultThemeId { get; set; } = "fluent_modern";
    public string DefaultCanvasPreset { get; set; } = "standard_report";
    public int DefaultExportDpi { get; set; } = 300;
    public string LogLevel { get; set; } = "Warn";

    // Rich Settings Center preferences (backwards-compatible with Phase 1 settings.json)
    public string DefaultFontFamily { get; set; } = "Microsoft YaHei UI";
    public bool AutoApplyPolishOnCreate { get; set; } = true;
    public bool ShowDataLabelsByDefault { get; set; } = true;
    public bool HideDedicatedAuxSheet { get; set; }
    public int StyleRollbackCapacity { get; set; } = 20;
    public string DefaultExportFormat { get; set; } = "png"; // "png" | "emf"
    public string ExportFileNameTemplate { get; set; } = "InkCraft_{ChartType}_{Date}";
    public string SuccessFeedbackMode { get; set; } = "toast"; // "toast" | "dialog"
    public bool AutoOpenTaskPaneOnCreate { get; set; }

    public static InkCraftSettings CreateDefault() => new();
}
