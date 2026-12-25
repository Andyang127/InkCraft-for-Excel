namespace InkCraft.Core.Config;

public sealed class InkCraftSettings
{
    public int SchemaVersion { get; set; } = 1;
    public string DefaultAuxMode { get; set; } = "sameSheetRight";
    public bool IncludeHiddenRows { get; set; }
    public string DefaultThemeId { get; set; } = "ink_blue_orange";
    public string DefaultCanvasPreset { get; set; } = "standard_report";
    public int DefaultExportDpi { get; set; } = 300;
    public string LogLevel { get; set; } = "Warn";

    public static InkCraftSettings CreateDefault() => new();
}
