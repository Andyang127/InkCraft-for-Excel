using System;
using System.IO;
using System.Reflection;
using InkCraft.Core.Styling;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Design;

public sealed class UiDesignTokens
{
    public string FontFamily { get; set; } = "Microsoft YaHei UI, Segoe UI Variable, Segoe UI";
    public string CanvasBackgroundHex { get; set; } = "#F5F7FA";
    public string CardBackgroundHex { get; set; } = "#FFFFFF";
    public string SubtleSurfaceHex { get; set; } = "#F9FBFD";
    public string BorderDefaultHex { get; set; } = "#E6EBF1";
    public string BorderHoverHex { get; set; } = "#CFD8E3";
    public string AccentHex { get; set; } = "#2B88D8";
    public string AccentHoverHex { get; set; } = "#1F78C8";
    public string AccentPressedHex { get; set; } = "#1565B0";
    public string AccentTintHex { get; set; } = "#EDF5FC";
    public string TextPrimaryHex { get; set; } = "#1F242D";
    public string TextSecondaryHex { get; set; } = "#5B6573";
    public string TextMutedHex { get; set; } = "#8792A2";
}

public sealed class ChartPaletteTokens
{
    public string PrimaryHex { get; set; } = "#2B88D8";
    public string PrimaryLightHex { get; set; } = "#6CB8F6";
    public string SecondaryHex { get; set; } = "#E5874F";
    public string TertiaryHex { get; set; } = "#3AA886";
    public string QuaternaryHex { get; set; } = "#8B72BE";
    public string QuinaryHex { get; set; } = "#38A6B8";
    public string NeutralSeriesHex { get; set; } = "#8A96A3";
    public string AlertHex { get; set; } = "#D9535F";

    public int PrimaryBgr => ThemeRegistry.HexToBgr(PrimaryHex);
    public int PrimaryLightBgr => ThemeRegistry.HexToBgr(PrimaryLightHex);
    public int SecondaryBgr => ThemeRegistry.HexToBgr(SecondaryHex);
    public int TertiaryBgr => ThemeRegistry.HexToBgr(TertiaryHex);
    public int AlertBgr => ThemeRegistry.HexToBgr(AlertHex);
}

public sealed class ChartChromeTokens
{
    public string FontZh { get; set; } = "Microsoft YaHei UI";
    public float TitlePt { get; set; } = 13.0f;
    public float SubtitlePt { get; set; } = 9.5f;
    public float AxisPt { get; set; } = 9.0f;
    public string TitleHex { get; set; } = "#1F242D";
    public string SubtitleHex { get; set; } = "#636E7B";
    public string AxisTextHex { get; set; } = "#4B5563";
    public string AxisLineHex { get; set; } = "#D8E0E8";
    public string GridlineHex { get; set; } = "#EBF0F5";
    public float GridlineWeightPt { get; set; } = 0.5f;
    public string CardBorderHex { get; set; } = "#E6EBF1";
    public float CardBorderWeightPt { get; set; } = 0.75f;
    public int CanvasWidthPt { get; set; } = 460;
    public int CanvasHeightPt { get; set; } = 280;
    public int GridGutterPt { get; set; } = 18;

    public int TitleBgr => ThemeRegistry.HexToBgr(TitleHex);
    public int SubtitleBgr => ThemeRegistry.HexToBgr(SubtitleHex);
    public int AxisTextBgr => ThemeRegistry.HexToBgr(AxisTextHex);
    public int AxisLineBgr => ThemeRegistry.HexToBgr(AxisLineHex);
    public int GridlineBgr => ThemeRegistry.HexToBgr(GridlineHex);
    public int CardBorderBgr => ThemeRegistry.HexToBgr(CardBorderHex);
}

public sealed class ChartSemanticTokens
{
    public string SlopeUpHex { get; set; } = "#2B88D8";
    public string SlopeDownHex { get; set; } = "#E5874F";
    public string SlopeFlatHex { get; set; } = "#A3AEB9";
    public string BulletBand1Hex { get; set; } = "#D9E1EA";
    public string BulletBand2Hex { get; set; } = "#E8EEF5";
    public string BulletBand3Hex { get; set; } = "#F4F7FA";
    public string BulletActualHex { get; set; } = "#2B88D8";
    public string BulletTargetHex { get; set; } = "#D9535F";
    public string GaugeBand1Hex { get; set; } = "#E47A82";
    public string GaugeBand2Hex { get; set; } = "#F0B96B";
    public string GaugeBand3Hex { get; set; } = "#58B99B";
    public string GaugeNeedleHex { get; set; } = "#2C3540";
    public string WaffleActiveHex { get; set; } = "#2B88D8";
    public string WaffleEmptyHex { get; set; } = "#EBF0F5";
    public string TableHeaderBgHex { get; set; } = "#EEF4FA";
    public string TableHeaderAccentHex { get; set; } = "#2B88D8";
    public string TableZebraBgHex { get; set; } = "#F9FBFD";
    public string TableBorderHex { get; set; } = "#E2E8F0";

    public int SlopeUpBgr => ThemeRegistry.HexToBgr(SlopeUpHex);
    public int SlopeDownBgr => ThemeRegistry.HexToBgr(SlopeDownHex);
    public int SlopeFlatBgr => ThemeRegistry.HexToBgr(SlopeFlatHex);
    public int BulletBand1Bgr => ThemeRegistry.HexToBgr(BulletBand1Hex);
    public int BulletBand2Bgr => ThemeRegistry.HexToBgr(BulletBand2Hex);
    public int BulletBand3Bgr => ThemeRegistry.HexToBgr(BulletBand3Hex);
    public int BulletActualBgr => ThemeRegistry.HexToBgr(BulletActualHex);
    public int BulletTargetBgr => ThemeRegistry.HexToBgr(BulletTargetHex);
    public int GaugeBand1Bgr => ThemeRegistry.HexToBgr(GaugeBand1Hex);
    public int GaugeBand2Bgr => ThemeRegistry.HexToBgr(GaugeBand2Hex);
    public int GaugeBand3Bgr => ThemeRegistry.HexToBgr(GaugeBand3Hex);
    public int GaugeNeedleBgr => ThemeRegistry.HexToBgr(GaugeNeedleHex);
    public int WaffleActiveBgr => ThemeRegistry.HexToBgr(WaffleActiveHex);
    public int WaffleEmptyBgr => ThemeRegistry.HexToBgr(WaffleEmptyHex);
    public int TableHeaderBgBgr => ThemeRegistry.HexToBgr(TableHeaderBgHex);
    public int TableHeaderAccentBgr => ThemeRegistry.HexToBgr(TableHeaderAccentHex);
    public int TableZebraBgBgr => ThemeRegistry.HexToBgr(TableZebraBgHex);
    public int TableBorderBgr => ThemeRegistry.HexToBgr(TableBorderHex);
}

public sealed class DesignTokens
{
    private const string ResourceName = "InkCraft.Core.Resources.design-tokens.json";
    private static readonly Lazy<DesignTokens> LazyCurrent = new(LoadEmbedded);

    public static DesignTokens Current => LazyCurrent.Value;

    public static double ComputeBulletTargetCapWidth(double axisMax) =>
        Math.Max(1e-6, Math.Abs(axisMax) * 0.0001);

    public string DefaultThemeId { get; set; } = "fluent_modern";
    public UiDesignTokens Ui { get; } = new();
    public ChartPaletteTokens ChartPalette { get; } = new();
    public ChartChromeTokens ChartChrome { get; } = new();
    public ChartSemanticTokens Semantic { get; } = new();

    private static DesignTokens LoadEmbedded()
    {
        var asm = typeof(DesignTokens).Assembly;
        using var stream = asm.GetManifestResourceStream(ResourceName)
            ?? throw new InvalidOperationException($"Missing embedded resource: {ResourceName}");
        using var reader = new StreamReader(stream);
        var root = JObject.Parse(reader.ReadToEnd());

        var dt = new DesignTokens
        {
            DefaultThemeId = root["defaultThemeId"]?.ToString() ?? "fluent_modern"
        };

        if (root["ui"] is JObject u)
        {
            dt.Ui.FontFamily = u["fontFamily"]?.ToString() ?? dt.Ui.FontFamily;
            dt.Ui.CanvasBackgroundHex = u["canvasBackgroundHex"]?.ToString() ?? dt.Ui.CanvasBackgroundHex;
            dt.Ui.CardBackgroundHex = u["cardBackgroundHex"]?.ToString() ?? dt.Ui.CardBackgroundHex;
            dt.Ui.SubtleSurfaceHex = u["subtleSurfaceHex"]?.ToString() ?? dt.Ui.SubtleSurfaceHex;
            dt.Ui.BorderDefaultHex = u["borderDefaultHex"]?.ToString() ?? dt.Ui.BorderDefaultHex;
            dt.Ui.BorderHoverHex = u["borderHoverHex"]?.ToString() ?? dt.Ui.BorderHoverHex;
            dt.Ui.AccentHex = u["accentHex"]?.ToString() ?? dt.Ui.AccentHex;
            dt.Ui.AccentHoverHex = u["accentHoverHex"]?.ToString() ?? dt.Ui.AccentHoverHex;
            dt.Ui.AccentPressedHex = u["accentPressedHex"]?.ToString() ?? dt.Ui.AccentPressedHex;
            dt.Ui.AccentTintHex = u["accentTintHex"]?.ToString() ?? dt.Ui.AccentTintHex;
            dt.Ui.TextPrimaryHex = u["textPrimaryHex"]?.ToString() ?? dt.Ui.TextPrimaryHex;
            dt.Ui.TextSecondaryHex = u["textSecondaryHex"]?.ToString() ?? dt.Ui.TextSecondaryHex;
            dt.Ui.TextMutedHex = u["textMutedHex"]?.ToString() ?? dt.Ui.TextMutedHex;
        }

        if (root["chartPalette"] is JObject cp)
        {
            dt.ChartPalette.PrimaryHex = cp["primaryHex"]?.ToString() ?? dt.ChartPalette.PrimaryHex;
            dt.ChartPalette.PrimaryLightHex = cp["primaryLightHex"]?.ToString() ?? dt.ChartPalette.PrimaryLightHex;
            dt.ChartPalette.SecondaryHex = cp["secondaryHex"]?.ToString() ?? dt.ChartPalette.SecondaryHex;
            dt.ChartPalette.TertiaryHex = cp["tertiaryHex"]?.ToString() ?? dt.ChartPalette.TertiaryHex;
            dt.ChartPalette.QuaternaryHex = cp["quaternaryHex"]?.ToString() ?? dt.ChartPalette.QuaternaryHex;
            dt.ChartPalette.QuinaryHex = cp["quinaryHex"]?.ToString() ?? dt.ChartPalette.QuinaryHex;
            dt.ChartPalette.NeutralSeriesHex = cp["neutralSeriesHex"]?.ToString() ?? dt.ChartPalette.NeutralSeriesHex;
            dt.ChartPalette.AlertHex = cp["alertHex"]?.ToString() ?? dt.ChartPalette.AlertHex;
        }

        if (root["chartChrome"] is JObject cc)
        {
            dt.ChartChrome.FontZh = cc["fontZh"]?.ToString() ?? dt.ChartChrome.FontZh;
            dt.ChartChrome.TitlePt = cc["titlePt"]?.Value<float>() ?? dt.ChartChrome.TitlePt;
            dt.ChartChrome.SubtitlePt = cc["subtitlePt"]?.Value<float>() ?? dt.ChartChrome.SubtitlePt;
            dt.ChartChrome.AxisPt = cc["axisPt"]?.Value<float>() ?? dt.ChartChrome.AxisPt;
            dt.ChartChrome.TitleHex = cc["titleHex"]?.ToString() ?? dt.ChartChrome.TitleHex;
            dt.ChartChrome.SubtitleHex = cc["subtitleHex"]?.ToString() ?? dt.ChartChrome.SubtitleHex;
            dt.ChartChrome.AxisTextHex = cc["axisTextHex"]?.ToString() ?? dt.ChartChrome.AxisTextHex;
            dt.ChartChrome.AxisLineHex = cc["axisLineHex"]?.ToString() ?? dt.ChartChrome.AxisLineHex;
            dt.ChartChrome.GridlineHex = cc["gridlineHex"]?.ToString() ?? dt.ChartChrome.GridlineHex;
            dt.ChartChrome.GridlineWeightPt = cc["gridlineWeightPt"]?.Value<float>() ?? dt.ChartChrome.GridlineWeightPt;
            dt.ChartChrome.CardBorderHex = cc["cardBorderHex"]?.ToString() ?? dt.ChartChrome.CardBorderHex;
            dt.ChartChrome.CardBorderWeightPt = cc["cardBorderWeightPt"]?.Value<float>() ?? dt.ChartChrome.CardBorderWeightPt;
            dt.ChartChrome.CanvasWidthPt = cc["canvasWidthPt"]?.Value<int>() ?? dt.ChartChrome.CanvasWidthPt;
            dt.ChartChrome.CanvasHeightPt = cc["canvasHeightPt"]?.Value<int>() ?? dt.ChartChrome.CanvasHeightPt;
            dt.ChartChrome.GridGutterPt = cc["gridGutterPt"]?.Value<int>() ?? dt.ChartChrome.GridGutterPt;
        }

        if (root["semantic"] is JObject sm)
        {
            dt.Semantic.SlopeUpHex = sm["slopeUpHex"]?.ToString() ?? dt.Semantic.SlopeUpHex;
            dt.Semantic.SlopeDownHex = sm["slopeDownHex"]?.ToString() ?? dt.Semantic.SlopeDownHex;
            dt.Semantic.SlopeFlatHex = sm["slopeFlatHex"]?.ToString() ?? dt.Semantic.SlopeFlatHex;
            dt.Semantic.BulletBand1Hex = sm["bulletBand1Hex"]?.ToString() ?? dt.Semantic.BulletBand1Hex;
            dt.Semantic.BulletBand2Hex = sm["bulletBand2Hex"]?.ToString() ?? dt.Semantic.BulletBand2Hex;
            dt.Semantic.BulletBand3Hex = sm["bulletBand3Hex"]?.ToString() ?? dt.Semantic.BulletBand3Hex;
            dt.Semantic.BulletActualHex = sm["bulletActualHex"]?.ToString() ?? dt.Semantic.BulletActualHex;
            dt.Semantic.BulletTargetHex = sm["bulletTargetHex"]?.ToString() ?? dt.Semantic.BulletTargetHex;
            dt.Semantic.GaugeBand1Hex = sm["gaugeBand1Hex"]?.ToString() ?? dt.Semantic.GaugeBand1Hex;
            dt.Semantic.GaugeBand2Hex = sm["gaugeBand2Hex"]?.ToString() ?? dt.Semantic.GaugeBand2Hex;
            dt.Semantic.GaugeBand3Hex = sm["gaugeBand3Hex"]?.ToString() ?? dt.Semantic.GaugeBand3Hex;
            dt.Semantic.GaugeNeedleHex = sm["gaugeNeedleHex"]?.ToString() ?? dt.Semantic.GaugeNeedleHex;
            dt.Semantic.WaffleActiveHex = sm["waffleActiveHex"]?.ToString() ?? dt.Semantic.WaffleActiveHex;
            dt.Semantic.WaffleEmptyHex = sm["waffleEmptyHex"]?.ToString() ?? dt.Semantic.WaffleEmptyHex;
            dt.Semantic.TableHeaderBgHex = sm["tableHeaderBgHex"]?.ToString() ?? dt.Semantic.TableHeaderBgHex;
            dt.Semantic.TableHeaderAccentHex = sm["tableHeaderAccentHex"]?.ToString() ?? dt.Semantic.TableHeaderAccentHex;
            dt.Semantic.TableZebraBgHex = sm["tableZebraBgHex"]?.ToString() ?? dt.Semantic.TableZebraBgHex;
            dt.Semantic.TableBorderHex = sm["tableBorderHex"]?.ToString() ?? dt.Semantic.TableBorderHex;
        }

        return dt;
    }
}
