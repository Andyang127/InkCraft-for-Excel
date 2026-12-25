using System.Collections.Generic;
using System.Linq;
using InkCraft.Core.Diagnostics;
using InkCraft.Core.Formula;
using InkCraft.Core.Metadata;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class FormulaAndMetadataTests
{
    [TestMethod]
    public void EscapeSheetName_HandlesSpacesParensHyphensChineseAndSingleQuotes()
    {
        var escaped = SheetNameEscaper.EscapeSheetName("Q1 (2026) - O'Brien 销售");
        Assert.AreEqual("'Q1 (2026) - O''Brien 销售'", escaped);
        Assert.AreEqual("'Q1 (2026) - O''Brien 销售'!A1:B10",
            SheetNameEscaper.BuildRangeRef("Q1 (2026) - O'Brien 销售", "A1:B10"));
    }

    [TestMethod]
    public void MetadataEnvelope_PreservesExistingUserAltText_OnAppendAndUpdate()
    {
        var meta1 = new InkCraftMetadata
        {
            Id = "IC_20261225_101500_a1b2",
            ObjectModel = "Chart",
            ChartType = "bullet",
            SourceRange = "A1:F6",
            AuxRange = "I1:P12",
            RefreshMode = "liveFormula",
            SeriesRoles = new List<SeriesRoleEntry>
            {
                new() { Index = 1, Role = "thresholdBand" },
                new() { Index = 4, Role = "primary" }
            }
        };

        var alt1 = MetadataEnvelope.AppendOrReplace("用户原有替代文字", meta1);
        Assert.IsTrue(alt1.StartsWith("用户原有替代文字"));
        var parsed1 = MetadataEnvelope.TryExtract(alt1);
        Assert.IsNotNull(parsed1);
        Assert.AreEqual("bullet", parsed1!.ChartType);
        Assert.AreEqual(2, parsed1.SeriesRoles.Count);

        meta1.ChartType = "gauge";
        var alt2 = MetadataEnvelope.AppendOrReplace(alt1, meta1);
        Assert.IsTrue(alt2.StartsWith("用户原有替代文字"));
        Assert.AreEqual(1, alt2.Split(new[] { "<!--INKCRAFT:" }, System.StringSplitOptions.None).Length - 1);
        Assert.AreEqual("gauge", MetadataEnvelope.TryExtract(alt2)!.ChartType);
    }

    [TestMethod]
    public void MetadataChunker_SplitsPayloadOver255CharsInto200CharChunks_AndRoundTripsLosslessly()
    {
        var payload = "{\"id\":\"IC_1\",\"padding\":\"" + new string('X', 1200) + "\"}";
        var chunks = MetadataChunker.Chunk("IC_1", payload, 200);

        Assert.IsTrue(chunks.Count >= 7);
        Assert.IsTrue(chunks.All(c => c.Value.Length <= 200));
        Assert.AreEqual("_InkCraft_Meta_IC_1_0", chunks[0].Key);

        var dict = chunks.ToDictionary(c => c.Key, c => c.Value);
        dict["UnrelatedName"] = "IgnoreMe";
        var reassembled = MetadataChunker.Reassemble(dict, "IC_1");
        Assert.AreEqual(payload, reassembled);
    }

    [TestMethod]
    public void PathRedactor_ReplacesLocalAppDataBeforeUserProfile_CaseInsensitive()
    {
        var raw = @"Error reading c:\users\张三\appdata\local\InkCraft\settings.json and C:\Users\张三\Desktop\Book1.xlsx";
        var redacted = PathRedactor.Redact(
            raw,
            @"C:\Users\张三",
            @"C:\Users\张三\AppData\Local");

        Assert.IsFalse(redacted.Contains("张三"));
        Assert.IsTrue(redacted.Contains(@"<LOCALAPPDATA>\InkCraft\settings.json"));
        Assert.IsTrue(redacted.Contains(@"<USERPROFILE>\Desktop\Book1.xlsx"));
    }
}
