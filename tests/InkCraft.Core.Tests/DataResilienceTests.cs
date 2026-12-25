using System;
using System.IO;
using System.Linq;
using InkCraft.Core.Data;
using InkCraft.Core.Metadata;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Tests;

[TestClass]
public class DataResilienceTests
{
    private static string FindRepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir != null && !File.Exists(Path.Combine(dir.FullName, "InkCraft.sln")))
        {
            dir = dir.Parent;
        }
        Assert.IsNotNull(dir);
        return dir!.FullName;
    }

    private static object?[,] ParseGrid(JArray rows)
    {
        var rCount = rows.Count;
        var cCount = rCount > 0 ? ((JArray)rows[0]).Count : 0;
        var grid = new object?[rCount, cCount];
        for (var r = 0; r < rCount; r++)
        {
            var row = (JArray)rows[r];
            for (var c = 0; c < cCount; c++)
            {
                var tok = row[c];
                grid[r, c] = tok.Type switch
                {
                    JTokenType.Null => null,
                    JTokenType.Integer => tok.Value<double>(),
                    JTokenType.Float => tok.Value<double>(),
                    _ => tok.ToString()
                };
            }
        }
        return grid;
    }

    [TestMethod]
    public void DataSanitizer_MatchesSharedFixturesAndDeterministicFingerprint()
    {
        var json = JObject.Parse(File.ReadAllText(Path.Combine(FindRepoRoot(), "shared", "test-cases", "data-resilience.json")));
        foreach (var tc in (JArray)json["sanitizeCases"]!)
        {
            var grid = ParseGrid((JArray)tc["grid"]!);
            var opts = new SanitizeOptions
            {
                HasHeader = tc["hasHeader"]!.Value<bool>(),
                NumericColumns = tc["numericCols"]!.Select(t => t.Value<int>()).ToArray(),
                MinCleanRows = tc["minCleanRows"]!.Value<int>()
            };

            var res = DataSanitizer.Sanitize(grid, opts);
            var exp = (JObject)tc["expected"]!;
            var id = tc["id"]!.ToString();

            Assert.AreEqual(exp["success"]!.Value<bool>(), res.Success, $"Case {id} success mismatch");
            if (!res.Success)
            {
                Assert.AreEqual(exp["errorCode"]!.ToString(), res.ErrorCode, $"Case {id} errorCode mismatch");
                continue;
            }

            Assert.AreEqual(exp["cleanRowCount"]!.Value<int>(), res.CleanRows.Count, $"Case {id} cleanRowCount");
            Assert.AreEqual(exp["errorCellCount"]!.Value<int>(), res.ErrorCellCount, $"Case {id} errorCellCount");
            Assert.AreEqual(exp["textInNumericCount"]!.Value<int>(), res.TextInNumericCount, $"Case {id} textInNumericCount");
            Assert.IsFalse(string.IsNullOrEmpty(res.Fingerprint), $"Case {id} fingerprint missing");
            foreach (var wc in (JArray)exp["warningCodes"]!)
            {
                Assert.IsTrue(res.Warnings.Any(w => w.Code == wc.ToString()), $"Case {id} missing warning {wc}");
            }
        }

        // Fingerprint must be deterministic and sensitive to single-cell changes
        var g1 = new object?[,] { { "A", 10.0 }, { "B", 20.0 } };
        var g2 = new object?[,] { { "A", 10.0 }, { "B", 20.5 } };
        var fp1a = DataSanitizer.ComputeFingerprint(g1);
        var fp1b = DataSanitizer.ComputeFingerprint(g1);
        var fp2 = DataSanitizer.ComputeFingerprint(g2);
        Assert.AreEqual(fp1a, fp1b);
        Assert.AreNotEqual(fp1a, fp2);
        Assert.AreEqual(16, fp1a.Length); // 64-bit hex FNV-1a

        // Critical #4: strict canonical number formatting parity (-0 == 0, hex & bad commas rejected, cross-language pinned hex)
        var negZeroGrid = new object?[,] { { "K", -0.0 } };
        var posZeroGrid = new object?[,] { { "K", 0.0 } };
        Assert.AreEqual(DataSanitizer.ComputeFingerprint(posZeroGrid), DataSanitizer.ComputeFingerprint(negZeroGrid));
        Assert.IsFalse(DataSanitizer.TryParseFiniteNumber("0x10", out _));
        Assert.IsFalse(DataSanitizer.TryParseFiniteNumber("1,2", out _));

        foreach (var fpCase in (JArray)json["fingerprintParityCases"]!)
        {
            var fpGrid = ParseGrid((JArray)fpCase["grid"]!);
            var actualFp = DataSanitizer.ComputeFingerprint(fpGrid);
            Assert.AreEqual(fpCase["expectedFingerprint"]!.ToString(), actualFp, $"Fingerprint parity case {fpCase["id"]} mismatch");
        }
    }

    [TestMethod]
    public void DynamicRangeExpander_MatchesSharedFixtures()
    {
        var json = JObject.Parse(File.ReadAllText(Path.Combine(FindRepoRoot(), "shared", "test-cases", "data-resilience.json")));
        foreach (var tc in (JArray)json["expandCases"]!)
        {
            var prevTok = (JObject)tc["previous"]!;
            var prev = new GridRect(
                prevTok["startRow"]!.Value<int>(),
                prevTok["startCol"]!.Value<int>(),
                prevTok["rows"]!.Value<int>(),
                prevTok["cols"]!.Value<int>());
            var probe = ParseGrid((JArray)tc["probeWindow"]!);
            var plan = DynamicRangeExpander.Detect(
                prev,
                probe,
                tc["probeTopRow"]!.Value<int>(),
                tc["probeLeftCol"]!.Value<int>());

            var exp = (JObject)tc["expected"]!;
            var id = tc["id"]!.ToString();
            Assert.AreEqual(exp["status"]!.ToString(), plan.Status.ToString(), $"Case {id} status");
            Assert.AreEqual(exp["newRows"]!.Value<int>(), plan.NewRect.Rows, $"Case {id} newRows");
            Assert.AreEqual(exp["addedRows"]!.Value<int>(), plan.AddedRows, $"Case {id} addedRows");
            Assert.AreEqual(exp["removedRows"]!.Value<int>(), plan.RemovedRows, $"Case {id} removedRows");
        }
    }

    [TestMethod]
    public void MetadataEnvelope_RoundTripsNewOptionalFieldsAndReadsLegacyPoc2Metadata()
    {
        var legacy = "User Note\n<!--INKCRAFT:{\"schemaVersion\":1,\"id\":\"IC_OLD\",\"objectModel\":\"Chart\",\"chartType\":\"histogram\",\"sourceRange\":\"A1:A10\",\"auxMode\":\"sameSheetRight\",\"auxRange\":\"$D$1:$E$5\",\"refreshMode\":\"liveFormula\"}-->";
        var parsedLegacy = MetadataEnvelope.TryExtract(legacy);
        Assert.IsNotNull(parsedLegacy);
        Assert.AreEqual("IC_OLD", parsedLegacy!.Id);
        Assert.IsNull(parsedLegacy.SourceFingerprint);

        var modern = new InkCraftMetadata
        {
            Id = "IC_NEW",
            ChartType = "mekko",
            SourceFingerprint = "0123456789abcdef",
            SourceRows = 10,
            SourceCols = 3,
            ThemeId = "academic_okabe",
            CanvasPreset = "ppt_widescreen"
        };
        var encoded = MetadataEnvelope.AppendOrReplace("User Alt", modern);
        var decoded = MetadataEnvelope.TryExtract(encoded);
        Assert.IsNotNull(decoded);
        Assert.AreEqual("0123456789abcdef", decoded!.SourceFingerprint);
        Assert.AreEqual(10, decoded.SourceRows);
        Assert.AreEqual(3, decoded.SourceCols);
        Assert.AreEqual("academic_okabe", decoded.ThemeId);
        Assert.AreEqual("ppt_widescreen", decoded.CanvasPreset);
    }
}
