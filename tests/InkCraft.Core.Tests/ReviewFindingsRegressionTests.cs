using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using InkCraft.Core.Host;
using InkCraft.Core.Install;
using InkCraft.Core.Metadata;
using InkCraft.Core.Ribbon;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Microsoft.Win32;

namespace InkCraft.Core.Tests;

[TestClass]
public class ReviewFindingsRegressionTests
{
    private sealed class ThrowingSuspendStateController : IHostStateController
    {
        public bool RestoreCalled { get; private set; }
        public void Suspend() => throw new COMException("No workbook open", unchecked((int)0x800A03EC));
        public void Restore() => RestoreCalled = true;
    }

    // Finding #1: TargetInvocationException wrapping RPC_E_CALL_REJECTED must retry & map to IC-E012
    [TestMethod]
    public void HostCallGuard_UnwrapsTargetInvocationExceptionWrappingRpcCallRejected_AndReturnsIcE012()
    {
        var sleeps = new List<int>();
        var guard = new HostCallGuard(sleep: ms => sleeps.Add(ms));
        var attempts = 0;

        var res = guard.Execute<int>(() =>
        {
            attempts++;
            throw new TargetInvocationException(
                new COMException("Call rejected", HostCallGuard.RpcECallRejected));
        });

        Assert.IsFalse(res.Success);
        Assert.AreEqual(ErrorCodes.HostBusyOrEditing, res.ErrorCode);
        Assert.AreEqual(3, attempts);
        CollectionAssert.AreEqual(new[] { 150, 150 }, sleeps);
        Assert.IsTrue(HostCallGuard.IsBusyException(
            new TargetInvocationException(new COMException("busy", HostCallGuard.RpcECallRejected))));
    }

    // Finding #2: Passive background probe must NOT sleep on UI thread when Excel is busy
    [TestMethod]
    public void HostCallGuard_TryExecuteNonBlocking_DoesNotSleepOnBusyComError()
    {
        var sleeps = new List<int>();
        var guard = new HostCallGuard(sleep: ms => sleeps.Add(ms));
        var attempts = 0;

        var res = guard.TryExecuteNonBlocking<int>(() =>
        {
            attempts++;
            throw new COMException("Editing", HostCallGuard.RpcECallRejected);
        });

        Assert.IsFalse(res.Success);
        Assert.AreEqual(ErrorCodes.HostBusyOrEditing, res.ErrorCode);
        Assert.AreEqual(1, attempts);
        Assert.AreEqual(0, sleeps.Count);
    }

    // Finding #4: If Suspend() partially mutates state and throws, Restore() must STILL run in finally
    [TestMethod]
    public void HostCallGuard_CallsRestoreInFinally_EvenWhenSuspendThrowsMidway()
    {
        var state = new ThrowingSuspendStateController();
        var guard = new HostCallGuard(state, sleep: _ => { });

        var res = guard.Execute(() => 1, suspendHostUi: true);

        Assert.IsFalse(res.Success);
        Assert.IsTrue(state.RestoreCalled, "Restore() must run even if Suspend() threw partway through.");
    }

    // Finding #6: XDocument-based publish.xml handles <jsplugins/>, non-self-closing tags, minified XML, and relative paths
    [TestMethod]
    public void WpsPublishXmlHelper_HandlesSelfClosingRootNonSelfClosingPluginAndRelativePaths()
    {
        var selfClosingRoot = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><jsplugins/>";
        var upserted = WpsPublishXmlHelper.Upsert(selfClosingRoot, "InkCraft", "et", "file:///C:/a/", "0.1.0");
        Assert.IsTrue(upserted.Contains("name=\"InkCraft\""), upserted);

        var nonSelfClosing = "<?xml version=\"1.0\" encoding=\"UTF-8\"?><jsplugins><jsplugin name=\"Other\" type=\"et\" url=\"http://127.0.0.1:9000/\" version=\"1.0\"></jsplugin><jsplugin name='InkCraft' type='et' url='file:///C:/a/' version='0.1.0'></jsplugin></jsplugins>";
        var removed = WpsPublishXmlHelper.Remove(nonSelfClosing, "InkCraft");
        Assert.IsTrue(removed.Contains("Other"), removed);
        Assert.IsFalse(removed.Contains("InkCraft"), removed);
        Assert.IsFalse(removed.Contains("</jsplugin></jsplugin>"), removed);

        var relUrl = WpsPublishXmlHelper.ToWpsFileUrl(@"src\InkCraft.Wps\dist");
        Assert.IsTrue(relUrl.StartsWith("file:///") && !relUrl.Contains("/./") && relUrl.Length > 12, relUrl);
    }

    // Finding #7: MetadataEnvelope must survive '-->' inside payload, and MetadataChunker must stay <=255 even in Excel ="..." with quotes & detect shrunk stale tail chunks
    [TestMethod]
    public void MetadataEnvelope_AndChunker_SurviveHtmlCommentCloseQuotesSurrogatesAndShrunkPayloads()
    {
        var meta = new InkCraftMetadata
        {
            Id = "IC_99",
            ChartType = "gantt",
            SourceRange = "A1:C5",
            SourceSheet = new SheetIdentity { Name = "A-->B 表格📊" }
        };

        var alt = MetadataEnvelope.AppendOrReplace("原描述", meta);
        var extracted = MetadataEnvelope.TryExtract(alt);
        Assert.IsNotNull(extracted, "--> inside sheet name must not truncate metadata envelope.");
        Assert.AreEqual("A-->B 表格📊", extracted!.SourceSheet!.Name);

        // Chunks encoded for Excel hidden Name.RefersTo (="...") must never exceed 255 chars even when JSON is quote-heavy
        var quoteHeavy = "{\"items\":[" + string.Join(",", Enumerable.Repeat("\"a📊\"", 80)) + "]}";
        var chunks = MetadataChunker.Chunk("IC_99", quoteHeavy);
        foreach (var c in chunks)
        {
            var excelFormulaLen = 3 + c.Value.Replace("\"", "\"\"").Length; // ="..."
            Assert.IsTrue(excelFormulaLen <= 255, $"Chunk {c.Key} Excel formula length {excelFormulaLen} exceeded 255.");
        }

        // Simulate shrunk payload leaving stale tail chunk from an older longer save
        var dict = chunks.ToDictionary(c => c.Key, c => c.Value);
        dict[MetadataChunker.BuildChunkKey("IC_99", chunks.Count)] = "STALE_TAIL_SHOULD_BE_IGNORED";
        var reassembled = MetadataChunker.Reassemble(dict, "IC_99");
        Assert.AreEqual(quoteHeavy, reassembled);
    }

    // Finding #8: InstallExcel removes previous manifested XLL path when bitness/directory changes
    [TestMethod]
    public void InstallExcel_ReplacesPreviousManifestedPath_OnBitnessOrDirectoryChange()
    {
        var token = Guid.NewGuid().ToString("N");
        var tempDir = Path.Combine(Path.GetTempPath(), "InkCraft_Upg_" + token);
        var regSubKey = $@"Software\InkCraftTest_{token}\Excel\Options";
        Directory.CreateDirectory(tempDir);
        try
        {
            using (var key = Registry.CurrentUser.CreateSubKey(regSubKey))
            {
                key!.SetValue("OPEN", "/A \"FormulaUDF.UDF\"", RegistryValueKind.String);
            }

            var manifestPath = Path.Combine(tempDir, "install-manifest.json");
            var xll32 = Path.Combine(tempDir, "InkCraft-AddIn.xll");
            var xll64 = Path.Combine(tempDir, "InkCraft-AddIn64.xll");
            File.WriteAllText(xll32, "32");
            File.WriteAllText(xll64, "64");

            var svc = new InstallerTransactionService(runningHostsProvider: () => Array.Empty<string>());
            Assert.IsTrue(svc.InstallExcel(regSubKey, xll32, "16.0", PeBitness.X86, "excel.exe", manifestPath, "0.1.0").Success);
            Assert.IsTrue(svc.InstallExcel(regSubKey, xll64, "16.0", PeBitness.X64, "excel.exe", manifestPath, "0.1.0").Success);

            using (var key = Registry.CurrentUser.OpenSubKey(regSubKey))
            {
                Assert.AreEqual("/A \"FormulaUDF.UDF\"", key!.GetValue("OPEN"));
                Assert.AreEqual($"\"{xll64}\"", key.GetValue("OPEN1"));
                Assert.IsNull(key.GetValue("OPEN2"), "Old 32-bit XLL must not remain behind as stale entry.");
            }
        }
        finally
        {
            Directory.Delete(tempDir, true);
            try { Registry.CurrentUser.DeleteSubKeyTree($@"Software\InkCraftTest_{token}", false); } catch { /* ignore */ }
        }
    }

    // Finding #9: Unified milestone + excludedControlIds Ribbon visibility evaluator
    [TestMethod]
    public void RibbonVisibilityEvaluator_EnforcesActiveMilestoneAndExcludedControlIds()
    {
        var json = @"{
          ""activeMilestone"": ""M1"",
          ""excludedControlIds"": [""ic_btn_rose""],
          ""groups"": [
            {
              ""id"": ""ic_grp_stats"",
              ""label"": ""统计图表"",
              ""milestone"": ""M1"",
              ""controls"": [
                { ""id"": ""ic_btn_pareto"", ""milestone"": ""M1"" },
                { ""id"": ""ic_btn_rose"", ""milestone"": ""M1"" }
              ]
            },
            {
              ""id"": ""ic_grp_dynamic"",
              ""label"": ""动态交互"",
              ""milestone"": ""M3"",
              ""controls"": [
                { ""id"": ""ic_btn_bind_table"", ""milestone"": ""M3"" }
              ]
            }
          ]
        }";

        var eval = RibbonVisibilityEvaluator.FromJson(json);
        Assert.IsTrue(eval.IsVisible("ic_grp_stats"));
        Assert.IsTrue(eval.IsVisible("ic_btn_pareto"));
        Assert.IsFalse(eval.IsVisible("ic_btn_rose"), "Excluded control must be hidden.");
        Assert.IsFalse(eval.IsVisible("ic_grp_dynamic"), "M3 group must be hidden at M1.");
        Assert.IsFalse(eval.IsVisible("ic_btn_bind_table"), "M3 control must be hidden at M1.");
    }
}
