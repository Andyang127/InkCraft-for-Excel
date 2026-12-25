using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using InkCraft.Core.Host;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class HostCallGuardTests
{
    private sealed class FakeHostStateController : IHostStateController
    {
        public int SuspendCount { get; private set; }
        public int RestoreCount { get; private set; }

        public void Suspend() => SuspendCount++;
        public void Restore() => RestoreCount++;
    }

    [TestMethod]
    public void Execute_RetriesTwiceOnRpcCallRejected_AndSucceedsOnThirdAttempt()
    {
        var sleeps = new List<int>();
        var guard = new HostCallGuard(sleep: ms => sleeps.Add(ms));
        var attempts = 0;

        var result = guard.Execute(() =>
        {
            attempts++;
            if (attempts <= 2)
            {
                throw new COMException("Call was rejected by callee.", unchecked((int)0x80010001));
            }
            return "ok";
        });

        Assert.IsTrue(result.Success);
        Assert.AreEqual("ok", result.Value);
        Assert.AreEqual(3, attempts);
        CollectionAssert.AreEqual(new[] { 150, 150 }, sleeps);
    }

    [TestMethod]
    public void Execute_ReturnsIcE012_WhenRpcRetryLaterPersistsPastMaxRetries()
    {
        var sleeps = new List<int>();
        var guard = new HostCallGuard(sleep: ms => sleeps.Add(ms));
        var attempts = 0;

        var result = guard.Execute<string>(() =>
        {
            attempts++;
            throw new COMException("Server busy.", unchecked((int)0x8001010A));
        });

        Assert.IsFalse(result.Success);
        Assert.AreEqual(ErrorCodes.HostBusyOrEditing, result.ErrorCode);
        Assert.AreEqual(3, attempts);
        CollectionAssert.AreEqual(new[] { 150, 150 }, sleeps);
    }

    [TestMethod]
    public void Execute_RejectsReentrantCallWhileBusy_WithIcE012()
    {
        var guard = new HostCallGuard(sleep: _ => { });
        using var entered = new ManualResetEventSlim(false);
        using var release = new ManualResetEventSlim(false);

        var first = Task.Run(() => guard.Execute(() =>
        {
            entered.Set();
            release.Wait(TimeSpan.FromSeconds(5));
            return 42;
        }));

        Assert.IsTrue(entered.Wait(TimeSpan.FromSeconds(5)));

        var secondRan = false;
        var second = guard.Execute(() =>
        {
            secondRan = true;
            return 99;
        });

        release.Set();
        var firstResult = first.Result;

        Assert.IsTrue(firstResult.Success);
        Assert.AreEqual(42, firstResult.Value);
        Assert.IsFalse(secondRan);
        Assert.IsFalse(second.Success);
        Assert.AreEqual(ErrorCodes.HostBusyOrEditing, second.ErrorCode);
    }

    [TestMethod]
    public void Execute_RestoresHostStateInFinally_EvenWhenActionThrows()
    {
        var state = new FakeHostStateController();
        var guard = new HostCallGuard(state, sleep: _ => { });

        var result = guard.Execute<int>(() => throw new InvalidOperationException("boom"), suspendHostUi: true);

        Assert.IsFalse(result.Success);
        Assert.AreEqual(1, state.SuspendCount);
        Assert.AreEqual(1, state.RestoreCount);
    }
}
