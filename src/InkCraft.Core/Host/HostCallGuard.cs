using System;
using System.Runtime.InteropServices;
using System.Threading;

namespace InkCraft.Core.Host;

public sealed class GuardResult<T>
{
    public bool Success { get; }
    public T? Value { get; }
    public string? ErrorCode { get; }
    public string? ErrorMessage { get; }
    public Exception? Exception { get; }

    private GuardResult(bool success, T? value, string? errorCode, string? errorMessage, Exception? exception)
    {
        Success = success;
        Value = value;
        ErrorCode = errorCode;
        ErrorMessage = errorMessage;
        Exception = exception;
    }

    public static GuardResult<T> Ok(T value) => new(true, value, null, null, null);

    public static GuardResult<T> Fail(string errorCode, string message, Exception? ex = null) =>
        new(false, default, errorCode, message, ex);
}

public sealed class HostCallGuard
{
    public const int RpcECallRejected = unchecked((int)0x80010001);
    public const int RpcEServerCallRetryLater = unchecked((int)0x8001010A);
    public const int DefaultMaxRetries = 2;
    public const int DefaultRetryDelayMs = 150;

    private readonly IHostStateController? _stateController;
    private readonly Action<int> _sleep;
    private readonly int _maxRetries;
    private readonly int _retryDelayMs;
    private int _isBusy;

    public HostCallGuard(
        IHostStateController? stateController = null,
        Action<int>? sleep = null,
        int maxRetries = DefaultMaxRetries,
        int retryDelayMs = DefaultRetryDelayMs)
    {
        _stateController = stateController;
        _sleep = sleep ?? Thread.Sleep;
        _maxRetries = Math.Max(0, maxRetries);
        _retryDelayMs = Math.Max(0, retryDelayMs);
    }

    public GuardResult<T> Execute<T>(Func<T> action, bool suspendHostUi = false)
    {
        if (action == null)
        {
            throw new ArgumentNullException(nameof(action));
        }

        if (Interlocked.CompareExchange(ref _isBusy, 1, 0) != 0)
        {
            return GuardResult<T>.Fail(
                ErrorCodes.HostBusyOrEditing,
                "上一项操作正在执行，请稍候再试。");
        }

        var suspended = false;
        try
        {
            for (var attempt = 0; attempt <= _maxRetries; attempt++)
            {
                try
                {
                    if (suspendHostUi && !suspended && _stateController != null)
                    {
                        _stateController.Suspend();
                        suspended = true;
                    }

                    var value = action();
                    return GuardResult<T>.Ok(value);
                }
                catch (COMException comEx) when (IsBusyComError(comEx.ErrorCode))
                {
                    if (attempt < _maxRetries)
                    {
                        _sleep(_retryDelayMs);
                        continue;
                    }

                    return GuardResult<T>.Fail(
                        ErrorCodes.HostBusyOrEditing,
                        "Excel 正处于单元格编辑态或忙态，请先按 Enter 或 Esc 退出编辑模式后重试。",
                        comEx);
                }
                catch (Exception ex)
                {
                    return GuardResult<T>.Fail("IC-ERR", ex.Message, ex);
                }
            }

            return GuardResult<T>.Fail(
                ErrorCodes.HostBusyOrEditing,
                "Excel 忙态重试耗尽，请按 Enter 或 Esc 后重试。");
        }
        finally
        {
            if (suspended && _stateController != null)
            {
                try { _stateController.Restore(); } catch { /* best-effort restore */ }
            }
            Interlocked.Exchange(ref _isBusy, 0);
        }
    }

    public static bool IsBusyComError(int hresult) =>
        hresult == RpcECallRejected || hresult == RpcEServerCallRetryLater;
}
