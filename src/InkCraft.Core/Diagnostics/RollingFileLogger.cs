using System;
using System.IO;
using System.Linq;
using System.Text;

namespace InkCraft.Core.Diagnostics;

public enum InkCraftLogLevel
{
    Error = 0,
    Warn = 1,
    Info = 2
}

public sealed class RollingFileLogger
{
    public const long DefaultMaxBytes = 2L * 1024L * 1024L;
    public const int DefaultMaxArchives = 3;

    private readonly string _logPath;
    private readonly long _maxBytes;
    private readonly int _maxArchives;
    private readonly InkCraftLogLevel _minLevel;
    private readonly object _sync = new();

    public RollingFileLogger(
        string? logPath = null,
        long maxBytes = DefaultMaxBytes,
        int maxArchives = DefaultMaxArchives,
        InkCraftLogLevel minLevel = InkCraftLogLevel.Warn)
    {
        _logPath = string.IsNullOrWhiteSpace(logPath) ? GetDefaultLogPath() : logPath!;
        _maxBytes = Math.Max(256, maxBytes);
        _maxArchives = Math.Max(1, maxArchives);
        _minLevel = minLevel;
    }

    public static string GetDefaultLogPath()
    {
        var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        return Path.Combine(localAppData, "InkCraft", "logs", "inkcraft.log");
    }

    public static InkCraftLogLevel ParseLevel(string? level) => (level ?? string.Empty).Trim().ToLowerInvariant() switch
    {
        "error" => InkCraftLogLevel.Error,
        "info" => InkCraftLogLevel.Info,
        _ => InkCraftLogLevel.Warn
    };

    public void Error(string message) => Write(InkCraftLogLevel.Error, message);
    public void Warn(string message) => Write(InkCraftLogLevel.Warn, message);
    public void Info(string message) => Write(InkCraftLogLevel.Info, message);

    public void Write(InkCraftLogLevel level, string message)
    {
        if (level > _minLevel) return;
        lock (_sync)
        {
            try
            {
                var dir = Path.GetDirectoryName(_logPath);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

                var line = $"{DateTimeOffset.Now:yyyy-MM-dd HH:mm:ss} [{level.ToString().ToUpperInvariant()}] {PathRedactor.Redact(message ?? string.Empty)}{Environment.NewLine}";
                RotateIfNeeded(Encoding.UTF8.GetByteCount(line));
                File.AppendAllText(_logPath, line, new UTF8Encoding(false));
            }
            catch { /* logging must never crash host */ }
        }
    }

    public string ReadLastErrorRedacted()
    {
        lock (_sync)
        {
            try
            {
                string? fallbackLine = null;
                for (var archive = 0; archive <= _maxArchives; archive++)
                {
                    var path = archive == 0 ? _logPath : $"{_logPath}.{archive}";
                    if (!File.Exists(path)) continue;
                    var lines = File.ReadAllLines(path, Encoding.UTF8);
                    var err = lines.LastOrDefault(l => l.Contains("[ERROR]"));
                    if (!string.IsNullOrEmpty(err))
                    {
                        return PathRedactor.Redact(err!);
                    }
                    if (archive == 0)
                    {
                        fallbackLine = lines.LastOrDefault();
                    }
                }
                return string.IsNullOrEmpty(fallbackLine) ? "(无错误日志)" : PathRedactor.Redact(fallbackLine!);
            }
            catch
            {
                return "(日志不可读)";
            }
        }
    }

    private void RotateIfNeeded(int incomingBytes)
    {
        if (!File.Exists(_logPath)) return;
        var info = new FileInfo(_logPath);
        if (info.Length + incomingBytes <= _maxBytes) return;

        var oldest = $"{_logPath}.{_maxArchives}";
        if (File.Exists(oldest)) File.Delete(oldest);

        for (var i = _maxArchives - 1; i >= 1; i--)
        {
            var src = $"{_logPath}.{i}";
            var dst = $"{_logPath}.{i + 1}";
            if (File.Exists(src)) File.Move(src, dst);
        }

        File.Move(_logPath, $"{_logPath}.1");
    }
}
