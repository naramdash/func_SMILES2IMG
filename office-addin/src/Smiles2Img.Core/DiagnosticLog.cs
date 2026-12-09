using System;
using System.Collections.Generic;
using System.Diagnostics;

namespace Smiles2Img;

/// <summary>
/// Thread-safe lightweight diagnostic ring buffer (200 entries) bridging Core warnings/errors
/// to Debug output and host-specific diagnostic surfaces (e.g. Excel LogDisplay).
/// </summary>
public static class DiagnosticLog
{
    private const int Capacity = 200;
    private static readonly object Sync = new();
    private static readonly Queue<string> Entries = new(Capacity);

    /// <summary>
    /// Optional host sink (e.g. ExcelDna.Logging.LogDisplay.WriteLine) attached during host startup.
    /// </summary>
    public static Action<string>? ExternalSink { get; set; }

    public static void Info(string category, string message) => Write("INFO", category, message);
    public static void Warn(string category, string message) => Write("WARN", category, message);
    public static void Error(string category, string message) => Write("ERROR", category, message);

    private static void Write(string level, string category, string message)
    {
        if (string.IsNullOrWhiteSpace(message)) return;
        string line = $"[{DateTime.Now:HH:mm:ss}] [{level}] [{category}] {message}";

        lock (Sync)
        {
            if (Entries.Count >= Capacity)
                Entries.Dequeue();
            Entries.Enqueue(line);
        }

        Debug.WriteLine(line);
        try
        {
            ExternalSink?.Invoke(line);
        }
        catch { }
    }

    public static string[] GetRecentEntries()
    {
        lock (Sync)
            return Entries.ToArray();
    }

    public static void Clear()
    {
        lock (Sync)
            Entries.Clear();
    }
}
