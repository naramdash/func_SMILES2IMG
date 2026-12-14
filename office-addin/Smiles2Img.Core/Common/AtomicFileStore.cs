using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Threading;

namespace Smiles2Img.Common;

/// <summary>
/// Cross-process mutex-protected atomic file operations (write-temp-then-replace, read-merge-write, delete)
/// shared across user preferences and PubChem persistent disk caches.
/// </summary>
internal static class AtomicFileStore
{
    public static void ExecuteWithMutex(string mutexName, int timeoutMs, Action action)
    {
        using var mutex = new Mutex(false, mutexName);
        bool acquired = false;
        try
        {
            try { acquired = mutex.WaitOne(timeoutMs); }
            catch (AbandonedMutexException) { acquired = true; }

            action();
        }
        finally
        {
            if (acquired)
            {
                try { mutex.ReleaseMutex(); } catch { }
            }
        }
    }

    public static DateTime? WriteTextAtomic(string path, string content, string mutexName, int timeoutMs = 1500)
    {
        try
        {
            var dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrWhiteSpace(dir))
                Directory.CreateDirectory(dir!);

            DateTime? writtenUtc = null;
            ExecuteWithMutex(mutexName, timeoutMs, () =>
            {
                ReplaceFileWithUtf8Text(path, content);
                writtenUtc = File.GetLastWriteTimeUtc(path);
            });
            return writtenUtc;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// Acquires the named cross-process mutex, reads any existing JSON dictionary on disk,
    /// invokes <paramref name="mergeAndBuild"/> to merge in-process entries with concurrent
    /// Office-process writes, and atomically replaces the target file.
    /// </summary>
    public static bool MergeAndWriteJsonAtomic(
        string path,
        string mutexName,
        Func<Dictionary<string, string[]>?, Dictionary<string, string[]>> mergeAndBuild,
        int timeoutMs = 1500)
    {
        try
        {
            var dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrWhiteSpace(dir))
                Directory.CreateDirectory(dir!);

            ExecuteWithMutex(mutexName, timeoutMs, () =>
            {
                Dictionary<string, string[]>? existing = null;
                try
                {
                    if (File.Exists(path))
                    {
                        var existingJson = File.ReadAllText(path, Encoding.UTF8);
                        existing = JsonHelper.Deserialize<Dictionary<string, string[]>>(existingJson);
                    }
                }
                catch { }

                var merged = mergeAndBuild(existing);
                var json = JsonHelper.Serialize(merged);
                ReplaceFileWithUtf8Text(path, json);
            });
            return true;
        }
        catch
        {
            return false;
        }
    }

    public static void DeleteFilesWithMutex(IEnumerable<string> paths, string mutexName, int timeoutMs = 1500)
    {
        try
        {
            ExecuteWithMutex(mutexName, timeoutMs, () =>
            {
                foreach (var path in paths)
                {
                    try { if (File.Exists(path)) File.Delete(path); } catch { }
                }
            });
        }
        catch { }
    }

    private static void ReplaceFileWithUtf8Text(string path, string content)
    {
        var tempPath = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.WriteAllText(tempPath, content, Encoding.UTF8);
            if (File.Exists(path))
                File.Replace(tempPath, path, null);
            else
                File.Move(tempPath, path);
        }
        finally
        {
            try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
        }
    }
}
