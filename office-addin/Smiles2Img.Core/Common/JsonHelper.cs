using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Web.Script.Serialization;

namespace Smiles2Img.Common;

/// <summary>
/// Shared thread-safe JSON serialization wrapper around .NET Framework's JavaScriptSerializer
/// (using [ThreadStatic] per-thread instances) plus typed dictionary lookup helpers.
/// </summary>
internal static class JsonHelper
{
    [ThreadStatic]
    private static JavaScriptSerializer? _serializer;

    private static JavaScriptSerializer Serializer =>
        _serializer ??= new JavaScriptSerializer { MaxJsonLength = int.MaxValue };

    public static object? DeserializeObject(string json)
        => Serializer.DeserializeObject(json);

    public static T? Deserialize<T>(string json) where T : class
        => Serializer.Deserialize<T>(json);

    public static string Serialize(object? obj)
        => Serializer.Serialize(obj);

    public static bool TryGetDict(Dictionary<string, object>? dict, string key, out Dictionary<string, object>? value)
    {
        if (dict != null && dict.TryGetValue(key, out var raw) && raw is Dictionary<string, object> nested)
        {
            value = nested;
            return true;
        }
        value = null;
        return false;
    }

    public static bool TryGetList(Dictionary<string, object>? dict, string key, out ArrayList? value)
    {
        if (dict != null && dict.TryGetValue(key, out var raw) && raw is ArrayList list)
        {
            value = list;
            return true;
        }
        value = null;
        return false;
    }

    public static string? GetString(Dictionary<string, object>? dict, string key)
    {
        if (dict != null && dict.TryGetValue(key, out var raw) && raw is string s)
            return s;
        return null;
    }

    public static bool GetBool(Dictionary<string, object>? dict, string key, bool defaultValue = false)
    {
        if (dict != null && dict.TryGetValue(key, out var raw) && raw is bool b)
            return b;
        return defaultValue;
    }

    public static string? GetTrimmedString(Dictionary<string, object>? dict, string key)
    {
        if (dict != null && dict.TryGetValue(key, out var raw) && raw != null)
            return raw.ToString()?.Trim();
        return null;
    }

    public static bool TryGetDouble(Dictionary<string, object>? dict, string key, out double value)
    {
        if (dict != null && dict.TryGetValue(key, out var raw) && raw != null)
        {
            var s = Convert.ToString(raw, CultureInfo.InvariantCulture);
            if (!string.IsNullOrWhiteSpace(s) &&
                double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out value))
            {
                return true;
            }
        }
        value = 0;
        return false;
    }

    public static bool TryGetBoolIgnoreCase(Dictionary<string, object>? dict, string key, out bool value)
    {
        if (dict != null)
        {
            foreach (var kvp in dict)
            {
                if (string.Equals(kvp.Key, key, StringComparison.OrdinalIgnoreCase) && kvp.Value is bool b)
                {
                    value = b;
                    return true;
                }
            }
        }
        value = false;
        return false;
    }
}
