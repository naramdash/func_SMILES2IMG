using System;
using Microsoft.Win32;

namespace Smiles2Img.Network;

/// <summary>
/// Read-only evaluator for enterprise administrator offline locks configured via
/// the SMILES2IMG_OFFLINE environment variable or HKLM/HKCU Group Policy registry keys.
/// </summary>
public static class EnterprisePolicyLock
{
    public const string EnvOfflineVar = "SMILES2IMG_OFFLINE";
    private const string PolicyRegSubKey = @"SOFTWARE\Policies\func_SMILES2IMG";
    private const string PolicyRegValueName = "OfflineOnly";

    public static bool TryGetLockReason(bool? envOverride, bool? gpoOverride, out string reason)
    {
        if (envOverride.HasValue)
        {
            if (envOverride.Value)
            {
                reason = $"Environment variable {EnvOfflineVar}=1";
                return true;
            }
        }
        else
        {
            var envVal = Environment.GetEnvironmentVariable(EnvOfflineVar);
            if (IsTruthyFlag(envVal))
            {
                reason = $"Environment variable {EnvOfflineVar}=1";
                return true;
            }
        }

        if (gpoOverride.HasValue)
        {
            if (gpoOverride.Value)
            {
                reason = "Administrator Policy (GPO OfflineOnly=1)";
                return true;
            }
            reason = "";
            return false;
        }

        if (IsRegistryOfflinePolicySet(Registry.LocalMachine))
        {
            reason = "Administrator Policy (HKLM GPO)";
            return true;
        }
        if (IsRegistryOfflinePolicySet(Registry.CurrentUser))
        {
            reason = "Administrator Policy (HKCU GPO)";
            return true;
        }

        reason = "";
        return false;
    }

    private static bool IsTruthyFlag(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return false;
        var v = value!.Trim();
        return v == "1" ||
               string.Equals(v, "true", StringComparison.OrdinalIgnoreCase) ||
               string.Equals(v, "yes", StringComparison.OrdinalIgnoreCase) ||
               string.Equals(v, "on", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsRegistryOfflinePolicySet(RegistryKey root)
    {
        try
        {
            using var key = root.OpenSubKey(PolicyRegSubKey, writable: false);
            if (key == null) return false;
            var val = key.GetValue(PolicyRegValueName);
            if (val is int dword) return dword != 0;
            if (val is long qword) return qword != 0;
            if (val is string s) return IsTruthyFlag(s);
        }
        catch { }
        return false;
    }
}
