using System;
using System.ComponentModel;
using System.Runtime.InteropServices;

namespace Smiles2Img.Rendering;

/// <summary>
/// Shared Win32 native DLL loading helper (GetModuleHandleW / LoadLibraryExW / LoadLibraryW)
/// used by NativeIndigo and NativeRdkit.
/// </summary>
internal static class NativeLibraryLoader
{
    private const uint LoadWithAlteredSearchPath = 0x00000008;
    private const uint SearchDllDirectory = 0x00000100;
    private const uint SearchDefaultDirectories = 0x00001000;

    public static IntPtr GetLoadedModuleHandle(string dllName)
        => GetModuleHandle(dllName);

    public static bool IsModuleLoaded(string dllName)
        => GetModuleHandle(dllName) != IntPtr.Zero;

    public static bool TryLoadLibrary(string dllPath, out int lastWin32Error)
    {
        if (LoadLibraryEx(dllPath, IntPtr.Zero, LoadWithAlteredSearchPath) != IntPtr.Zero ||
            LoadLibraryEx(dllPath, IntPtr.Zero, SearchDllDirectory | SearchDefaultDirectories) != IntPtr.Zero ||
            LoadLibrary(dllPath) != IntPtr.Zero)
        {
            lastWin32Error = 0;
            return true;
        }
        lastWin32Error = Marshal.GetLastWin32Error();
        return false;
    }

    public static void LoadLibraryOrThrow(string dllPath, string errorMessagePrefix)
    {
        if (!TryLoadLibrary(dllPath, out var error))
            throw new Win32Exception(error, errorMessagePrefix + dllPath);
    }

    [DllImport("kernel32.dll", EntryPoint = "GetModuleHandleW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr GetModuleHandle(string lpModuleName);

    [DllImport("kernel32.dll", EntryPoint = "LoadLibraryExW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr LoadLibraryEx(string fileName, IntPtr file, uint flags);

    [DllImport("kernel32.dll", EntryPoint = "LoadLibraryW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr LoadLibrary(string fileName);
}
