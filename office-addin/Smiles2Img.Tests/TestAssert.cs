using System;
using System.IO;

namespace Smiles2Img.Tests;

internal static class TestAssert
{
    public static int PassedSuites { get; private set; }
    public static int TotalVerifiedCases { get; private set; }

    public static string SamplesOutputDir
    {
        get
        {
            var baseDir = AppDomain.CurrentDomain.BaseDirectory;
            var addinRoot = Path.GetFullPath(Path.Combine(baseDir, "..", "..", "..", ".."));
            var dir = Directory.Exists(Path.Combine(addinRoot, "Smiles2Img.Tests"))
                ? Path.Combine(addinRoot, "output", "samples")
                : Path.GetFullPath(Path.Combine("office-addin", "output", "samples"));
            Directory.CreateDirectory(dir);
            return dir;
        }
    }

    public static string SamplePath(string fileName) => Path.Combine(SamplesOutputDir, fileName);

    public static void ResetCounters()
    {
        PassedSuites = 0;
        TotalVerifiedCases = 0;
    }

    public static void Check(bool condition, string message)
    {
        if (!condition)
            throw new Exception("Assertion failed: " + message);
    }

    public static void PassSuite(string suiteName)
    {
        PassedSuites++;
        Console.WriteLine($"  [PASS] {suiteName}");
    }

    public static void PassStrictUnitSuite(string suiteName, int verifiedCases, int minimumRequired = 300)
    {
        Check(verifiedCases >= minimumRequired,
            $"{suiteName}: expected at least {minimumRequired} strict unit test cases, got {verifiedCases}");
        PassedSuites++;
        TotalVerifiedCases += verifiedCases;
        Console.WriteLine($"  [PASS] {suiteName} ({verifiedCases} strict cases verified)");
    }

    public static void PrintCategoryHeader(string categoryTitle)
    {
        Console.WriteLine();
        Console.WriteLine("======================================================================");
        Console.WriteLine($"  {categoryTitle}");
        Console.WriteLine("======================================================================");
    }
}
