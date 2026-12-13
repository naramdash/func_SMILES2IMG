using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Rendering;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    internal static bool TryParseIncludeSp(object? arg, out bool includeSp)
    {
        switch (arg)
        {
            case null or ExcelMissing or ExcelEmpty:
                includeSp = false;
                return true;
            case bool b:
                includeSp = b;
                return true;
            case double d when d == 0.0:
                includeSp = false;
                return true;
            case double d when d == 1.0:
                includeSp = true;
                return true;
            case int i when i == 0:
                includeSp = false;
                return true;
            case int i when i == 1:
                includeSp = true;
                return true;
            default:
                includeSp = false;
                return false;
        }
    }

    /// <summary>
    /// Validates Excel-DNA style &amp; highlight arguments and parses them via <see cref="RenderOptions.TryParse"/>.
    /// Rejects non-string values (e.g. legacy booleans/numbers) with #VALUE! and propagates ExcelError inputs.
    /// </summary>
    internal static bool TryParseOptions(
        string funcName,
        object? styleArg,
        object? highlightArg,
        out RenderOptions options,
        out object? excelError)
    {
        options = RenderOptions.Default;
        excelError = null;

        if (styleArg is ExcelError sErr)
        {
            excelError = sErr;
            return false;
        }
        if (highlightArg is ExcelError hErr)
        {
            excelError = hErr;
            return false;
        }

        string? styleText;
        if (styleArg is null or ExcelMissing or ExcelEmpty)
        {
            styleText = null;
        }
        else if (styleArg is string s)
        {
            styleText = s;
        }
        else
        {
            var msg = $"Invalid [style] argument type '{styleArg.GetType().Name}'. Expected key=value text (e.g. \"theme=bw\").";
            DiagnosticLog.Warn(funcName, msg);
            if (AddIn.IsOpen) LogDisplay.WriteLine($"{funcName}: {msg}");
            excelError = ExcelError.ExcelErrorValue;
            return false;
        }

        string? highlightText;
        if (highlightArg is null or ExcelMissing or ExcelEmpty)
        {
            highlightText = null;
        }
        else if (highlightArg is string h)
        {
            highlightText = h;
        }
        else
        {
            var msg = $"Invalid [highlight] argument type '{highlightArg.GetType().Name}'. Expected SMARTS/SMILES text.";
            DiagnosticLog.Warn(funcName, msg);
            if (AddIn.IsOpen) LogDisplay.WriteLine($"{funcName}: {msg}");
            excelError = ExcelError.ExcelErrorValue;
            return false;
        }

        if (!RenderOptions.TryParse(styleText, highlightText, out options, out var errMsg))
        {
            DiagnosticLog.Warn(funcName, errMsg ?? "Invalid render options.");
            if (AddIn.IsOpen) LogDisplay.WriteLine($"{funcName}: {errMsg}");
            excelError = ExcelError.ExcelErrorValue;
            return false;
        }

        return true;
    }

    internal static RenderOptions ParseOptions(string? style = null, string? highlight = null)
        => RenderOptions.Parse(style, highlight);
}
