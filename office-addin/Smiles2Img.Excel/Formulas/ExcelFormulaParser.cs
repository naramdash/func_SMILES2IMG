using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace Smiles2Img.Excel.Formulas;

/// <summary>
/// Formula classification, top-level argument splitting, string-literal parsing, and A1 reference
/// validation helpers for Excel SMILES UDF formulas.
/// </summary>
public static partial class ExcelFormulaRewriter
{
    private static readonly HashSet<string> ImageFunctionNames = new(StringComparer.OrdinalIgnoreCase)
    {
        "SMILES2IMG",
        "SMILES2IMG.FLOAT"
    };

    private static readonly Regex CompositeImageCallRegex = new(
        @"(?<![A-Za-z0-9_.])(?:_xll\.)?SMILES2IMG(?:\.FLOAT)?\s*\(",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex NativeImageCallRegex = new(
        @"(?<![A-Za-z0-9_.])(?:_xll\.)?SMILES2IMG\s*\(",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex FloatImageCallRegex = new(
        @"(?<![A-Za-z0-9_.])(?:_xll\.)?SMILES2IMG\.FLOAT\s*\(",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex NameLookupCallRegex = new(
        @"(?<![A-Za-z0-9_.])(?:_xll\.)?(?:NAME2SMILES|SMILES2NAME|CAS2SMILES|SMILES2CAS|CAS2NAME|NAME2CAS)\s*\(",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex SingleCellReferenceRegex = new(
        @"^(?:(?:(?:'(?:''|[^'\[\]])+')|(?:[^\s'""()+\-*/&=<>,:\[\]!^%;{}\\]+))!)?\$?(?<col>[A-Za-z]{1,3})\$?(?<row>[1-9][0-9]{0,6})$",
        RegexOptions.Compiled);

    /// <summary>
    /// Returns true when the Excel formula invokes any 2D image UDF (SMILES2IMG
    /// or SMILES2IMG.FLOAT) outside string literals and quoted sheet names.
    /// </summary>
    public static bool ContainsImageFormula(string? formula)
    {
        if (string.IsNullOrWhiteSpace(formula)) return false;
        var trimmed = formula!.Trim();
        return trimmed.StartsWith("=", StringComparison.Ordinal) && ContainsImageCallOutsideStrings(trimmed);
    }

    /// <summary>
    /// Returns true when the Excel formula invokes the native in-cell SMILES2IMG(...) UDF
    /// outside string literals and quoted sheet names (excluding SMILES2IMG.FLOAT).
    /// </summary>
    public static bool ContainsNativeImageFormula(string? formula)
    {
        if (string.IsNullOrWhiteSpace(formula)) return false;
        var trimmed = formula!.Trim();
        return trimmed.StartsWith("=", StringComparison.Ordinal) &&
               NativeImageCallRegex.IsMatch(StripFormulaLiteralsAndQuotedSheets(trimmed));
    }

    /// <summary>
    /// Returns true when the Excel formula invokes SMILES2IMG.FLOAT(...)
    /// outside string literals and quoted sheet names.
    /// </summary>
    public static bool ContainsFloatImageFormula(string? formula)
    {
        if (string.IsNullOrWhiteSpace(formula)) return false;
        var trimmed = formula!.Trim();
        return trimmed.StartsWith("=", StringComparison.Ordinal) &&
               FloatImageCallRegex.IsMatch(StripFormulaLiteralsAndQuotedSheets(trimmed));
    }

    /// <summary>
    /// Returns true when the Excel formula invokes any PubChem-capable name/CAS lookup UDF
    /// (NAME2SMILES, SMILES2NAME, CAS2SMILES, SMILES2CAS, CAS2NAME, NAME2CAS — including
    /// composed =SMILES2IMG(NAME2SMILES(...)) / =SMILES2IMG(CAS2SMILES(...))) outside string literals.
    /// </summary>
    public static bool IsNameLookupFormula(string? formula)
    {
        if (string.IsNullOrWhiteSpace(formula)) return false;
        var trimmed = formula!.Trim();
        if (!trimmed.StartsWith("=", StringComparison.Ordinal)) return false;
        return NameLookupCallRegex.IsMatch(StripFormulaLiteralsAndQuotedSheets(trimmed));
    }

    private static bool TryParseStandaloneImageFormula(
        string? formula,
        out FormulaRewriteStatus failureStatus,
        out string prefix,
        out string funcName,
        out List<string> args)
    {
        failureStatus = FormulaRewriteStatus.NotApplicable;
        prefix = "";
        funcName = "";
        args = new List<string>();

        if (string.IsNullOrWhiteSpace(formula))
            return false;

        var trimmed = formula!.Trim();
        if (!trimmed.StartsWith("=", StringComparison.Ordinal))
            return false;

        if (!TryParseTopLevelCall(trimmed, out prefix, out funcName, out var openParenIdx) ||
            !ImageFunctionNames.Contains(funcName))
        {
            failureStatus = ContainsImageCallOutsideStrings(trimmed)
                ? FormulaRewriteStatus.SkippedComposite
                : FormulaRewriteStatus.NotApplicable;
            return false;
        }

        if (!TrySplitTopLevelArguments(trimmed, openParenIdx, out args, out var closeParenIdx))
        {
            failureStatus = FormulaRewriteStatus.SkippedComposite;
            return false;
        }

        // Require the closing parenthesis to end the formula expression cleanly (ignoring trailing whitespace).
        for (int i = closeParenIdx + 1; i < trimmed.Length; i++)
        {
            if (!char.IsWhiteSpace(trimmed[i]))
            {
                failureStatus = FormulaRewriteStatus.SkippedComposite;
                return false;
            }
        }

        if (args.Count < 1 || string.IsNullOrWhiteSpace(args[0]))
        {
            failureStatus = FormulaRewriteStatus.SkippedComposite;
            return false;
        }

        return true;
    }

    /// <summary>
    /// Extracts top-level function name and raw argument expressions (up to 3 args) from a standalone
    /// SMILES2IMG (or SMILES2IMG.FLOAT) formula for WYSIWYG Copy SVG and Style Editor preload.
    /// </summary>
    public static bool TryExtractTopLevelArgs(
        string? formula,
        out string funcName,
        out string arg1,
        out string arg2,
        out string arg3)
    {
        funcName = "";
        arg1 = "";
        arg2 = "";
        arg3 = "";
        if (!TryParseStandaloneImageFormula(formula, out _, out _, out var fn, out var args))
            return false;

        funcName = fn;
        arg1 = args[0].Trim();
        arg2 = args.Count >= 2 ? args[1].Trim() : "";
        arg3 = args.Count >= 3 ? args[2].Trim() : "";
        return true;
    }

    /// <summary>
    /// Unwraps a nested single-argument bridge call such as <c>INCHI2SMILES(A2)</c>, <c>NAME2SMILES("Aspirin")</c>,
    /// or <c>CAS2SMILES("50-78-2")</c> passed as argument 1 of an image formula, enabling Copy / Molecule Info /
    /// Style Editor resolution without mutating the upstream source cell.
    /// </summary>
    public static bool TryUnwrapNestedBridgeCall(
        string? argExpression,
        out string bridgeFuncName,
        out string innerArg)
    {
        bridgeFuncName = "";
        innerArg = "";
        if (string.IsNullOrWhiteSpace(argExpression))
            return false;

        var trimmed = argExpression!.Trim();
        if (!TryParseTopLevelCall("=" + trimmed, out _, out var fn, out var openParenInPrefixed))
            return false;

        if (!fn.Equals("INCHI2SMILES", StringComparison.OrdinalIgnoreCase) &&
            !fn.Equals("NAME2SMILES", StringComparison.OrdinalIgnoreCase) &&
            !fn.Equals("CAS2SMILES", StringComparison.OrdinalIgnoreCase))
            return false;

        int openParenIdx = openParenInPrefixed - 1;
        if (!TrySplitTopLevelArguments(trimmed, openParenIdx, out var innerArgs, out var closeParenIdx))
            return false;

        for (int i = closeParenIdx + 1; i < trimmed.Length; i++)
        {
            if (!char.IsWhiteSpace(trimmed[i]))
                return false;
        }

        if (innerArgs.Count != 1 || string.IsNullOrWhiteSpace(innerArgs[0]))
            return false;

        bridgeFuncName = fn.ToUpperInvariant();
        innerArg = innerArgs[0].Trim();
        return true;
    }

    private static bool TryParseTopLevelCall(
        string trimmedFormula,
        out string prefix,
        out string funcName,
        out int openParenIdx)
    {
        prefix = "";
        funcName = "";
        openParenIdx = -1;

        int i = 1; // skip '='
        while (i < trimmedFormula.Length && char.IsWhiteSpace(trimmedFormula[i])) i++;

        var prefixSb = new StringBuilder();
        if (i < trimmedFormula.Length && trimmedFormula[i] == '@')
        {
            prefixSb.Append('@');
            i++;
            while (i < trimmedFormula.Length && char.IsWhiteSpace(trimmedFormula[i])) i++;
        }

        if (i + 5 <= trimmedFormula.Length &&
            trimmedFormula.Substring(i, 5).Equals("_xll.", StringComparison.OrdinalIgnoreCase))
        {
            prefixSb.Append(trimmedFormula, i, 5);
            i += 5;
        }

        int nameStart = i;
        while (i < trimmedFormula.Length && IsFunctionNameChar(trimmedFormula[i])) i++;
        if (i == nameStart)
            return false;

        var name = trimmedFormula.Substring(nameStart, i - nameStart);
        while (i < trimmedFormula.Length && char.IsWhiteSpace(trimmedFormula[i])) i++;
        if (i >= trimmedFormula.Length || trimmedFormula[i] != '(')
            return false;

        prefix = prefixSb.ToString();
        funcName = name;
        openParenIdx = i;
        return true;
    }

    private static bool IsFunctionNameChar(char ch) =>
        char.IsLetterOrDigit(ch) || ch == '_' || ch == '.';

    private static bool TrySplitTopLevelArguments(
        string text,
        int openParenIdx,
        out List<string> args,
        out int closeParenIdx)
    {
        args = new List<string>();
        closeParenIdx = -1;

        int argStart = openParenIdx + 1;
        int parenDepth = 0;
        int braceDepth = 0;
        bool inString = false;
        bool inSingleQuote = false;

        for (int i = openParenIdx + 1; i < text.Length; i++)
        {
            char ch = text[i];

            if (inString)
            {
                if (ch == '"')
                {
                    if (i + 1 < text.Length && text[i + 1] == '"')
                    {
                        i++; // skip escaped quote
                        continue;
                    }
                    inString = false;
                }
                continue;
            }

            if (inSingleQuote)
            {
                if (ch == '\'')
                {
                    if (i + 1 < text.Length && text[i + 1] == '\'')
                    {
                        i++; // skip escaped apostrophe in sheet name
                        continue;
                    }
                    inSingleQuote = false;
                }
                continue;
            }

            if (ch == '"')
            {
                inString = true;
            }
            else if (ch == '\'')
            {
                inSingleQuote = true;
            }
            else if (ch == '{')
            {
                braceDepth++;
            }
            else if (ch == '}' && braceDepth > 0)
            {
                braceDepth--;
            }
            else if (ch == '(')
            {
                parenDepth++;
            }
            else if (ch == ')')
            {
                if (parenDepth == 0 && braceDepth == 0)
                {
                    args.Add(text.Substring(argStart, i - argStart));
                    closeParenIdx = i;
                    return true;
                }
                if (parenDepth > 0)
                    parenDepth--;
            }
            else if (ch == ',' && parenDepth == 0 && braceDepth == 0)
            {
                args.Add(text.Substring(argStart, i - argStart));
                argStart = i + 1;
            }
        }

        return false;
    }

    private static bool ContainsImageCallOutsideStrings(string formula) =>
        CompositeImageCallRegex.IsMatch(StripFormulaLiteralsAndQuotedSheets(formula));

    private static string StripFormulaLiteralsAndQuotedSheets(string formula)
    {
        // Strip double-quoted string literals and single-quoted sheet names ('SMILES2IMG(1)'!A1)
        // so literals or sheet names mentioning a UDF aren't misclassified as real calls.
        var stripped = new StringBuilder(formula.Length);
        bool inString = false;
        bool inQuotedSheet = false;
        for (int i = 0; i < formula.Length; i++)
        {
            char ch = formula[i];
            if (inString)
            {
                if (ch == '"')
                {
                    if (i + 1 < formula.Length && formula[i + 1] == '"')
                    {
                        i++;
                        continue;
                    }
                    inString = false;
                }
                stripped.Append(' ');
            }
            else if (inQuotedSheet)
            {
                if (ch == '\'')
                {
                    if (i + 1 < formula.Length && formula[i + 1] == '\'')
                    {
                        i++;
                        continue;
                    }
                    inQuotedSheet = false;
                }
                stripped.Append(' ');
            }
            else if (ch == '"')
            {
                inString = true;
                stripped.Append(' ');
            }
            else if (ch == '\'')
            {
                inQuotedSheet = true;
                stripped.Append(' ');
            }
            else
            {
                stripped.Append(ch);
            }
        }

        return stripped.ToString();
    }

    internal static bool TryUnquoteExcelString(string raw, out string value)
    {
        value = "";
        if (string.IsNullOrEmpty(raw) || raw.Length < 2 || raw[0] != '"' || raw[raw.Length - 1] != '"')
            return false;

        var sb = new StringBuilder(raw.Length - 2);
        for (int i = 1; i < raw.Length; i++)
        {
            char ch = raw[i];
            if (ch == '"')
            {
                if (i + 1 < raw.Length && raw[i + 1] == '"')
                {
                    sb.Append('"');
                    i++;
                    continue;
                }
                // Closing quote must be the final character of raw.
                if (i == raw.Length - 1)
                {
                    value = sb.ToString();
                    return true;
                }
                return false;
            }
            sb.Append(ch);
        }
        return false;
    }

    internal static string QuoteExcelString(string text) =>
        "\"" + (text ?? "").Replace("\"", "\"\"") + "\"";

    /// <summary>
    /// Parses a pure Excel string literal expression (a single quoted string or <c>&amp;</c>-concatenated
    /// string literals such as <c>"chunk1"&amp;"chunk2"</c>). Returns false when any cell reference,
    /// function call, or non-string token is present.
    /// </summary>
    internal static bool TryParseExcelStringExpression(string? expression, out string value)
    {
        value = "";
        if (string.IsNullOrWhiteSpace(expression))
            return false;

        var text = expression!.Trim();
        int i = 0;
        int chunkCount = 0;
        var sb = new StringBuilder(text.Length);

        while (i < text.Length)
        {
            if (chunkCount > 0)
            {
                while (i < text.Length && char.IsWhiteSpace(text[i])) i++;
                if (i >= text.Length || text[i] != '&')
                    return false;
                i++;
                while (i < text.Length && char.IsWhiteSpace(text[i])) i++;
            }

            if (i >= text.Length || text[i] != '"')
                return false;
            i++;

            bool closed = false;
            while (i < text.Length)
            {
                char ch = text[i++];
                if (ch == '"')
                {
                    if (i < text.Length && text[i] == '"')
                    {
                        sb.Append('"');
                        i++;
                        continue;
                    }
                    closed = true;
                    break;
                }
                sb.Append(ch);
            }

            if (!closed)
                return false;

            chunkCount++;
            while (i < text.Length && char.IsWhiteSpace(text[i])) i++;
        }

        if (chunkCount == 0)
            return false;

        value = sb.ToString();
        return true;
    }

    /// <summary>
    /// Returns true when the cell formula is a pure string-literal formula such as <c>="CCO"</c>
    /// or <c>="chunk1"&amp;"chunk2"</c>.
    /// </summary>
    internal static bool TryParseStringLiteralFormula(string? formula, out string value)
    {
        value = "";
        if (string.IsNullOrWhiteSpace(formula))
            return false;

        var trimmed = formula!.Trim();
        if (!trimmed.StartsWith("=", StringComparison.Ordinal))
            return false;

        return TryParseExcelStringExpression(trimmed.Substring(1), out value);
    }

    /// <summary>
    /// Returns true when <paramref name="expression"/> is strictly a single A1 cell reference
    /// within the current workbook (e.g. <c>A2</c>, <c>$A$2</c>, <c>Sheet1!A2</c>, <c>'Sheet 1'!$B$12</c>),
    /// rejecting ranges, operators, function calls, and external workbook references.
    /// </summary>
    internal static bool IsSingleCellReference(string? expression)
    {
        if (string.IsNullOrWhiteSpace(expression))
            return false;

        var trimmed = expression!.Trim();
        var m = SingleCellReferenceRegex.Match(trimmed);
        if (!m.Success)
            return false;

        var colText = m.Groups["col"].Value;
        int colNum = 0;
        for (int i = 0; i < colText.Length; i++)
        {
            char upper = char.ToUpperInvariant(colText[i]);
            colNum = (colNum * 26) + (upper - 'A' + 1);
        }
        if (colNum < 1 || colNum > 16384) // Excel max column XFD = 16384
            return false;

        if (!int.TryParse(m.Groups["row"].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int rowNum) ||
            rowNum < 1 || rowNum > 1048576) // Excel max row = 1,048,576
            return false;

        return true;
    }
}
