using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using Smiles2Img.Rendering;

namespace Smiles2Img.Excel.Formulas;

public enum FormulaRewriteStatus
{
    NotApplicable = 0,
    Updated = 1,
    SkippedComposite = 2
}

public enum InCellEditMode
{
    InsertNewImageFormula = 0,
    EditImageFormulaLiteral = 1,
    EditReferencedSourceCell = 2,
    EditPlainTextString = 3,
    EditStringLiteralFormula = 4,
    Blocked = 5
}

public enum ReferencedCellWriteKind
{
    None = 0,
    PlainText = 1,
    StringLiteralFormula = 2
}

public readonly struct ReferencedCellSnapshot
{
    public bool Found { get; }
    public bool IsSameCell { get; }
    public string DisplayAddress { get; }
    public string Formula { get; }
    public string Value { get; }

    public ReferencedCellSnapshot(
        bool found,
        bool isSameCell,
        string displayAddress,
        string formula,
        string value)
    {
        Found = found;
        IsSameCell = isSameCell;
        DisplayAddress = displayAddress ?? "";
        Formula = formula ?? "";
        Value = value ?? "";
    }
}

public sealed class InCellEditPlan
{
    public InCellEditMode Mode { get; set; }
    public string InitialInput { get; set; } = "";
    public string? ReferencedAddress { get; set; }
    public string? ReferencedDisplayAddress { get; set; }
    public ReferencedCellWriteKind ReferencedWriteKind { get; set; }
    public string? BlockMessage { get; set; }
    public bool PreserveFloat { get; set; }
}

public readonly struct InCellEditWriteResult
{
    public bool WriteToReferencedCell { get; }
    public bool WriteFormula { get; }
    public string Content { get; }
    public string? UpdatedCallerFormula { get; }
    public bool AutoResizeCell { get; }

    public InCellEditWriteResult(
        bool writeToReferencedCell,
        bool writeFormula,
        string content,
        string? updatedCallerFormula,
        bool autoResizeCell)
    {
        WriteToReferencedCell = writeToReferencedCell;
        WriteFormula = writeFormula;
        Content = content ?? "";
        UpdatedCallerFormula = updatedCallerFormula;
        AutoResizeCell = autoResizeCell;
    }
}

/// <summary>
/// Lossless Excel formula argument parser and v2 key=value style rewriter for 3-arg SMILES image UDFs
/// (SMILES2IMG and SMILES2IMG.FLOAT).
/// Preserves argument 1 (including nested bridge calls such as NAME2SMILES(A2), INCHI2SMILES(A2), and cell references),
/// non-theme style tokens (label=, weight=, size=, rot=, align=, hl-color=), dynamic style expressions,
/// and argument 3 ([highlight]). Omits default Standard Color style cleanly.
/// </summary>
public static class ExcelFormulaRewriter
{
    private static readonly HashSet<string> ImageFunctionNames = new(StringComparer.OrdinalIgnoreCase)
    {
        "SMILES2IMG",
        "SMILES2IMG.FLOAT"
    };

    private static readonly Regex CompositeImageCallRegex = new(
        @"(?<![A-Za-z0-9_.])(?:_xll\.)?SMILES2IMG(?:\.FLOAT)?\s*\(",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex NameLookupCallRegex = new(
        @"(?<![A-Za-z0-9_.])(?:_xll\.)?(?:NAME2SMILES|SMILES2NAME|CAS2SMILES|SMILES2CAS|CAS2NAME|NAME2CAS)\s*\(",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex DynamicStylePrefixWrapRegex = new(
        @"^(?<quoted>""(?:""""|[^""])+"")\s*&\s*\((?<inner>[\s\S]*)\)$",
        RegexOptions.Compiled);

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

    public static FormulaRewriteStatus TryRewriteImageStyle(
        string? formula,
        string targetStyle,
        out string rewrittenFormula)
    {
        rewrittenFormula = formula ?? "";
        if (!TryParseStandaloneImageFormula(formula, out var failureStatus, out var prefix, out var funcName, out var args))
            return failureStatus;

        var arg1 = args[0].Trim();
        var arg2Raw = args.Count >= 2 ? args[1].Trim() : "";
        var arg2Rewritten = RewriteStyleArgument(arg2Raw, targetStyle ?? "");

        // Preserve argument 3 ([highlight]) and any trailing non-empty arguments verbatim.
        int lastNonEmptyExtra = -1;
        for (int i = 2; i < args.Count; i++)
        {
            if (!string.IsNullOrWhiteSpace(args[i]))
                lastNonEmptyExtra = i;
        }

        var rebuilt = new StringBuilder();
        rebuilt.Append('=').Append(prefix).Append(funcName).Append('(');
        rebuilt.Append(arg1);

        if (lastNonEmptyExtra >= 2)
        {
            rebuilt.Append(", ");
            if (!string.IsNullOrEmpty(arg2Rewritten))
                rebuilt.Append(arg2Rewritten);

            for (int i = 2; i <= lastNonEmptyExtra; i++)
            {
                rebuilt.Append(", ");
                var extra = args[i].Trim();
                if (!string.IsNullOrEmpty(extra))
                    rebuilt.Append(extra);
            }
        }
        else if (!string.IsNullOrEmpty(arg2Rewritten))
        {
            rebuilt.Append(", ").Append(arg2Rewritten);
        }

        rebuilt.Append(')');
        rewrittenFormula = rebuilt.ToString();
        return FormulaRewriteStatus.Updated;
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

    /// <summary>
    /// Replaces argument 1 (and optionally the function name) of a standalone image formula while
    /// preserving any existing [style] and [highlight] arguments verbatim.
    /// </summary>
    public static bool TryRewriteImageFirstArgument(
        string? formula,
        string newArg1Expression,
        out string rewrittenFormula,
        string? overrideFuncName = null)
    {
        rewrittenFormula = formula ?? "";
        if (string.IsNullOrWhiteSpace(newArg1Expression) ||
            !TryParseStandaloneImageFormula(formula, out _, out var prefix, out var funcName, out var args))
        {
            return false;
        }

        var targetFunc = string.IsNullOrWhiteSpace(overrideFuncName) ? funcName : overrideFuncName!;
        var arg2 = args.Count >= 2 ? args[1].Trim() : "";
        var arg3 = args.Count >= 3 ? args[2].Trim() : "";
        rewrittenFormula = FormatImageFormula(prefix, targetFunc, newArg1Expression.Trim(), arg2, arg3);
        return true;
    }

    /// <summary>
    /// Rewrites a standalone image UDF for a multi-cell or sheet-wide Style Editor apply,
    /// unifying visual/label/size/hl-color settings while preserving each cell's rot=, align=, and 3rd argument [highlight].
    /// </summary>
    public static FormulaRewriteStatus RewriteForBatchEditor(
        string? formula,
        string editorStyle,
        out string rewrittenFormula)
    {
        rewrittenFormula = formula ?? "";
        if (!TryParseStandaloneImageFormula(formula, out var failureStatus, out var prefix, out var funcName, out var args))
            return failureStatus;

        var arg1 = args[0].Trim();
        var arg2Raw = args.Count >= 2 ? args[1].Trim() : "";
        var styleNorm = (editorStyle ?? "").Trim();

        string arg2Rewritten;
        if (string.IsNullOrWhiteSpace(arg2Raw))
        {
            arg2Rewritten = string.IsNullOrEmpty(styleNorm) ? "" : QuoteExcelString(styleNorm);
        }
        else if (TryUnquoteExcelString(arg2Raw, out var existingLiteral))
        {
            var merged = RenderOptions.MergePreservingGeometry(existingLiteral, styleNorm);
            arg2Rewritten = string.IsNullOrEmpty(merged) ? "" : QuoteExcelString(merged);
        }
        else
        {
            var expr = UnwrapPriorPresetPrefix(arg2Raw);
            arg2Rewritten = string.IsNullOrEmpty(styleNorm) ? expr : $"{QuoteExcelString(styleNorm + " ")} & ({expr})";
        }

        var existingArg3 = args.Count >= 3 ? args[2].Trim() : "";
        rewrittenFormula = FormatImageFormula(prefix, funcName, arg1, arg2Rewritten, existingArg3);
        return FormulaRewriteStatus.Updated;
    }

    /// <summary>
    /// Rewrites a standalone image UDF for a single-cell Style Editor apply, writing exact style and highlight
    /// (preserving a non-literal 3rd argument cell reference such as $B$3 when the highlight field was not modified).
    /// </summary>
    public static FormulaRewriteStatus RewriteForSingleCellEditor(
        string? formula,
        string editorStyle,
        string? highlight,
        bool keepDynamicHighlightRef,
        out string rewrittenFormula)
    {
        rewrittenFormula = formula ?? "";
        if (!TryParseStandaloneImageFormula(formula, out var failureStatus, out var prefix, out var funcName, out var args))
            return failureStatus;

        var arg1 = args[0].Trim();
        var styleNorm = (editorStyle ?? "").Trim();
        var arg2Rewritten = string.IsNullOrEmpty(styleNorm) ? "" : QuoteExcelString(styleNorm);

        var existingArg3 = args.Count >= 3 ? args[2].Trim() : "";
        string arg3Rewritten;
        if (keepDynamicHighlightRef &&
            !string.IsNullOrEmpty(existingArg3) &&
            !TryUnquoteExcelString(existingArg3, out _))
        {
            arg3Rewritten = existingArg3;
        }
        else
        {
            var hlNorm = (highlight ?? "").Trim();
            arg3Rewritten = string.IsNullOrEmpty(hlNorm) ? "" : QuoteExcelString(hlNorm);
        }

        rewrittenFormula = FormatImageFormula(prefix, funcName, arg1, arg2Rewritten, arg3Rewritten);
        return FormulaRewriteStatus.Updated;
    }

    /// <summary>
    /// Rewrites an image UDF formula from the Style Editor dialog (delegates to
    /// <see cref="RewriteForBatchEditor"/> or <see cref="RewriteForSingleCellEditor"/>).
    /// </summary>
    public static FormulaRewriteStatus TryRewriteImageStyleAndHighlight(
        string? formula,
        string targetStyle,
        string? targetHighlight,
        bool preservePerCell,
        out string rewrittenFormula,
        bool preserveNonLiteralHighlight = false)
        => preservePerCell
            ? RewriteForBatchEditor(formula, targetStyle, out rewrittenFormula)
            : RewriteForSingleCellEditor(formula, targetStyle, targetHighlight, preserveNonLiteralHighlight, out rewrittenFormula);

    private static string FormatImageFormula(string prefix, string funcName, string arg1, string arg2Rewritten, string arg3Rewritten)
    {
        var rebuilt = new StringBuilder();
        rebuilt.Append('=').Append(prefix).Append(funcName).Append('(');
        rebuilt.Append(arg1);

        if (!string.IsNullOrEmpty(arg3Rewritten))
        {
            rebuilt.Append(", ");
            if (!string.IsNullOrEmpty(arg2Rewritten))
                rebuilt.Append(arg2Rewritten);
            rebuilt.Append(", ").Append(arg3Rewritten);
        }
        else if (!string.IsNullOrEmpty(arg2Rewritten))
        {
            rebuilt.Append(", ").Append(arg2Rewritten);
        }

        rebuilt.Append(')');
        return rebuilt.ToString();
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

    private static string RewriteStyleArgument(string rawArg2, string targetStyle)
    {
        var styleNorm = (targetStyle ?? "").Trim();

        // 1. Missing or empty -> emit targetStyle directly (or omit for Standard Color default).
        if (string.IsNullOrWhiteSpace(rawArg2))
            return string.IsNullOrEmpty(styleNorm) ? "" : QuoteExcelString(styleNorm);

        // 2. Pure Excel string literal -> strip preset-owned visual tokens, preserve label=, size=, rot=, align=, hl-color=.
        if (TryUnquoteExcelString(rawArg2, out var unquoted))
        {
            var merged = RenderOptions.MergeQuickPreset(unquoted, styleNorm);
            return string.IsNullOrEmpty(merged) ? "" : QuoteExcelString(merged);
        }

        // 3. Dynamic expression (e.g. $B$1 or "label=num " & $C$1) -> unwrap any prior Style Presets prefix.
        var expr = UnwrapPriorPresetPrefix(rawArg2);
        if (string.IsNullOrEmpty(styleNorm))
            return expr;

        return $"{QuoteExcelString(styleNorm + " ")} & ({expr})";
    }

    private static string UnwrapPriorPresetPrefix(string expr)
    {
        var current = expr.Trim();
        for (int guard = 0; guard < 4; guard++)
        {
            var m = DynamicStylePrefixWrapRegex.Match(current);
            if (!m.Success) break;

            var quotedGroup = m.Groups["quoted"];
            if (!TryUnquoteExcelString(quotedGroup.Value, out var unquotedPrefix))
                break;
            if (unquotedPrefix.Length == 0 || !char.IsWhiteSpace(unquotedPrefix[unquotedPrefix.Length - 1]))
                break;

            var trimmedPrefix = unquotedPrefix.Trim();
            if (string.IsNullOrEmpty(trimmedPrefix) ||
                !RenderOptions.TryParse(trimmedPrefix, null, out _, out _))
            {
                break;
            }

            int parenIdx = current.IndexOf('(', quotedGroup.Index + quotedGroup.Length);
            if (!AreOuterParensMatched(current, parenIdx))
                break;

            current = m.Groups["inner"].Value.Trim();
        }
        return current;
    }

    private static bool AreOuterParensMatched(string text, int openIdx)
    {
        if (openIdx < 0 || openIdx >= text.Length || text[openIdx] != '(')
            return false;

        int depth = 0;
        bool inString = false;
        for (int i = openIdx; i < text.Length; i++)
        {
            char ch = text[i];
            if (inString)
            {
                if (ch == '"')
                {
                    if (i + 1 < text.Length && text[i + 1] == '"') { i++; continue; }
                    inString = false;
                }
                continue;
            }

            if (ch == '"') inString = true;
            else if (ch == '(') depth++;
            else if (ch == ')')
            {
                depth--;
                if (depth == 0) return i == text.Length - 1;
                if (depth < 0) return false;
            }
        }
        return false;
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

    /// <summary>
    /// Classifies an Excel cell before launching the Ketcher in-cell editor so that:
    /// - Empty cells insert a new =SMILES2IMG("...") formula;
    /// - Plain text cells (e.g. CCO) and ="..." string formulas edit their string value in place without converting to =SMILES2IMG;
    /// - Standalone =SMILES2IMG("...") edits its literal 1st argument in place;
    /// - Standalone =SMILES2IMG(A2) edits editable A2 cells (plain/empty/="...") while blocking formula-calculated A2 cells;
    /// - Nested conversion bridges (INCHI2SMILES, NAME2SMILES, CAS2SMILES) and all other calculated/composite formulas are blocked upfront with a warning.
    /// </summary>
    internal static InCellEditPlan PlanInCellEdit(
        string? cellFormula,
        string? cellValue,
        Func<string, ReferencedCellSnapshot>? resolveCellRef = null)
    {
        var formula = (cellFormula ?? "").Trim();
        var value = (cellValue ?? "").Trim();

        // 1. Empty cell -> insert a new =SMILES2IMG("...") (or .FLOAT) formula.
        if (string.IsNullOrEmpty(formula) && string.IsNullOrEmpty(value))
        {
            return new InCellEditPlan
            {
                Mode = InCellEditMode.InsertNewImageFormula,
                InitialInput = ""
            };
        }

        // 2. Non-formula plain text cell (e.g. CCO) -> edit as plain text string in place.
        if (!formula.StartsWith("=", StringComparison.Ordinal))
        {
            return new InCellEditPlan
            {
                Mode = InCellEditMode.EditPlainTextString,
                InitialInput = value
            };
        }

        // 3. Pure string-literal formula (e.g. ="CCO", ="chunk1"&"chunk2", ="") -> edit string formula in place.
        if (TryParseStringLiteralFormula(formula, out var literalFormulaValue))
        {
            return new InCellEditPlan
            {
                Mode = InCellEditMode.EditStringLiteralFormula,
                InitialInput = literalFormulaValue.Trim()
            };
        }

        // 4. Standalone =SMILES2IMG(...) or =SMILES2IMG.FLOAT(...)
        if (TryExtractTopLevelArgs(formula, out var funcName, out var arg1, out _, out _))
        {
            bool preserveFloat = funcName.IndexOf(".FLOAT", StringComparison.OrdinalIgnoreCase) >= 0;

            // 4a. Literal SMILES argument: =SMILES2IMG("CCO", [style], [highlight])
            if (TryParseExcelStringExpression(arg1, out var literalArgValue))
            {
                return new InCellEditPlan
                {
                    Mode = InCellEditMode.EditImageFormulaLiteral,
                    InitialInput = literalArgValue.Trim(),
                    PreserveFloat = preserveFloat
                };
            }

            // 4b. Single cell reference: =SMILES2IMG(A2, [style], [highlight])
            if (IsSingleCellReference(arg1))
            {
                if (resolveCellRef == null)
                {
                    return new InCellEditPlan
                    {
                        Mode = InCellEditMode.EditReferencedSourceCell,
                        ReferencedAddress = arg1,
                        ReferencedDisplayAddress = arg1,
                        ReferencedWriteKind = ReferencedCellWriteKind.PlainText,
                        PreserveFloat = preserveFloat
                    };
                }

                var refSnap = resolveCellRef(arg1);
                if (!refSnap.Found)
                {
                    return new InCellEditPlan
                    {
                        Mode = InCellEditMode.Blocked,
                        BlockMessage =
                            $"Cannot edit this cell in place because referenced cell '{arg1}' could not be resolved.\n\n" +
                            "Edit the source cell directly, or replace this cell with a standalone =SMILES2IMG(\"...\") formula."
                    };
                }

                if (refSnap.IsSameCell)
                {
                    return new InCellEditPlan
                    {
                        Mode = InCellEditMode.Blocked,
                        BlockMessage =
                            $"Cannot edit this cell in place because '{arg1}' refers to the cell itself (circular reference).\n\n" +
                            "Fix the formula reference or use a direct =SMILES2IMG(\"...\") literal."
                    };
                }

                var refFormulaTrim = (refSnap.Formula ?? "").Trim();
                var refDisplay = string.IsNullOrWhiteSpace(refSnap.DisplayAddress) ? arg1 : refSnap.DisplayAddress;

                if (refFormulaTrim.StartsWith("=", StringComparison.Ordinal))
                {
                    if (TryParseStringLiteralFormula(refFormulaTrim, out var refLiteralVal))
                    {
                        return new InCellEditPlan
                        {
                            Mode = InCellEditMode.EditReferencedSourceCell,
                            InitialInput = refLiteralVal.Trim(),
                            ReferencedAddress = arg1,
                            ReferencedDisplayAddress = refDisplay,
                            ReferencedWriteKind = ReferencedCellWriteKind.StringLiteralFormula,
                            PreserveFloat = preserveFloat
                        };
                    }

                    return new InCellEditPlan
                    {
                        Mode = InCellEditMode.Blocked,
                        BlockMessage =
                            $"Cannot edit this cell in place because referenced cell {refDisplay} is calculated by a formula ({TruncateForMessage(refFormulaTrim, 60)}).\n\n" +
                            "Editing here would overwrite that formula.\n" +
                            "Edit the upstream source cell directly, or replace this cell with a standalone =SMILES2IMG(\"...\") formula."
                    };
                }

                return new InCellEditPlan
                {
                    Mode = InCellEditMode.EditReferencedSourceCell,
                    InitialInput = (refSnap.Value ?? "").Trim(),
                    ReferencedAddress = arg1,
                    ReferencedDisplayAddress = refDisplay,
                    ReferencedWriteKind = ReferencedCellWriteKind.PlainText,
                    PreserveFloat = preserveFloat
                };
            }

            // 4c. Nested conversion bridge: =SMILES2IMG(INCHI2SMILES(...)) / NAME2SMILES(...) / CAS2SMILES(...)
            if (TryUnwrapNestedBridgeCall(arg1, out var bridgeFunc, out _))
            {
                return new InCellEditPlan
                {
                    Mode = InCellEditMode.Blocked,
                    BlockMessage =
                        $"Cannot edit this cell in place because it uses the conversion formula {bridgeFunc}(...).\n\n" +
                        "Editing here would break the link to the upstream source cell.\n" +
                        "Edit the source cell directly, or replace this cell with a standalone =SMILES2IMG(\"...\") formula."
                };
            }

            // 4d. Any other calculated / composite 1st argument (e.g. TRIM(A2), A2 & "O", IF(...), A2:B2)
            return new InCellEditPlan
            {
                Mode = InCellEditMode.Blocked,
                BlockMessage =
                    $"Cannot edit this cell in place because the first argument ({TruncateForMessage(arg1, 60)}) is a calculated expression rather than a literal SMILES or single cell reference.\n\n" +
                    "Edit the upstream source cell directly, or replace this cell with a standalone =SMILES2IMG(\"...\") formula."
            };
        }

        // 5. Composite formula wrapping SMILES2IMG (e.g. =IF(A2="", "", SMILES2IMG(A2)), =IFERROR(SMILES2IMG("CCO"), ""))
        if (ContainsImageFormula(formula))
        {
            return new InCellEditPlan
            {
                Mode = InCellEditMode.Blocked,
                BlockMessage =
                    "Cannot edit this composite formula in place because SMILES2IMG is wrapped inside another Excel function.\n\n" +
                    "Edit the referenced source cell directly, or use a standalone =SMILES2IMG(...) formula."
            };
        }

        // 6. All other calculated/conversion formulas (e.g. =CAS2SMILES(A2), =SMILES2CAS(A2), =CAS2NAME(A2),
        //    =NAME2CAS(A2), =NAME2SMILES(A2), =INCHI2SMILES(A2), =SMILES2MW(A2), =TRIM(A2), =A2)
        return new InCellEditPlan
        {
            Mode = InCellEditMode.Blocked,
            BlockMessage =
                $"Cannot edit this cell in place because it contains a calculated formula ({TruncateForMessage(formula, 60)}).\n\n" +
                "In-cell Ketcher editing supports empty cells, plain SMILES text cells, =\"...\" string cells, and standalone =SMILES2IMG(\"...\") or =SMILES2IMG(cell) formulas."
        };
    }

    /// <summary>
    /// Computes the exact Excel cell write operation (value vs. formula, target cell vs. caller cell)
    /// for a validated SMILES result produced by Ketcher for the supplied <see cref="InCellEditPlan"/>.
    /// </summary>
    internal static bool TryBuildInCellEditWrite(
        InCellEditPlan plan,
        string originalFormula,
        string validatedSmiles,
        bool nativeImagesUnsupported,
        Func<string, (bool Ok, string Expr)> buildStringExpression,
        out InCellEditWriteResult result)
    {
        result = default;
        if (plan == null || plan.Mode == InCellEditMode.Blocked || string.IsNullOrEmpty(validatedSmiles))
            return false;

        bool useFloat = plan.PreserveFloat || nativeImagesUnsupported;
        var funcName = useFloat ? "SMILES2IMG.FLOAT" : "SMILES2IMG";
        var origFormula = originalFormula ?? "";

        switch (plan.Mode)
        {
            case InCellEditMode.InsertNewImageFormula:
            {
                var (ok, expr) = buildStringExpression(validatedSmiles);
                if (!ok) return false;
                result = new InCellEditWriteResult(
                    writeToReferencedCell: false,
                    writeFormula: true,
                    content: $"={funcName}({expr})",
                    updatedCallerFormula: null,
                    autoResizeCell: true);
                return true;
            }
            case InCellEditMode.EditImageFormulaLiteral:
            {
                var (ok, expr) = buildStringExpression(validatedSmiles);
                if (!ok) return false;
                var rewritten = TryRewriteImageFirstArgument(origFormula, expr, out var rw, overrideFuncName: funcName)
                    ? rw
                    : $"={funcName}({expr})";
                result = new InCellEditWriteResult(
                    writeToReferencedCell: false,
                    writeFormula: true,
                    content: rewritten,
                    updatedCallerFormula: null,
                    autoResizeCell: false);
                return true;
            }
            case InCellEditMode.EditReferencedSourceCell:
            {
                bool writeRefFormula = plan.ReferencedWriteKind == ReferencedCellWriteKind.StringLiteralFormula;
                string refContent;
                if (writeRefFormula)
                {
                    var (ok, refExpr) = buildStringExpression(validatedSmiles);
                    if (!ok) return false;
                    refContent = "=" + refExpr;
                }
                else
                {
                    refContent = validatedSmiles;
                }

                string? updatedCaller = null;
                if (!string.IsNullOrWhiteSpace(plan.ReferencedAddress) &&
                    TryRewriteImageFirstArgument(origFormula, plan.ReferencedAddress!, out var rewrittenRef, overrideFuncName: funcName) &&
                    !string.Equals(rewrittenRef, origFormula, StringComparison.Ordinal))
                {
                    updatedCaller = rewrittenRef;
                }

                result = new InCellEditWriteResult(
                    writeToReferencedCell: true,
                    writeFormula: writeRefFormula,
                    content: refContent,
                    updatedCallerFormula: updatedCaller,
                    autoResizeCell: false);
                return true;
            }
            case InCellEditMode.EditPlainTextString:
            {
                result = new InCellEditWriteResult(
                    writeToReferencedCell: false,
                    writeFormula: false,
                    content: validatedSmiles,
                    updatedCallerFormula: null,
                    autoResizeCell: false);
                return true;
            }
            case InCellEditMode.EditStringLiteralFormula:
            {
                var (ok, expr) = buildStringExpression(validatedSmiles);
                if (!ok) return false;
                result = new InCellEditWriteResult(
                    writeToReferencedCell: false,
                    writeFormula: true,
                    content: "=" + expr,
                    updatedCallerFormula: null,
                    autoResizeCell: false);
                return true;
            }
            default:
                return false;
        }
    }

    private static string TruncateForMessage(string text, int maxLen)
    {
        if (string.IsNullOrEmpty(text) || text.Length <= maxLen)
            return text;
        return text.Substring(0, maxLen - 3) + "...";
    }
}
