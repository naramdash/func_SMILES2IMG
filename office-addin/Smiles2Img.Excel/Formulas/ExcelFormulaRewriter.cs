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

/// <summary>
/// Lossless Excel formula argument parser and v2 key=value style rewriter for 3-arg SMILES/NAME image UDFs.
/// Preserves argument 1 (including nested calls such as INCHI2SMILES(A2) and cell references),
/// non-theme style tokens (label=, weight=, size=, rot=, align=, hl-color=), dynamic style expressions,
/// and argument 3 ([highlight]). Omits default Standard Color style cleanly.
/// </summary>
public static class ExcelFormulaRewriter
{
    private static readonly HashSet<string> ImageFunctionNames = new(StringComparer.OrdinalIgnoreCase)
    {
        "SMILES2IMG",
        "NAME2IMG",
        "SMILES2IMG.FLOAT",
        "NAME2IMG.FLOAT"
    };

    private static readonly Regex CompositeImageCallRegex = new(
        @"(?<![A-Za-z0-9_.])(?:_xll\.)?(?:SMILES2IMG|NAME2IMG)(?:\.FLOAT)?\s*\(",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex NameLookupCallRegex = new(
        @"(?<![A-Za-z0-9_.])(?:_xll\.)?(?:NAME2IMG(?:\.FLOAT)?|NAME2SMILES|SMILES2NAME)\s*\(",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex DynamicStylePrefixWrapRegex = new(
        @"^(?<quoted>""(?:""""|[^""])+"")\s*&\s*\((?<inner>[\s\S]*)\)$",
        RegexOptions.Compiled);

    /// <summary>
    /// Returns true when the Excel formula invokes any 2D image UDF (SMILES2IMG / NAME2IMG
    /// or their .FLOAT variants) outside string literals and quoted sheet names.
    /// </summary>
    public static bool ContainsImageFormula(string? formula)
    {
        if (string.IsNullOrWhiteSpace(formula)) return false;
        var trimmed = formula!.Trim();
        return trimmed.StartsWith("=", StringComparison.Ordinal) && ContainsImageCallOutsideStrings(trimmed);
    }

    /// <summary>
    /// Returns true when the Excel formula invokes any PubChem-capable name/CAS lookup UDF
    /// (NAME2IMG, NAME2IMG.FLOAT, NAME2SMILES, SMILES2NAME) outside string literals.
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
    /// SMILES2IMG / NAME2IMG (or .FLOAT) formula for WYSIWYG Copy SVG and Style Editor preload.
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
    /// Unwraps a nested single-argument bridge call such as <c>INCHI2SMILES(A2)</c> or <c>NAME2SMILES("Aspirin")</c>
    /// passed as argument 1 of an image formula, enabling Copy / Molecule Info / Style Editor resolution
    /// without mutating the upstream source cell.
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
            !fn.Equals("NAME2SMILES", StringComparison.OrdinalIgnoreCase))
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
}
