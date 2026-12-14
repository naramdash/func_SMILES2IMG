using System;
using System.Text;
using System.Text.RegularExpressions;
using Smiles2Img.Rendering;

namespace Smiles2Img.Excel.Formulas;

/// <summary>
/// Lossless Excel formula argument rewriter for 3-arg SMILES image UDFs (SMILES2IMG and SMILES2IMG.FLOAT).
/// Preserves argument 1 (including nested bridge calls such as NAME2SMILES(A2), INCHI2SMILES(A2), and cell references),
/// non-theme style tokens (label=, weight=, size=, rot=, align=, hl-color=), dynamic style expressions,
/// and argument 3 ([highlight]). Omits default Standard Color style cleanly.
/// </summary>
public static partial class ExcelFormulaRewriter
{
    private static readonly Regex DynamicStylePrefixWrapRegex = new(
        @"^(?<quoted>""(?:""""|[^""])+"")\s*&\s*\((?<inner>[\s\S]*)\)$",
        RegexOptions.Compiled);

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
}
