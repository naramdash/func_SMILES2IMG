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
/// Lossless Excel formula argument parser and v2 key=value style rewriter for 3-arg SMILES/INCHI/NAME image UDFs.
/// Preserves argument 1 (including nested calls/references), non-theme style tokens (label=, weight=, size=, rot=, align=, hl-color=),
/// dynamic style expressions, and argument 3 ([highlight]). Omits default Standard Color style cleanly.
/// </summary>
public static class ExcelFormulaRewriter
{
    private static readonly HashSet<string> ImageFunctionNames = new(StringComparer.OrdinalIgnoreCase)
    {
        "SMILES2IMG",
        "INCHI2IMG",
        "NAME2IMG",
        "SMILES2IMG.FLOAT",
        "INCHI2IMG.FLOAT",
        "NAME2IMG.FLOAT"
    };

    private static readonly Regex CompositeImageCallRegex = new(
        @"(?<![A-Za-z0-9_.])(?:_xll\.)?(?:SMILES2IMG|INCHI2IMG|NAME2IMG)(?:\.FLOAT)?\s*\(",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex NameLookupCallRegex = new(
        @"(?<![A-Za-z0-9_.])(?:_xll\.)?(?:NAME2IMG(?:\.FLOAT)?|NAME2SMILES|SMILES2NAME|INCHI2NAME)\s*\(",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex BatchPrefixExprRegex = new(
        @"^""(?:theme=bw|theme=dark|theme=color|bg=white)\s+""\s*&\s*\((?<inner>[\s\S]*)\)$",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    /// <summary>
    /// Returns true when the Excel formula invokes any PubChem-capable name/CAS lookup UDF
    /// (NAME2IMG, NAME2IMG.FLOAT, NAME2SMILES, SMILES2NAME, INCHI2NAME) outside string literals.
    /// </summary>
    public static bool IsNameLookupFormula(string? formula)
    {
        if (string.IsNullOrWhiteSpace(formula)) return false;
        var trimmed = formula!.Trim();
        if (!trimmed.StartsWith("=", StringComparison.Ordinal)) return false;
        return NameLookupCallRegex.IsMatch(StripFormulaLiteralsAndQuotedSheets(trimmed));
    }

    public static FormulaRewriteStatus TryRewriteImageStyle(
        string? formula,
        string targetStyle,
        out string rewrittenFormula)
    {
        rewrittenFormula = formula ?? "";
        if (string.IsNullOrWhiteSpace(formula))
            return FormulaRewriteStatus.NotApplicable;

        var trimmed = formula!.Trim();
        if (!trimmed.StartsWith("=", StringComparison.Ordinal))
            return FormulaRewriteStatus.NotApplicable;

        if (!TryParseTopLevelCall(trimmed, out var prefix, out var funcName, out var openParenIdx))
            return ContainsImageCallOutsideStrings(trimmed)
                ? FormulaRewriteStatus.SkippedComposite
                : FormulaRewriteStatus.NotApplicable;

        if (!ImageFunctionNames.Contains(funcName))
            return ContainsImageCallOutsideStrings(trimmed)
                ? FormulaRewriteStatus.SkippedComposite
                : FormulaRewriteStatus.NotApplicable;

        if (!TrySplitTopLevelArguments(trimmed, openParenIdx, out var args, out var closeParenIdx))
            return FormulaRewriteStatus.SkippedComposite;

        // Require the closing parenthesis to end the formula expression cleanly (ignoring trailing whitespace).
        for (int i = closeParenIdx + 1; i < trimmed.Length; i++)
        {
            if (!char.IsWhiteSpace(trimmed[i]))
                return FormulaRewriteStatus.SkippedComposite;
        }

        if (args.Count < 1 || string.IsNullOrWhiteSpace(args[0]))
            return FormulaRewriteStatus.SkippedComposite;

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

        // 2. Pure Excel string literal -> strip theme=/bg=/ink= tokens, preserve structural tokens (label=, weight=, size=, rot=, align=, hl-color=).
        if (TryUnquoteExcelString(rawArg2, out var unquoted))
        {
            var kept = new List<string>();
            if (!string.IsNullOrEmpty(styleNorm))
                kept.AddRange(RenderOptions.ExtractStyleTokens(styleNorm));

            foreach (var token in RenderOptions.ExtractStyleTokens(unquoted))
            {
                if (!RenderOptions.IsThemeOrColorToken(token))
                    kept.Add(token);
            }

            return kept.Count == 0 ? "" : QuoteExcelString(string.Join(" ", kept));
        }

        // 3. Dynamic expression (e.g. $B$1 or "label=num " & $C$1) -> unwrap any prior Batch Style prefix.
        var expr = UnwrapPriorBatchPrefix(rawArg2);
        if (string.IsNullOrEmpty(styleNorm))
            return expr;

        return $"{QuoteExcelString(styleNorm + " ")} & ({expr})";
    }

    private static string UnwrapPriorBatchPrefix(string expr)
    {
        var current = expr.Trim();
        for (int guard = 0; guard < 4; guard++)
        {
            var m = BatchPrefixExprRegex.Match(current);
            if (!m.Success) break;
            var inner = m.Groups["inner"].Value.Trim();
            if (!AreOuterParensMatched(current, current.IndexOf('(')))
                break;
            current = inner;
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
