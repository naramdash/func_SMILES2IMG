using System;

namespace Smiles2Img.Excel.Formulas;

/// <summary>
/// Plans and builds safe in-cell Ketcher edit operations for Excel cells, guarding against
/// overwriting calculated/composite formulas and conversion bridges.
/// </summary>
public static partial class ExcelFormulaRewriter
{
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
