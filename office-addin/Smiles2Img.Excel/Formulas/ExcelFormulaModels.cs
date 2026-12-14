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
