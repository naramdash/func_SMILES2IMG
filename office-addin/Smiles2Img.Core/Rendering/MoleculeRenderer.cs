namespace Smiles2Img.Rendering;

public static partial class MoleculeRenderer
{
    // Compatibility forwarding shims to dedicated StructureConverter & MoleculePropertyCalculator modules
    // (preserves PowerShell scripts and existing test call sites while keeping implementations strictly separated).
    public static string? TryConvertToSmiles(string? input) => StructureConverter.TryConvertToSmiles(input);
    public static string? TryConvertToKet(string? input) => StructureConverter.TryConvertToKet(input);
    public static string? TryConvertToInchi(string? input) => StructureConverter.TryConvertToInchi(input);
    public static string? TryConvertToInchiKey(string? input) => StructureConverter.TryConvertToInchiKey(input);
    public static string? TryConvertToCdxml(string? input) => StructureConverter.TryConvertToCdxml(input);
    public static bool TryConvertToChemDrawPayloads(string? input, out byte[]? cdxBytes, out string? cdxml, out byte[]? mdlctBytes)
        => StructureConverter.TryConvertToChemDrawPayloads(input, out cdxBytes, out cdxml, out mdlctBytes);
    public static bool TryConvertCdxmlToKetAndSmiles(string? cdxmlInput, out string? ket, out string? smiles)
        => StructureConverter.TryConvertCdxmlToKetAndSmiles(cdxmlInput, out ket, out smiles);
    public static bool TryConvertCdxBytesToKetAndSmiles(byte[]? cdxBytes, out string? ket, out string? smiles)
        => StructureConverter.TryConvertCdxBytesToKetAndSmiles(cdxBytes, out ket, out smiles);
    public static bool TryConvertCdxBase64ToKetAndSmiles(string? cdxInput, out string? ket, out string? smiles)
        => StructureConverter.TryConvertCdxBase64ToKetAndSmiles(cdxInput, out ket, out smiles);
    public static bool HasNonSmilesKetFeatures(string? ketJson, out string? reason)
        => StructureConverter.HasNonSmilesKetFeatures(ketJson, out reason);
    public static bool HasRenderableKetContent(string? ket)
        => StructureConverter.HasRenderableKetContent(ket);

    public static bool TryValidateExcelFormulaStructure(string? smiles, string? ket, out string? validatedData, out string? warningMessage)
        => StructureConverter.TryValidateExcelFormulaStructure(smiles, ket, out validatedData, out warningMessage);
    public static MoleculeInfo? TryGetMoleculeInfo(string? structureOrSmiles)
        => MoleculePropertyCalculator.TryGetMoleculeInfo(structureOrSmiles);
    public static bool? IsSubstructureMatch(string? targetInput, string? queryInput)
        => MoleculePropertyCalculator.IsSubstructureMatch(targetInput, queryInput);
    internal static string ComputeFnv1a64Hex(string text)
        => MoleculePropertyCalculator.ComputeFnv1a64Hex(text);
}
