using System;
using System.Runtime.CompilerServices;
using ExcelDna.Integration;
using ExcelDna.Logging;

using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.Excel;
using Smiles2Img.Excel.Images;

[assembly: InternalsVisibleTo("Smiles2Img.Tests")]

namespace Smiles2Img.Excel.Formulas;

public static class Functions
{
    internal const string ArgSmilesImgDesc = "Strict SMILES or reaction SMILES (>>) string/cell (e.g., A2, \"CCO\"). #VALUE! if not SMILES or on invalid syntax.";
    internal const string ArgInchiImgDesc = "Strict IUPAC InChI string/cell (\"InChI=1S/...\"). Returns #VALUE! if input is not InChI.";
    internal const string ArgNameDesc = "Compound name, IUPAC name, or CAS number (e.g., \"Aspirin\", \"50-78-2\"). #N/A if unknown or offline.";
    internal const string ArgStyleDesc = "Optional space-separated key=value options: theme=color|bw|dark, bg=trans|<color>, ink=<color>, hl-color=<color>, label=num,stereo,h,all-c, weight=thin|normal|bold, size=compact|normal|hd, rot=<deg>, align=<SMARTS>. #VALUE! on bad syntax.";
    internal const string ArgHighlightDesc = "Optional SMARTS/SMILES substructure query or cell ref (space-separated for multiple). Color uses hl-color= in [style]. #VALUE! on bad SMARTS.";
    internal const string ArgSmilesScalarDesc = "Strict SMILES string/cell. #VALUE! if not SMILES (e.g. InChI/KET/CDXML); #N/A on queries (*), reactions (>>), or invalid SMILES.";
    internal const string ArgInchiScalarDesc = "Strict IUPAC InChI string/cell (\"InChI=1S/...\"). #VALUE! if not InChI; #N/A if unparseable.";
    internal const string ArgTpsaIncludeSpDesc = "Optional BOOL (TRUE/FALSE or 1/0): FALSE (default, Ertl N/O only = RDKit) or TRUE (include S & P = PubChem). #VALUE! on text/other values.";
    internal const string ArgSmartsQueryDesc = "Substructure query in SMILES or SMARTS (e.g., \"c1ccccc1\", \"[CX3](=O)[OX2H1]\"). #VALUE! on bad syntax.";

    private static bool IsWizard() => AddIn.IsOpen && ExcelDnaUtil.IsInFunctionWizard();

    internal static string? TryGetCallerWorkbookKey()
    {
        if (!AddIn.IsOpen) return null;
        try
        {
            if (XlCall.Excel(XlCall.xlfCaller) is ExcelReference caller)
                return TryGetWorkbookKey(caller);
        }
        catch { }
        return null;
    }

    internal static string? TryGetWorkbookKey(ExcelReference caller)
    {
        try
        {
            if (XlCall.Excel(XlCall.xlSheetNm, caller) is not string sheetRef || string.IsNullOrEmpty(sheetRef))
                return null;
            if (sheetRef.Length >= 2 && sheetRef[0] == '\'' && sheetRef[sheetRef.Length - 1] == '\'')
                sheetRef = sheetRef.Substring(1, sheetRef.Length - 2).Replace("''", "'");
            int openBracket = sheetRef.IndexOf('[');
            int closeBracket = sheetRef.IndexOf(']');
            if (openBracket >= 0 && closeBracket > openBracket + 1)
                return sheetRef.Substring(openBracket + 1, closeBracket - openBracket - 1);
        }
        catch { }
        return null;
    }

    internal static object EvaluateImageUdf(
        string funcName,
        string? rawInput,
        object? style,
        object? highlight,
        bool strictSmiles = true)
    {
        if (IsWizard()) return funcName;
        if (string.IsNullOrWhiteSpace(rawInput)) return ExcelError.ExcelErrorValue;
        if (strictSmiles && !MoleculeRenderer.IsStrictSmilesFormulaInput(rawInput)) return ExcelError.ExcelErrorValue;
        if (XlCall.Excel(XlCall.xlfCaller) is not ExcelReference caller ||
            caller.RowFirst != caller.RowLast || caller.ColumnFirst != caller.ColumnLast)
            return ExcelError.ExcelErrorValue;

        if (CellImages.IsUnsupportedForSheet(caller.SheetId)) return CellImages.UnsupportedMessage;

        if (!TryParseOptions(funcName, style, highlight, out var options, out var optionError))
            return optionError!;

        try
        {
            var input = MoleculeRenderer.Normalize(rawInput!);
            if (CellImages.Find(caller, input, options) is { } image) return image;

            var png = MoleculeRenderer.Render(input, options);
            CellImageUpdates.Queue(caller, input, options, png);
            return "";
        }
        catch (InvalidSmilesException ex)
        {
            LogDisplay.WriteLine($"{funcName}: " + ex.Message);
            return ExcelError.ExcelErrorValue;
        }
        catch (Exception error)
        {
            LogDisplay.WriteLine($"{funcName}: " + error.Message);
            return ExcelError.ExcelErrorNA;
        }
    }

    [ExcelFunction(Name = "SMILES2IMG", Category = "SMILES",
        Description = "[Excel 365/2024+] In-cell 2D image (offline Indigo) for strict SMILES or >> reactions, key=value [style], SMARTS [highlight]. #VALUE! on bad input/syntax; use .FLOAT on 2016-2021.", IsMacroType = true)]
    public static object Img(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesImgDesc)] string smiles,
        [ExcelArgument(Name = "style", Description = ArgStyleDesc)] object? style = null,
        [ExcelArgument(Name = "highlight", Description = ArgHighlightDesc)] object? highlight = null)
        => EvaluateImageUdf("SMILES2IMG", smiles, style, highlight, strictSmiles: true);

    private static object EvaluateMoleculePropertyCore(
        string input,
        string wizardLabel,
        Func<MoleculeInfo, object?> selector,
        bool resolvePubChem = false,
        bool allowReaction = false)
    {
        if (IsWizard()) return wizardLabel;
        if (string.IsNullOrWhiteSpace(input)) return ExcelError.ExcelErrorValue;
        try
        {
            var info = MoleculeRenderer.TryGetMoleculeInfo(input, resolvePubChem);
            if (info != null && !info.HasQueryOrDummyAtoms && (allowReaction || !info.IsReaction))
            {
                var val = selector(info);
                if (val != null) return val;
            }
            return ExcelError.ExcelErrorNA;
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }

    private static object EvaluateSmilesProperty(
        string smiles,
        string wizardLabel,
        Func<MoleculeInfo, object?> selector)
    {
        if (IsWizard()) return wizardLabel;
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(smiles)) return ExcelError.ExcelErrorValue;
        return EvaluateMoleculePropertyCore(smiles, wizardLabel, selector);
    }

    private static object EvaluateInchiProperty(
        string inchi,
        string wizardLabel,
        Func<MoleculeInfo, object?> selector)
    {
        if (IsWizard()) return wizardLabel;
        if (string.IsNullOrWhiteSpace(inchi) || !MoleculeRenderer.IsInchi(inchi)) return ExcelError.ExcelErrorValue;
        return EvaluateMoleculePropertyCore(inchi, wizardLabel, selector);
    }

    private static object EvaluateNamePropertyAsyncAware(string input, string wizardLabel)
    {
        if (IsWizard()) return wizardLabel;
        if (string.IsNullOrWhiteSpace(input)) return ExcelError.ExcelErrorValue;

        try
        {
            var offlineInfo = MoleculeRenderer.TryGetMoleculeInfo(input, resolvePubChem: false);
            if (offlineInfo == null || offlineInfo.HasQueryOrDummyAtoms || offlineInfo.IsReaction || string.IsNullOrWhiteSpace(offlineInfo.Smiles))
                return ExcelError.ExcelErrorNA;

            // Instant synchronous hit from unified offline catalog or local 30-day disk cache.
            var offlineName = PubChemResolver.ResolveCompoundOffline(offlineInfo.Smiles);
            var resolvedOffline = !string.IsNullOrWhiteSpace(offlineName.CompoundName) ? offlineName.CompoundName : offlineName.IupacName;
            if (!string.IsNullOrWhiteSpace(resolvedOffline))
                return resolvedOffline;

            var wbKey = TryGetCallerWorkbookKey();
            if (!NetworkPolicyManager.CanUsePubChemForDocument(wbKey))
            {
                NetworkPolicyManager.NotifyFormulaLookupBlocked(wizardLabel, offlineInfo.Smiles, wbKey);
                return ExcelError.ExcelErrorNA;
            }

            // Live Excel: dispatch PubChem network fetch asynchronously to prevent UI/calc freezes.
            if (AddIn.IsOpen)
            {
                var canSmiles = offlineInfo.Smiles;
                var asyncResult = ExcelAsyncUtil.Run(wizardLabel, new object[] { canSmiles, wbKey ?? "", NetworkPolicyManager.OnlineGeneration }, () =>
                {
                    var remote = PubChemResolver.ResolveCompound(canSmiles, documentKey: wbKey);
                    var name = !string.IsNullOrWhiteSpace(remote.CompoundName) ? remote.CompoundName : remote.IupacName;
                    return !string.IsNullOrWhiteSpace(name) ? (object)name : ExcelError.ExcelErrorNA;
                });
                return asyncResult;
            }

            var syncRemote = PubChemResolver.ResolveCompound(offlineInfo.Smiles, documentKey: wbKey);
            var syncName = !string.IsNullOrWhiteSpace(syncRemote.CompoundName) ? syncRemote.CompoundName : syncRemote.IupacName;
            return !string.IsNullOrWhiteSpace(syncName) ? (object)syncName : ExcelError.ExcelErrorNA;
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }

    private static object EvaluateInchiKeyCore(string input, string wizardLabel)
    {
        if (IsWizard()) return wizardLabel;
        if (string.IsNullOrWhiteSpace(input)) return ExcelError.ExcelErrorValue;
        try
        {
            var key = MoleculeRenderer.TryConvertToInchiKey(input);
            return !string.IsNullOrEmpty(key) ? key! : ExcelError.ExcelErrorNA;
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }

    private static object EvaluateSubstructureMatchCore(string target, string query, string wizardLabel)
    {
        if (IsWizard()) return wizardLabel;
        if (string.IsNullOrWhiteSpace(target) || string.IsNullOrWhiteSpace(query))
            return ExcelError.ExcelErrorValue;
        try
        {
            var matched = MoleculeRenderer.IsSubstructureMatch(target, query);
            return matched.HasValue ? matched.Value : ExcelError.ExcelErrorValue;
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }

    [ExcelFunction(Name = "SMILES2NAME", Category = "SMILES",
        Description = "Substance name for strict SMILES (built-in common compounds offline; else PubChem API with 30d cache). #VALUE! if not SMILES; #N/A if offline/unknown/reaction.", IsMacroType = false)]
    public static object SmilesName(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
    {
        if (IsWizard()) return "SMILES2NAME";
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(smiles)) return ExcelError.ExcelErrorValue;
        return EvaluateNamePropertyAsyncAware(smiles, "SMILES2NAME");
    }

    [ExcelFunction(Name = "SMILES2MW", Category = "SMILES", IsThreadSafe = true,
        Description = "Average molecular weight in g/mol (number, 2 dec, offline RDKit) for strict SMILES. Isotopes & salts included as drawn; #VALUE! if not SMILES.", IsMacroType = false)]
    public static object SmilesMW(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2MW",
            info => info.MolecularWeight > 0 ? Math.Round(info.MolecularWeight, 2, MidpointRounding.AwayFromZero) : (object?)null);

    [ExcelFunction(Name = "SMILES2FORMULA", Category = "SMILES", IsThreadSafe = true,
        Description = "Hill chemical formula (text, offline RDKit) for strict SMILES. Salts & net ion charges included as drawn; #VALUE! if not SMILES.", IsMacroType = false)]
    public static object SmilesFormula(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2FORMULA",
            info => !string.IsNullOrWhiteSpace(info.Formula) ? info.Formula : null);

    [ExcelFunction(Name = "SMILES2INCHI", Category = "SMILES", IsThreadSafe = true,
        Description = "Standard IUPAC InChI (1S text, offline) for strict SMILES. #VALUE! if not SMILES; #N/A on queries/reactions or invalid structures.", IsMacroType = false)]
    public static object SmilesInchi(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
    {
        if (IsWizard()) return "SMILES2INCHI";
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(smiles)) return ExcelError.ExcelErrorValue;
        try
        {
            var inchi = MoleculeRenderer.TryConvertToInchi(smiles);
            return !string.IsNullOrEmpty(inchi) ? inchi! : ExcelError.ExcelErrorNA;
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }

    [ExcelFunction(Name = "SMILES2INCHIKEY", Category = "SMILES", IsThreadSafe = true,
        Description = "27-char Standard InChIKey (text, offline) from strict SMILES for deduplication (COUNTIF/XLOOKUP). #VALUE! if not SMILES; #N/A on queries/reactions.", IsMacroType = false)]
    public static object SmilesInchiKey(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
    {
        if (IsWizard()) return "SMILES2INCHIKEY";
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(smiles)) return ExcelError.ExcelErrorValue;
        return EvaluateInchiKeyCore(smiles, "SMILES2INCHIKEY");
    }

    private static object EvaluateInchiFunction(string inchi, string wizardLabel, Func<string, object> evaluator)
    {
        if (IsWizard()) return wizardLabel;
        if (string.IsNullOrWhiteSpace(inchi) || !MoleculeRenderer.IsInchi(inchi)) return ExcelError.ExcelErrorValue;
        return evaluator(inchi);
    }

    [ExcelFunction(Name = "INCHI2IMG", Category = "SMILES",
        Description = "[Excel 365/2024+] In-cell 2D image from strict IUPAC InChI (offline Indigo) with key=value [style] and SMARTS [highlight]. #VALUE! if not InChI or bad syntax; use .FLOAT on 2016-2021.", IsMacroType = true)]
    public static object InchiImg(
        [ExcelArgument(Name = "inchi", Description = ArgInchiImgDesc)] string inchi,
        [ExcelArgument(Name = "style", Description = ArgStyleDesc)] object? style = null,
        [ExcelArgument(Name = "highlight", Description = ArgHighlightDesc)] object? highlight = null)
    {
        if (IsWizard()) return "INCHI2IMG";
        if (string.IsNullOrWhiteSpace(inchi) || !MoleculeRenderer.IsInchi(inchi)) return ExcelError.ExcelErrorValue;
        return EvaluateImageUdf("INCHI2IMG", inchi, style, highlight, strictSmiles: false);
    }

    [ExcelFunction(Name = "INCHI2SMILES", Category = "SMILES", IsThreadSafe = true,
        Description = "Canonical SMILES (text, offline) from strict IUPAC InChI. Note: InChI=1S mobile-H may pick alternate amide/enol tautomer; #VALUE! if not InChI.", IsMacroType = false)]
    public static object InchiSmiles(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi)
    {
        if (IsWizard()) return "INCHI2SMILES";
        if (string.IsNullOrWhiteSpace(inchi) || !MoleculeRenderer.IsInchi(inchi)) return ExcelError.ExcelErrorValue;
        try
        {
            var smiles = MoleculeRenderer.TryConvertToSmiles(inchi);
            return !string.IsNullOrEmpty(smiles) ? smiles! : ExcelError.ExcelErrorNA;
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }

    [ExcelFunction(Name = "INCHI2INCHIKEY", Category = "SMILES", IsThreadSafe = true,
        Description = "27-char Standard InChIKey (text, offline) from strict IUPAC InChI for deduplication. #VALUE! if not InChI.", IsMacroType = false)]
    public static object InchiKey(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi)
        => EvaluateInchiFunction(inchi, "INCHI2INCHIKEY", i => EvaluateInchiKeyCore(i, "INCHI2INCHIKEY"));

    [ExcelFunction(Name = "INCHI2NAME", Category = "SMILES",
        Description = "Substance name for strict IUPAC InChI (common names offline; else PubChem API, 30d cache). #VALUE! if not InChI; #N/A if offline/unknown.", IsMacroType = false)]
    public static object InchiName(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi)
        => EvaluateInchiFunction(inchi, "INCHI2NAME", i => EvaluateNamePropertyAsyncAware(i, "INCHI2NAME"));

    [ExcelFunction(Name = "INCHI2MW", Category = "SMILES", IsThreadSafe = true,
        Description = "Average molecular weight in g/mol (number, 2 dec, offline RDKit) for strict InChI. Isotopes & salts included as drawn; #VALUE! if not InChI.", IsMacroType = false)]
    public static object InchiMW(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi)
        => EvaluateInchiProperty(inchi, "INCHI2MW",
            info => info.MolecularWeight > 0 ? Math.Round(info.MolecularWeight, 2, MidpointRounding.AwayFromZero) : (object?)null);

    [ExcelFunction(Name = "INCHI2FORMULA", Category = "SMILES", IsThreadSafe = true,
        Description = "Hill chemical formula (text, offline RDKit) for strict IUPAC InChI. Salts & ion charges included as drawn; #VALUE! if not InChI.", IsMacroType = false)]
    public static object InchiFormula(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi)
        => EvaluateInchiProperty(inchi, "INCHI2FORMULA",
            info => !string.IsNullOrWhiteSpace(info.Formula) ? info.Formula : null);

    [ExcelFunction(Name = "SMILES2EXACTMASS", Category = "SMILES", IsThreadSafe = true,
        Description = "Monoisotopic exact mass in Da (4 dec, offline RDKit; includes electron-mass correction on ions) for strict SMILES. #VALUE! if not SMILES.", IsMacroType = false)]
    public static object SmilesExactMass(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2EXACTMASS",
            info => info.ExactMass > 0 ? Math.Round(info.ExactMass, 4, MidpointRounding.AwayFromZero) : (object?)null);

    [ExcelFunction(Name = "INCHI2EXACTMASS", Category = "SMILES", IsThreadSafe = true,
        Description = "Monoisotopic exact mass in Da (4 dec, offline RDKit) for strict InChI. Isotopes & salts included as drawn; #VALUE! if not InChI.", IsMacroType = false)]
    public static object InchiExactMass(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi)
        => EvaluateInchiProperty(inchi, "INCHI2EXACTMASS",
            info => info.ExactMass > 0 ? Math.Round(info.ExactMass, 4, MidpointRounding.AwayFromZero) : (object?)null);

    [ExcelFunction(Name = "SMILES2LOGP", Category = "SMILES", IsThreadSafe = true,
        Description = "Predicted LogP (Wildman-Crippen, 2 dec, offline RDKit) for strict SMILES (not experimental/XLogP3); #VALUE! if not SMILES; #N/A on metals/reactions.", IsMacroType = false)]
    public static object SmilesLogP(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2LOGP", info => info.HasLogP ? Math.Round(info.LogP, 2, MidpointRounding.AwayFromZero) : (object?)null);

    [ExcelFunction(Name = "INCHI2LOGP", Category = "SMILES", IsThreadSafe = true,
        Description = "Predicted LogP (Wildman-Crippen, 2 dec, offline) for strict InChI (not experimental/XLogP3). InChI=1S mobile-H may shift amides; #VALUE! if not InChI.", IsMacroType = false)]
    public static object InchiLogP(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi)
        => EvaluateInchiProperty(inchi, "INCHI2LOGP", info => info.HasLogP ? Math.Round(info.LogP, 2, MidpointRounding.AwayFromZero) : (object?)null);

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

    [ExcelFunction(Name = "SMILES2TPSA", Category = "SMILES", IsThreadSafe = true,
        Description = "Ertl TPSA in Å² (2 dec, offline RDKit) for strict SMILES. FALSE=N/O only (RDKit); TRUE=+S/P (PubChem). #VALUE! on bad input/flag; #N/A on metals/reactions.", IsMacroType = false)]
    public static object SmilesTpsa(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles,
        [ExcelArgument(Name = "include_sp", Description = ArgTpsaIncludeSpDesc)] object? includeSp = null)
    {
        if (IsWizard()) return "SMILES2TPSA";
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(smiles)) return ExcelError.ExcelErrorValue;
        if (includeSp is ExcelError err) return err;
        if (!TryParseIncludeSp(includeSp, out var sp)) return ExcelError.ExcelErrorValue;
        return EvaluateMoleculePropertyCore(smiles, "SMILES2TPSA",
            info => sp
                ? (info.HasTpsaWithSP ? Math.Round(info.TpsaWithSP, 2, MidpointRounding.AwayFromZero) : (object?)null)
                : (info.HasTpsa ? Math.Round(info.Tpsa, 2, MidpointRounding.AwayFromZero) : (object?)null));
    }

    [ExcelFunction(Name = "INCHI2TPSA", Category = "SMILES", IsThreadSafe = true,
        Description = "Ertl TPSA in Å² (2 dec, offline) for strict InChI. FALSE=N/O (RDKit), TRUE=+S/P (PubChem). InChI=1S mobile-H may shift amides; #VALUE! on bad input/flag.", IsMacroType = false)]
    public static object InchiTpsa(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi,
        [ExcelArgument(Name = "include_sp", Description = ArgTpsaIncludeSpDesc)] object? includeSp = null)
    {
        if (IsWizard()) return "INCHI2TPSA";
        if (string.IsNullOrWhiteSpace(inchi) || !MoleculeRenderer.IsInchi(inchi)) return ExcelError.ExcelErrorValue;
        if (includeSp is ExcelError err) return err;
        if (!TryParseIncludeSp(includeSp, out var sp)) return ExcelError.ExcelErrorValue;
        return EvaluateMoleculePropertyCore(inchi, "INCHI2TPSA",
            info => sp
                ? (info.HasTpsaWithSP ? Math.Round(info.TpsaWithSP, 2, MidpointRounding.AwayFromZero) : (object?)null)
                : (info.HasTpsa ? Math.Round(info.Tpsa, 2, MidpointRounding.AwayFromZero) : (object?)null));
    }

    [ExcelFunction(Name = "SMILES2HEAVY", Category = "SMILES", IsThreadSafe = true,
        Description = "Heavy (non-hydrogen) atom count (integer, offline RDKit) for strict SMILES. Evaluates salts as drawn; #VALUE! if not SMILES.", IsMacroType = false)]
    public static object SmilesHeavy(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2HEAVY", info => info.HeavyAtomCount);

    [ExcelFunction(Name = "INCHI2HEAVY", Category = "SMILES", IsThreadSafe = true,
        Description = "Heavy (non-hydrogen) atom count (integer, offline RDKit) for strict IUPAC InChI. Evaluates salts as drawn; #VALUE! if not InChI.", IsMacroType = false)]
    public static object InchiHeavy(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi)
        => EvaluateInchiProperty(inchi, "INCHI2HEAVY", info => info.HeavyAtomCount);

    [ExcelFunction(Name = "SMILES2RINGS", Category = "SMILES", IsThreadSafe = true,
        Description = "Total ring count (SymmSSSR integer, offline RDKit) for strict SMILES. Evaluates salts as drawn; #VALUE! if not SMILES.", IsMacroType = false)]
    public static object SmilesRings(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2RINGS", info => info.RingCount);

    [ExcelFunction(Name = "INCHI2RINGS", Category = "SMILES", IsThreadSafe = true,
        Description = "Total ring count (SymmSSSR integer, offline RDKit) for strict IUPAC InChI. #VALUE! if not InChI; #N/A if unparseable.", IsMacroType = false)]
    public static object InchiRings(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi)
        => EvaluateInchiProperty(inchi, "INCHI2RINGS", info => info.RingCount);

    [ExcelFunction(Name = "SMILES2AROMATIC", Category = "SMILES", IsThreadSafe = true,
        Description = "Aromatic ring count (SymmSSSR integer, offline RDKit aromaticity model) for strict SMILES. #VALUE! if not SMILES; #N/A on queries/reactions.", IsMacroType = false)]
    public static object SmilesAromatic(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2AROMATIC", info => info.AromaticRingCount);

    [ExcelFunction(Name = "INCHI2AROMATIC", Category = "SMILES", IsThreadSafe = true,
        Description = "Aromatic ring count (SymmSSSR integer, offline RDKit model) for strict IUPAC InChI. #VALUE! if not InChI.", IsMacroType = false)]
    public static object InchiAromatic(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi)
        => EvaluateInchiProperty(inchi, "INCHI2AROMATIC", info => info.AromaticRingCount);

    [ExcelFunction(Name = "SMILES2FSP3", Category = "SMILES", IsThreadSafe = true,
        Description = "Fraction of sp3 carbons (sp3 C / total C, 0.00-1.00, 2 dec, offline RDKit) for strict SMILES. Returns 0.00 for carbon-free molecules; #VALUE! if not SMILES.", IsMacroType = false)]
    public static object SmilesFsp3(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2FSP3", info => Math.Round(info.Fsp3, 2, MidpointRounding.AwayFromZero));

    [ExcelFunction(Name = "INCHI2FSP3", Category = "SMILES", IsThreadSafe = true,
        Description = "Fraction of sp3 carbons (sp3 C / total C, 0.00-1.00, 2 dec, offline) for strict InChI. Returns 0.00 if carbon-free; #VALUE! if not InChI.", IsMacroType = false)]
    public static object InchiFsp3(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi)
        => EvaluateInchiProperty(inchi, "INCHI2FSP3", info => Math.Round(info.Fsp3, 2, MidpointRounding.AwayFromZero));

    [ExcelFunction(Name = "SMILES.MATCH", Category = "SMILES", IsThreadSafe = true,
        Description = "Offline SMARTS/SMILES substructure match (RDKit, stereo-aware) -> TRUE/FALSE for strict SMILES target. #VALUE! if not SMILES, bad syntax, or reaction.", IsMacroType = false)]
    public static object SmilesMatch(
        [ExcelArgument(Name = "target", Description = "Strict SMILES target string/cell. Returns #VALUE! if input is not SMILES, invalid syntax, or a reaction.")] string target,
        [ExcelArgument(Name = "query", Description = ArgSmartsQueryDesc)] string query)
    {
        if (IsWizard()) return "SMILES.MATCH";
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(target))
            return ExcelError.ExcelErrorValue;
        return EvaluateSubstructureMatchCore(target, query, "SMILES.MATCH");
    }

    [ExcelFunction(Name = "INCHI.MATCH", Category = "SMILES", IsThreadSafe = true,
        Description = "Offline SMARTS/SMILES substructure match -> TRUE/FALSE for strict IUPAC InChI target. #VALUE! if not InChI or bad SMARTS syntax.", IsMacroType = false)]
    public static object InchiMatch(
        [ExcelArgument(Name = "inchi", Description = "Strict IUPAC InChI target string/cell (\"InChI=1S/...\"). Returns #VALUE! if input is not InChI.")] string inchi,
        [ExcelArgument(Name = "query", Description = ArgSmartsQueryDesc)] string query)
        => EvaluateInchiFunction(inchi, "INCHI.MATCH", i => EvaluateSubstructureMatchCore(i, query, "INCHI.MATCH"));

    [ExcelFunction(Name = "NAME2SMILES", Category = "SMILES",
        Description = "Resolves name/CAS to canonical SMILES. Built-in offline catalog + CAS checksum; else PubChem API (30d cache, #N/A if offline/unknown).", IsMacroType = false)]
    public static object NameSmiles(
        [ExcelArgument(Name = "name", Description = ArgNameDesc)] string name)
    {
        if (IsWizard()) return "NAME2SMILES";
        if (string.IsNullOrWhiteSpace(name)) return ExcelError.ExcelErrorValue;
        try
        {
            var q = name.Trim();
            if (PubChemResolver.IsNumericTriplet(q) && !PubChemResolver.IsValidCasNumber(q))
                return ExcelError.ExcelErrorNA;

            var offline = PubChemResolver.ResolveNameToSmilesOffline(q);
            if (!string.IsNullOrWhiteSpace(offline))
                return offline!;

            var wbKey = TryGetCallerWorkbookKey();
            if (!NetworkPolicyManager.CanUsePubChemForDocument(wbKey))
            {
                NetworkPolicyManager.NotifyFormulaLookupBlocked("NAME2SMILES", q, wbKey);
                return ExcelError.ExcelErrorNA;
            }

            if (AddIn.IsOpen)
            {
                return ExcelAsyncUtil.Run("NAME2SMILES", new object[] { q, wbKey ?? "", NetworkPolicyManager.OnlineGeneration }, () =>
                {
                    var remote = PubChemResolver.ResolveNameToSmiles(q, documentKey: wbKey);
                    return !string.IsNullOrWhiteSpace(remote) ? (object)remote! : ExcelError.ExcelErrorNA;
                });
            }

            var smiles = PubChemResolver.ResolveNameToSmiles(q, documentKey: wbKey);
            return !string.IsNullOrWhiteSpace(smiles) ? smiles! : ExcelError.ExcelErrorNA;
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }

    [ExcelFunction(Name = "NAME2IMG", Category = "SMILES",
        Description = "[Excel 365/2024+] In-cell 2D image from name/CAS with key=value [style] and SMARTS [highlight]. Offline catalog + PubChem (30d cache). Use .FLOAT on Excel 2016-2021.", IsMacroType = true)]
    public static object NameImg(
        [ExcelArgument(Name = "name", Description = ArgNameDesc)] string name,
        [ExcelArgument(Name = "style", Description = ArgStyleDesc)] object? style = null,
        [ExcelArgument(Name = "highlight", Description = ArgHighlightDesc)] object? highlight = null)
    {
        if (IsWizard()) return "NAME2IMG";
        if (XlCall.Excel(XlCall.xlfCaller) is not ExcelReference caller ||
            caller.RowFirst != caller.RowLast || caller.ColumnFirst != caller.ColumnLast)
            return ExcelError.ExcelErrorValue;
        if (CellImages.IsUnsupportedForSheet(caller.SheetId)) return CellImages.UnsupportedMessage;
        if (string.IsNullOrWhiteSpace(name)) return ExcelError.ExcelErrorValue;
        if (!TryParseOptions("NAME2IMG", style, highlight, out _, out var optionError))
            return optionError!;

        try
        {
            var q = name.Trim();
            var smiles = PubChemResolver.ResolveNameToSmilesOffline(q);
            if (string.IsNullOrWhiteSpace(smiles))
            {
                if (PubChemResolver.IsNumericTriplet(q) && !PubChemResolver.IsValidCasNumber(q))
                    return ExcelError.ExcelErrorNA;

                var wbKey = TryGetWorkbookKey(caller);
                if (!NetworkPolicyManager.CanUsePubChemForDocument(wbKey))
                {
                    NetworkPolicyManager.NotifyFormulaLookupBlocked("NAME2IMG", q, wbKey);
                    return ExcelError.ExcelErrorNA;
                }

                if (AddIn.IsOpen)
                {
                    var asyncSmiles = ExcelAsyncUtil.Run("NAME2IMG_LOOKUP", new object[] { q, wbKey ?? "", NetworkPolicyManager.OnlineGeneration }, () =>
                    {
                        var remote = PubChemResolver.ResolveNameToSmiles(q, documentKey: wbKey);
                        return !string.IsNullOrWhiteSpace(remote) ? (object)remote! : ExcelError.ExcelErrorNA;
                    });
                    if (asyncSmiles is string resolved && !string.IsNullOrWhiteSpace(resolved))
                        smiles = resolved;
                    else
                        return asyncSmiles;
                }
                else
                {
                    smiles = PubChemResolver.ResolveNameToSmiles(q, documentKey: wbKey);
                }
            }
            if (string.IsNullOrWhiteSpace(smiles)) return ExcelError.ExcelErrorNA;
            return EvaluateImageUdf("NAME2IMG", smiles!, style, highlight, strictSmiles: true);
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("NAME2IMG: " + ex.Message);
            return ExcelError.ExcelErrorNA;
        }
    }

    /// <summary>
    /// Validates Excel-DNA style & highlight arguments and parses them via <see cref="RenderOptions.TryParse"/>.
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

    [ExcelCommand(MenuName = "SMILES", MenuText = "Show diagnostics")]
    public static void ShowDiagnostics() => LogDisplay.Show();
}
