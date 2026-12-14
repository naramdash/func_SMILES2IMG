using System;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Excel.Images;
using Smiles2Img.Network;
using Smiles2Img.Rendering;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    internal static bool IsWizard() => AddIn.IsOpen && ExcelDnaUtil.IsInFunctionWizard();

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
            var sheetRef = XlCall.Excel(XlCall.xlSheetNm, caller) as string;
            return ExcelCallerResolver.TryParseWorkbookAndSheet(sheetRef, out var bookName, out _)
                ? bookName
                : null;
        }
        catch { }
        return null;
    }

    internal static object EvaluateImageUdf(
        string funcName,
        string? rawInput,
        object? style,
        object? highlight)
    {
        if (IsWizard()) return funcName;
        if (string.IsNullOrWhiteSpace(rawInput)) return ExcelError.ExcelErrorValue;
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(rawInput)) return ExcelError.ExcelErrorValue;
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

    internal static object EvaluateMoleculePropertyCore(
        string input,
        string wizardLabel,
        Func<MoleculeInfo, object?> selector,
        bool allowReaction = false)
    {
        if (IsWizard()) return wizardLabel;
        if (string.IsNullOrWhiteSpace(input)) return ExcelError.ExcelErrorValue;
        try
        {
            var info = MoleculePropertyCalculator.TryGetMoleculeInfo(input);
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

    internal static object EvaluateSmilesProperty(
        string smiles,
        string wizardLabel,
        Func<MoleculeInfo, object?> selector)
    {
        if (IsWizard()) return wizardLabel;
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(smiles)) return ExcelError.ExcelErrorValue;
        return EvaluateMoleculePropertyCore(smiles, wizardLabel, selector);
    }

    internal static object EvaluateInchiKeyCore(string input, string wizardLabel)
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

    internal static object EvaluateSubstructureMatchCore(string target, string query, string wizardLabel)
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

    /// <summary>
    /// Offline-first / async-PubChem name-to-SMILES resolver used by NAME2SMILES.
    /// Returns true with <paramref name="resolvedSmiles"/> when immediately available; otherwise returns false with
    /// the Excel return value (<see cref="ExcelError.ExcelErrorNA"/> or pending RTD async result).
    /// </summary>
    internal static bool TryResolveNameToSmilesAsyncAware(
        string funcName,
        string asyncCacheKey,
        string rawName,
        string? wbKey,
        out string? resolvedSmiles,
        out object earlyReturn)
    {
        resolvedSmiles = null;
        earlyReturn = ExcelError.ExcelErrorNA;

        var q = rawName.Trim();
        if (PubChemResolver.IsNumericTriplet(q) && !PubChemResolver.IsValidCasNumber(q))
            return false;

        var result = EvaluateAsyncPubChemLookupCore(
            funcName,
            asyncCacheKey,
            q,
            wbKey,
            PubChemResolver.ResolveNameToSmilesOffline,
            (query, docKey) => PubChemResolver.ResolveNameToSmiles(query, documentKey: docKey));

        if (result is string s && !string.IsNullOrWhiteSpace(s))
        {
            resolvedSmiles = s;
            return true;
        }

        earlyReturn = result;
        return false;
    }

    internal static object EvaluateNamePropertyAsyncAware(string input, string wizardLabel)
    {
        if (IsWizard()) return wizardLabel;
        if (string.IsNullOrWhiteSpace(input)) return ExcelError.ExcelErrorValue;

        try
        {
            var offlineInfo = MoleculePropertyCalculator.TryGetMoleculeInfo(input);
            if (offlineInfo == null || offlineInfo.HasQueryOrDummyAtoms || offlineInfo.IsReaction || string.IsNullOrWhiteSpace(offlineInfo.Smiles))
                return ExcelError.ExcelErrorNA;

            static string? PickName((string CompoundName, string IupacName) pair)
                => !string.IsNullOrWhiteSpace(pair.CompoundName) ? pair.CompoundName :
                   (!string.IsNullOrWhiteSpace(pair.IupacName) ? pair.IupacName : null);

            return EvaluateAsyncPubChemLookup(
                wizardLabel,
                offlineInfo.Smiles,
                canSmiles => PickName(PubChemResolver.ResolveCompoundOffline(canSmiles)),
                (canSmiles, wb) => PickName(PubChemResolver.ResolveCompound(canSmiles, documentKey: wb)));
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }

    internal static object EvaluateAsyncPubChemLookup(
        string funcName,
        string query,
        Func<string, string?> offlineResolver,
        Func<string, string?, string?> onlineResolver)
        => EvaluateAsyncPubChemLookupCore(funcName, funcName, query, TryGetCallerWorkbookKey(), offlineResolver, onlineResolver);

    private static object EvaluateAsyncPubChemLookupCore(
        string notifyFuncName,
        string asyncCacheKey,
        string query,
        string? wbKey,
        Func<string, string?> offlineResolver,
        Func<string, string?, string?> onlineResolver)
    {
        var offline = offlineResolver(query);
        if (!string.IsNullOrWhiteSpace(offline))
            return offline!;

        if (!NetworkPolicyManager.CanUsePubChemForDocument(wbKey))
        {
            NetworkPolicyManager.NotifyFormulaLookupBlocked(notifyFuncName, query, wbKey);
            return ExcelError.ExcelErrorNA;
        }

        if (AddIn.IsOpen)
        {
            return ExcelAsyncUtil.Run(asyncCacheKey, new object[] { query, wbKey ?? "", NetworkPolicyManager.OnlineGeneration }, () =>
            {
                var remote = onlineResolver(query, wbKey);
                return !string.IsNullOrWhiteSpace(remote) ? (object)remote! : ExcelError.ExcelErrorNA;
            });
        }

        var syncRemote = onlineResolver(query, wbKey);
        return !string.IsNullOrWhiteSpace(syncRemote) ? (object)syncRemote! : ExcelError.ExcelErrorNA;
    }

    internal static object EvaluateSmilesToCasAsyncAware(string input, string wizardLabel)
    {
        if (IsWizard()) return wizardLabel;
        if (string.IsNullOrWhiteSpace(input)) return ExcelError.ExcelErrorValue;

        try
        {
            var offlineInfo = MoleculePropertyCalculator.TryGetMoleculeInfo(input);
            if (offlineInfo == null || offlineInfo.HasQueryOrDummyAtoms || offlineInfo.IsReaction || string.IsNullOrWhiteSpace(offlineInfo.Smiles))
                return ExcelError.ExcelErrorNA;

            return EvaluateAsyncPubChemLookup(
                wizardLabel,
                offlineInfo.Smiles,
                PubChemResolver.ResolveSmilesToCasOffline,
                (canSmiles, wb) => PubChemResolver.ResolveSmilesToCas(canSmiles, documentKey: wb));
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }
}

public static partial class FloatFunctions
{
    internal static object EvaluateFloatImageUdf(
        string funcName,
        string? rawInput,
        object? style,
        object? highlight)
    {
        if (Functions.IsWizard()) return funcName;
        if (XlCall.Excel(XlCall.xlfCaller) is not ExcelReference caller ||
            caller.RowFirst != caller.RowLast || caller.ColumnFirst != caller.ColumnLast)
            return ExcelError.ExcelErrorValue;

        if (string.IsNullOrWhiteSpace(rawInput) ||
            !MoleculeRenderer.IsStrictSmilesFormulaInput(rawInput))
        {
            FloatingPictureUpdates.Remove(caller);
            return ExcelError.ExcelErrorValue;
        }

        if (!Functions.TryParseOptions(funcName, style, highlight, out var options, out var optionError))
        {
            FloatingPictureUpdates.Remove(caller);
            return optionError!;
        }

        try
        {
            var input = MoleculeRenderer.Normalize(rawInput!);
            var keySmiles = CellImages.Key(input, options);
            var pngSmiles = FloatingPictures.Render(keySmiles, () => MoleculeRenderer.Render(input, options));
            FloatingPictureUpdates.Place(caller, keySmiles, input, pngSmiles);
            return "";
        }
        catch (InvalidSmilesException ex)
        {
            LogDisplay.WriteLine($"{funcName}: " + ex.Message);
            FloatingPictureUpdates.Remove(caller);
            return ExcelError.ExcelErrorValue;
        }
        catch (Exception error)
        {
            LogDisplay.WriteLine($"{funcName}: " + error.Message);
            FloatingPictureUpdates.Remove(caller);
            return ExcelError.ExcelErrorNA;
        }
    }
}
