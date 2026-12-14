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

        var offline = PubChemResolver.ResolveNameToSmilesOffline(q);
        if (!string.IsNullOrWhiteSpace(offline))
        {
            resolvedSmiles = offline;
            return true;
        }

        if (!NetworkPolicyManager.CanUsePubChemForDocument(wbKey))
        {
            NetworkPolicyManager.NotifyFormulaLookupBlocked(funcName, q, wbKey);
            return false;
        }

        if (AddIn.IsOpen)
        {
            var asyncResult = ExcelAsyncUtil.Run(asyncCacheKey, new object[] { q, wbKey ?? "", NetworkPolicyManager.OnlineGeneration }, () =>
            {
                var remote = PubChemResolver.ResolveNameToSmiles(q, documentKey: wbKey);
                return !string.IsNullOrWhiteSpace(remote) ? (object)remote! : ExcelError.ExcelErrorNA;
            });

            if (asyncResult is string asyncSmiles && !string.IsNullOrWhiteSpace(asyncSmiles))
            {
                resolvedSmiles = asyncSmiles;
                return true;
            }

            earlyReturn = asyncResult;
            return false;
        }

        var syncRemote = PubChemResolver.ResolveNameToSmiles(q, documentKey: wbKey);
        if (!string.IsNullOrWhiteSpace(syncRemote))
        {
            resolvedSmiles = syncRemote;
            return true;
        }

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
                return ExcelAsyncUtil.Run(wizardLabel, new object[] { canSmiles, wbKey ?? "", NetworkPolicyManager.OnlineGeneration }, () =>
                {
                    var remote = PubChemResolver.ResolveCompound(canSmiles, documentKey: wbKey);
                    var name = !string.IsNullOrWhiteSpace(remote.CompoundName) ? remote.CompoundName : remote.IupacName;
                    return !string.IsNullOrWhiteSpace(name) ? (object)name : ExcelError.ExcelErrorNA;
                });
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

    internal static object EvaluateAsyncPubChemLookup(
        string funcName,
        string query,
        Func<string, string?> offlineResolver,
        Func<string, string?, string?> onlineResolver)
    {
        var offline = offlineResolver(query);
        if (!string.IsNullOrWhiteSpace(offline))
            return offline!;

        var wbKey = TryGetCallerWorkbookKey();
        if (!NetworkPolicyManager.CanUsePubChemForDocument(wbKey))
        {
            NetworkPolicyManager.NotifyFormulaLookupBlocked(funcName, query, wbKey);
            return ExcelError.ExcelErrorNA;
        }

        if (AddIn.IsOpen)
        {
            return ExcelAsyncUtil.Run(funcName, new object[] { query, wbKey ?? "", NetworkPolicyManager.OnlineGeneration }, () =>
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
