using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Threading;
using com.epam.indigo;

namespace Smiles2Img.Rendering;

public static partial class MoleculeRenderer
{
    private const int MaxStructureInputLength = 16384;
    private static readonly char[] TransformSeparators = [' ', ',', '|', ';'];
    private static readonly Regex SmilesElementHintRegex = new(@"[CNOFPSKBrIcnops]", RegexOptions.Compiled);

    /// <summary>
    /// Thread-affine Indigo native session holding reusable Indigo, IndigoRenderer, IndigoInchi,
    /// and a small thread-local LRU cache of compiled SMARTS/query objects.
    /// Eliminates per-call native session allocation and repeated SMARTS compilation while preserving strict thread isolation.
    /// </summary>
    private sealed class IndigoSession : IDisposable
    {
        private const int QueryCacheCapacity = 64;
        private readonly Dictionary<string, LinkedListNode<(string Key, IndigoObject? Value)>> _queryCacheMap = new(StringComparer.Ordinal);
        private readonly LinkedList<(string Key, IndigoObject? Value)> _queryCacheLru = new();

        public Indigo Indigo { get; }
        public IndigoRenderer Renderer { get; }
        public IndigoInchi Inchi { get; }

        public IndigoSession()
        {
            NativeIndigo.EnsureInitialized();
            Indigo = new Indigo();
            Indigo.setOption("aromaticity-model", "generic");
            Renderer = new IndigoRenderer(Indigo);
            Inchi = new IndigoInchi(Indigo);
        }

        public void ResetAnalysisState()
        {
            Indigo.setSessionID();
            Indigo.setOption("aromaticity-model", "generic");
        }

        /// <summary>
        /// Returns a borrowed, thread-affine compiled SMARTS/query object (do NOT dispose the returned object).
        /// </summary>
        public IndigoObject? GetOrLoadCachedQuery(string query)
        {
            if (string.IsNullOrWhiteSpace(query)) return null;
            var key = query.Trim();

            if (_queryCacheMap.TryGetValue(key, out var node))
            {
                if (node != _queryCacheLru.First)
                {
                    _queryCacheLru.Remove(node);
                    _queryCacheLru.AddFirst(node);
                }
                return node.Value.Value;
            }

            var compiled = TryLoadQueryForMatching(Indigo, key);
            if (_queryCacheMap.Count >= QueryCacheCapacity && _queryCacheLru.Last != null)
            {
                var oldest = _queryCacheLru.Last;
                _queryCacheLru.RemoveLast();
                _queryCacheMap.Remove(oldest.Value.Key);
                try { oldest.Value.Value?.Dispose(); } catch { }
            }

            var newNode = new LinkedListNode<(string, IndigoObject?)>((key, compiled));
            _queryCacheLru.AddFirst(newNode);
            _queryCacheMap[key] = newNode;
            return compiled;
        }

        public void Dispose()
        {
            foreach (var entry in _queryCacheLru)
            {
                try { entry.Value?.Dispose(); } catch { }
            }
            _queryCacheLru.Clear();
            _queryCacheMap.Clear();
            try { Inchi.Dispose(); } catch { }
            try { Renderer.Dispose(); } catch { }
            try { Indigo.Dispose(); } catch { }
        }
    }

    private static readonly ThreadLocal<IndigoSession> ThreadSession = new(() => new IndigoSession(), trackAllValues: false);

    private static IndigoSession GetSession()
    {
        var session = ThreadSession.Value!;
        session.ResetAnalysisState();
        return session;
    }

    public static bool IsInchi(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return false;
        var trimmed = text!.Trim();
        return trimmed.StartsWith("InChI=", StringComparison.OrdinalIgnoreCase) ||
               trimmed.StartsWith("1S/", StringComparison.OrdinalIgnoreCase) ||
               trimmed.StartsWith("1/", StringComparison.OrdinalIgnoreCase);
    }

    public static string NormalizeInchi(string input)
    {
        var trimmed = input.Trim();
        if (trimmed.StartsWith("InChI=", StringComparison.OrdinalIgnoreCase))
            return trimmed;
        if (trimmed.StartsWith("1S/", StringComparison.OrdinalIgnoreCase) || trimmed.StartsWith("1/", StringComparison.OrdinalIgnoreCase))
            return "InChI=" + trimmed;
        return trimmed;
    }

    public static bool IsKet(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return false;
        var trimmed = text!.Trim();
        return trimmed.StartsWith("KET:", StringComparison.OrdinalIgnoreCase) ||
               (trimmed.StartsWith("{", StringComparison.Ordinal) &&
                (trimmed.Contains("\"root\"") || trimmed.Contains("\"nodes\"")));
    }

    public static string CleanKet(string? ket)
    {
        if (string.IsNullOrWhiteSpace(ket)) return "";
        var trimmed = ket!.Trim();
        if (trimmed.StartsWith("KET:", StringComparison.OrdinalIgnoreCase))
            return trimmed.Substring(4).Trim();
        return trimmed;
    }

    public static bool IsCdxml(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return false;
        var trimmed = text!.Trim();
        if (trimmed.StartsWith("CDXML:", StringComparison.OrdinalIgnoreCase))
            trimmed = trimmed.Substring(6).Trim();
        return trimmed.IndexOf("<CDXML", StringComparison.OrdinalIgnoreCase) >= 0 &&
               trimmed.IndexOf("</CDXML>", StringComparison.OrdinalIgnoreCase) >= 0;
    }

    public static string CleanCdxml(string? cdxml)
    {
        if (string.IsNullOrWhiteSpace(cdxml)) return "";
        var trimmed = cdxml!.Trim();
        if (trimmed.StartsWith("CDXML:", StringComparison.OrdinalIgnoreCase))
            return trimmed.Substring(6).Trim();
        return trimmed;
    }

    /// <summary>
    /// Returns true only when <paramref name="rawInput"/> is a single-line SMILES or reaction SMILES
    /// candidate — explicitly rejecting InChI, Ketcher KET JSON, ChemDraw CDXML, and multi-line Molfiles.
    /// Used by strict Excel SMILES2* / SMILES.MATCH formulas.
    /// </summary>
    public static bool IsStrictSmilesFormulaInput(string? rawInput)
    {
        if (string.IsNullOrWhiteSpace(rawInput)) return false;
        var trimmed = rawInput!.Trim();
        if (trimmed.StartsWith("SMILES:", StringComparison.OrdinalIgnoreCase))
            trimmed = trimmed.Substring(7).Trim();
        if (string.IsNullOrEmpty(trimmed) || trimmed.Length > MaxStructureInputLength)
            return false;
        if (IsInchi(trimmed) || IsKet(trimmed) || IsCdxml(trimmed))
            return false;
        if (trimmed.IndexOf('\r') >= 0 || trimmed.IndexOf('\n') >= 0)
            return false;
        return true;
    }

    public static string Normalize(string smiles)
    {
        var input = smiles?.Trim();
        if (!string.IsNullOrEmpty(input) && input!.StartsWith("SMILES:", StringComparison.OrdinalIgnoreCase))
            input = input.Substring(7).Trim();

        if (string.IsNullOrEmpty(input) || input!.Length > MaxStructureInputLength)
            throw new InvalidSmilesException($"Enter a SMILES or InChI string containing 1 to {MaxStructureInputLength} characters.");

        if (IsInchi(input))
            return NormalizeInchi(input!);

        if (!HasValidSmilesBrackets(input!))
            throw Invalid();

        return input!;
    }

    /// <summary>
    /// Fast offline check for whether a short string is likely a valid SMILES or reaction SMILES.
    /// Uses native RDKit for single-molecule SMILES and Indigo for reaction SMILES.
    /// </summary>
    public static bool IsLikelySmiles(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return false;
        var trimmed = text!.Trim();
        if (IsInchi(trimmed) || IsKet(trimmed) || IsCdxml(trimmed)) return false;
        if (trimmed.Length < 1 || trimmed.Length > 2000) return false;
        if (trimmed.IndexOf('\r') >= 0 || trimmed.IndexOf('\n') >= 0) return false;
        if (double.TryParse(trimmed, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out _))
            return false;
        if (!SmilesElementHintRegex.IsMatch(trimmed)) return false;
        if (!HasValidSmilesBrackets(trimmed)) return false;

        try
        {
            if (IsReactionSmiles(trimmed))
            {
                var session = GetSession();
                using var rxn = session.Indigo.loadReaction(trimmed);
                return rxn.countMolecules() > 0;
            }
            return NativeRdkit.Validate(trimmed, NativeRdkit.FormatSmiles);
        }
        catch
        {
            return false;
        }
    }

    private static bool IsSingleLineSmilesCandidate(string input)
        => !IsInchi(input) && !IsKet(input) && !IsCdxml(input) && input.IndexOf('\n') < 0 && input.IndexOf('\r') < 0;

    private static bool IsSmilesBondChar(char ch)
        => ch is '=' or '#' or '$' or '-' or ':' or '/' or '\\';

    private static bool HasValidSmilesBrackets(string input)
    {
        if (string.IsNullOrEmpty(input) || input.Length > MaxStructureInputLength)
            return false;

        var branches = 0;
        var inAtom = false;
        var inCxExtension = false;
        var prev = '\0';
        foreach (var character in input)
        {
            if (inCxExtension)
                continue;

            if (!inAtom && char.IsWhiteSpace(character))
            {
                inCxExtension = true;
                continue;
            }

            if (character == '[' && !inAtom)
            {
                inAtom = true;
            }
            else if (character == ']' && inAtom)
            {
                if (prev == '[')
                    return false;
                inAtom = false;
            }
            else if (character is '[' or ']')
            {
                return false;
            }
            else if (!inAtom && character == '(')
            {
                branches++;
            }
            else if (!inAtom && character == ')')
            {
                if (prev == '(' || --branches < 0)
                    return false;
            }
            else if (!inAtom)
            {
                if (IsSmilesBondChar(character) && IsSmilesBondChar(prev))
                    return false;
                if (character == '.' && prev == '.')
                    return false;
            }

            prev = character;
        }

        return !inAtom && branches == 0;
    }

    private static string? GetBadValenceError(IndigoObject mol)
    {
        try
        {
            var err = mol.checkBadValence();
            return string.IsNullOrWhiteSpace(err) ? null : err.Trim();
        }
        catch
        {
            return null;
        }
    }

    private static string StripStructurePrefixes(string? rawInput, out string? embeddedSmiles)
    {
        embeddedSmiles = null;
        if (string.IsNullOrWhiteSpace(rawInput)) return "";

        var input = rawInput!.Trim();
        var smilesIdx = input.IndexOf("\nSMILES:", StringComparison.OrdinalIgnoreCase);
        if (smilesIdx >= 0)
        {
            embeddedSmiles = input.Substring(smilesIdx + 8).Trim();
            input = input.Substring(0, smilesIdx).Trim();
        }

        if (input.StartsWith("KET:", StringComparison.OrdinalIgnoreCase))
            input = input.Substring(4).Trim();
        else if (input.StartsWith("SMILES:", StringComparison.OrdinalIgnoreCase))
            input = input.Substring(7).Trim();

        return input;
    }

    private static bool IsReactionSmiles(string input)
        => !IsInchi(input) && !IsKet(input) && !IsCdxml(input) && input.IndexOf('>') >= 0;

    private static IndigoObject ParseReaction(Indigo indigo, string input, out int totalAtoms)
    {
        IndigoObject rxn;
        try
        {
            rxn = indigo.loadReaction(input);
        }
        catch (IndigoException ex) { throw new InvalidSmilesException("Indigo: " + ex.Message); }

        totalAtoms = 0;
        try
        {
            foreach (IndigoObject component in rxn.iterateMolecules())
            {
                using (component)
                {
                    totalAtoms += component.countAtoms();
                    var badValence = GetBadValenceError(component);
                    if (badValence != null)
                        throw new InvalidSmilesException("Indigo: " + badValence);
                }
            }

            if (totalAtoms == 0)
                throw Invalid();
        }
        catch
        {
            rxn.Dispose();
            throw;
        }

        return rxn;
    }

    private static IndigoObject Parse(IndigoSession session, string input)
    {
        IndigoObject molecule;
        try
        {
            molecule = IsInchi(input)
                ? session.Inchi.loadMolecule(NormalizeInchi(input))
                : session.Indigo.loadMolecule(input);
        }
        catch (IndigoException ex) { throw new InvalidSmilesException("Indigo: " + ex.Message); }

        try
        {
            if (molecule.countAtoms() == 0)
                throw Invalid();

            var badValence = GetBadValenceError(molecule);
            if (badValence != null)
                throw new InvalidSmilesException("Indigo: " + badValence);

            return molecule;
        }
        catch
        {
            molecule.Dispose();
            throw;
        }
    }

    private static InvalidSmilesException Invalid() => new("Invalid SMILES or InChI string.");
}
