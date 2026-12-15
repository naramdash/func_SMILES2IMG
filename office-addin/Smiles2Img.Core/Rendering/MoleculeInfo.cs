using System;

namespace Smiles2Img.Rendering;

[Serializable]
public sealed class InvalidSmilesException(string message) : Exception(message);

public enum MoleculeSummaryFormat
{
    CompactOneLine,
    MultiLine,
    ExcelTsvRow,
    ExcelTsvWithHeader,
    MarkdownTable,
    Json
}

public sealed partial class MoleculeInfo
{
    public string CompoundName { get; set; } = "";
    public string IupacName { get; set; } = "";
    public string CasNumber { get; set; } = "";
    public string SubstanceName => !string.IsNullOrWhiteSpace(CompoundName) ? CompoundName : IupacName;
    public string Formula { get; set; } = "";
    public double MolecularWeight { get; set; }
    public double ExactMass { get; set; }
    public bool HasQueryOrDummyAtoms { get; set; }
    public double LogP { get; set; }
    public bool HasLogP { get; set; }
    public double Tpsa { get; set; }
    public bool HasTpsa { get; set; }
    public double TpsaWithSP { get; set; }
    public bool HasTpsaWithSP { get; set; }
    public int HeavyAtomCount { get; set; }
    public int RingCount { get; set; }
    public int AromaticRingCount { get; set; }
    public double Fsp3 { get; set; }
    public string Smiles { get; set; } = "";
    public bool IsReaction { get; set; }
    public bool IsMacromolecule { get; set; }
    internal bool CanHaveCasNumber =>
        !IsReaction && !IsMacromolecule && !HasQueryOrDummyAtoms && !string.IsNullOrWhiteSpace(Smiles);

    private readonly object _inchiSync = new();
    private string _inchi = "";
    private string _inchiKey = "";
    private volatile bool _inchiResolved = true;
    private Lazy<(string InChI, string InChIKey)>? _sharedInchiLazy;

    /// <summary>
    /// Creates an isolated shallow copy that shares any lazy InChI computation without mutating
    /// the source instance (protecting <see cref="MoleculePropertyCalculator"/> cached entries).
    /// </summary>
    public MoleculeInfo Clone()
    {
        var copy = new MoleculeInfo
        {
            CompoundName = CompoundName,
            IupacName = IupacName,
            CasNumber = CasNumber,
            Formula = Formula,
            MolecularWeight = MolecularWeight,
            ExactMass = ExactMass,
            HasQueryOrDummyAtoms = HasQueryOrDummyAtoms,
            LogP = LogP,
            HasLogP = HasLogP,
            Tpsa = Tpsa,
            HasTpsa = HasTpsa,
            TpsaWithSP = TpsaWithSP,
            HasTpsaWithSP = HasTpsaWithSP,
            HeavyAtomCount = HeavyAtomCount,
            RingCount = RingCount,
            AromaticRingCount = AromaticRingCount,
            Fsp3 = Fsp3,
            Smiles = Smiles,
            IsReaction = IsReaction,
            IsMacromolecule = IsMacromolecule
        };
        copy.CopyInchiStateFrom(this);
        return copy;
    }

    internal void AttachLazyInchiResolver(Func<(string InChI, string InChIKey)> resolver)
    {
        var shared = new Lazy<(string InChI, string InChIKey)>(() =>
        {
            try
            {
                var (inchi, key) = resolver();
                return (inchi ?? "", key ?? "");
            }
            catch
            {
                return ("", "");
            }
        }, System.Threading.LazyThreadSafetyMode.ExecutionAndPublication);

        lock (_inchiSync)
        {
            _sharedInchiLazy = shared;
            _inchiResolved = false;
        }
    }

    internal void CopyInchiStateFrom(MoleculeInfo source)
    {
        bool resolved;
        string inchi;
        string inchiKey;
        Lazy<(string InChI, string InChIKey)>? sharedLazy;
        lock (source._inchiSync)
        {
            resolved = source._inchiResolved;
            inchi = source._inchi;
            inchiKey = source._inchiKey;
            sharedLazy = source._sharedInchiLazy;
        }

        lock (_inchiSync)
        {
            if (resolved || sharedLazy == null)
            {
                _inchi = inchi;
                _inchiKey = inchiKey;
                _inchiResolved = true;
                _sharedInchiLazy = null;
            }
            else
            {
                _sharedInchiLazy = sharedLazy;
                _inchiResolved = false;
            }
        }
    }

    private void EnsureInchiResolved()
    {
        if (_inchiResolved) return;
        Lazy<(string InChI, string InChIKey)>? lazy;
        lock (_inchiSync)
        {
            if (_inchiResolved) return;
            lazy = _sharedInchiLazy;
        }

        var (inchi, key) = lazy != null ? lazy.Value : ("", "");
        lock (_inchiSync)
        {
            if (_inchiResolved) return;
            _inchi = inchi;
            _inchiKey = key;
            _inchiResolved = true;
            _sharedInchiLazy = null;
        }
    }

    public string InChI
    {
        get { EnsureInchiResolved(); return _inchi; }
        set { lock (_inchiSync) { _inchi = value ?? ""; _inchiResolved = true; _sharedInchiLazy = null; } }
    }

    public string InChIKey
    {
        get { EnsureInchiResolved(); return _inchiKey; }
        set { lock (_inchiSync) { _inchiKey = value ?? ""; _inchiResolved = true; _sharedInchiLazy = null; } }
    }
}
