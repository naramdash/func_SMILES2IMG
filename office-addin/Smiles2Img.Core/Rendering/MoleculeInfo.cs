using System;
using System.Collections.Generic;
using System.Globalization;
using System.Net;
using System.Text;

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

public sealed class MoleculeInfo
{
    public string CompoundName { get; set; } = "";
    public string IupacName { get; set; } = "";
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

    private readonly object _inchiSync = new();
    private string _inchi = "";
    private string _inchiKey = "";
    private volatile bool _inchiResolved = true;
    private Func<(string InChI, string InChIKey)>? _inchiResolver;

    internal void AttachLazyInchiResolver(Func<(string InChI, string InChIKey)> resolver)
    {
        lock (_inchiSync)
        {
            _inchiResolver = resolver;
            _inchiResolved = false;
        }
    }

    internal void CopyInchiStateFrom(MoleculeInfo source)
    {
        if (source._inchiResolved || source._inchiResolver == null)
        {
            lock (_inchiSync)
            {
                _inchi = source._inchi;
                _inchiKey = source._inchiKey;
                _inchiResolved = true;
                _inchiResolver = null;
            }
        }
        else
        {
            lock (_inchiSync)
            {
                _inchiResolver = source._inchiResolver;
                _inchiResolved = false;
            }
        }
    }

    private void EnsureInchiResolved()
    {
        if (_inchiResolved) return;
        lock (_inchiSync)
        {
            if (_inchiResolved) return;
            var resolver = _inchiResolver;
            if (resolver != null)
            {
                try
                {
                    var (inchi, key) = resolver();
                    _inchi = inchi ?? "";
                    _inchiKey = key ?? "";
                }
                catch
                {
                    _inchi = "";
                    _inchiKey = "";
                }
            }
            _inchiResolved = true;
            _inchiResolver = null;
        }
    }

    public string InChI
    {
        get { EnsureInchiResolved(); return _inchi; }
        set { lock (_inchiSync) { _inchi = value ?? ""; _inchiResolved = true; _inchiResolver = null; } }
    }

    public string InChIKey
    {
        get { EnsureInchiResolved(); return _inchiKey; }
        set { lock (_inchiSync) { _inchiKey = value ?? ""; _inchiResolved = true; _inchiResolver = null; } }
    }

    private bool ShowSmallMoleculeDescriptors => !IsReaction && !IsMacromolecule && !HasQueryOrDummyAtoms;
    private bool HasComputedLogP => ShowSmallMoleculeDescriptors && HasLogP;
    private bool HasComputedTpsa => ShowSmallMoleculeDescriptors && HasTpsa;
    private bool HasDistinctIupacName =>
        !string.IsNullOrWhiteSpace(IupacName) &&
        !string.Equals(IupacName, SubstanceName, StringComparison.OrdinalIgnoreCase);

    private static string FmtInv(double value, string format)
        => value.ToString(format, CultureInfo.InvariantCulture);

    private static string EscapeMarkdownCell(string? s)
    {
        if (string.IsNullOrEmpty(s)) return "";
        return s!.Replace("\r", "").Replace("\n", " ").Replace("|", @"\|").Trim();
    }

    public string FormatClipboardSummary(MoleculeSummaryFormat format = MoleculeSummaryFormat.CompactOneLine)
    {
        return format switch
        {
            MoleculeSummaryFormat.MultiLine => FormatMultiLine(),
            MoleculeSummaryFormat.ExcelTsvRow => FormatExcelTsv(includeHeader: false),
            MoleculeSummaryFormat.ExcelTsvWithHeader => FormatExcelTsv(includeHeader: true),
            MoleculeSummaryFormat.MarkdownTable => FormatMarkdownTable(),
            MoleculeSummaryFormat.Json => FormatJson(),
            _ => FormatCompactOneLine()
        };
    }

    public string FormatCompactOneLine()
    {
        if (IsReaction)
            return $"Reaction SMILES: {Smiles}";

        var parts = new List<string>();
        if (!string.IsNullOrWhiteSpace(CompoundName))
            parts.Add($"Name: {CompoundName}");
        if (!string.IsNullOrWhiteSpace(IupacName) && !string.Equals(IupacName, CompoundName, StringComparison.OrdinalIgnoreCase))
            parts.Add($"IUPAC: {IupacName}");
        if (!string.IsNullOrWhiteSpace(Formula))
            parts.Add($"Formula: {Formula}");
        if (MolecularWeight > 0)
            parts.Add($"MW: {FmtInv(MolecularWeight, "F2")} g/mol");
        if (ExactMass > 0)
            parts.Add($"Exact Mass: {FmtInv(ExactMass, "F4")}");
        if (HasComputedLogP)
            parts.Add($"LogP: {FmtInv(LogP, "F2")}");
        if (HasComputedTpsa)
            parts.Add($"TPSA: {FmtInv(Tpsa, "F1")} Å²");
        if (ShowSmallMoleculeDescriptors && HeavyAtomCount > 0)
            parts.Add($"Heavy/Rings/Arom/Fsp3: {HeavyAtomCount}/{RingCount}/{AromaticRingCount}/{FmtInv(Fsp3, "F2")}");
        parts.Add($"SMILES: {Smiles}");
        if (!string.IsNullOrWhiteSpace(InChI))
            parts.Add($"InChI: {InChI}");
        if (!string.IsNullOrWhiteSpace(InChIKey))
            parts.Add($"InChIKey: {InChIKey}");

        return string.Join(" | ", parts);
    }

    public string FormatMultiLine()
    {
        if (IsReaction)
            return $"Reaction SMILES:\r\n{Smiles}";

        var lines = new List<string>();
        if (!string.IsNullOrWhiteSpace(CompoundName))
            lines.Add($"Substance Name: {CompoundName}");
        if (!string.IsNullOrWhiteSpace(IupacName) && !string.Equals(IupacName, CompoundName, StringComparison.OrdinalIgnoreCase))
            lines.Add($"IUPAC Name: {IupacName}");
        if (!string.IsNullOrWhiteSpace(Formula))
            lines.Add($"Formula: {Formula}");
        if (MolecularWeight > 0)
            lines.Add($"Molecular Weight: {FmtInv(MolecularWeight, "F2")} g/mol");
        if (ExactMass > 0)
            lines.Add($"Exact Mass: {FmtInv(ExactMass, "F4")}");
        if (HasComputedLogP)
            lines.Add($"LogP: {FmtInv(LogP, "F2")}");
        if (HasComputedTpsa)
            lines.Add($"TPSA: {FmtInv(Tpsa, "F1")} Å²");
        if (ShowSmallMoleculeDescriptors)
        {
            lines.Add($"Heavy Atoms: {HeavyAtomCount}");
            lines.Add($"Rings (Total / Aromatic): {RingCount} / {AromaticRingCount}");
            lines.Add($"Fraction Csp3 (Fsp3): {FmtInv(Fsp3, "F2")}");
        }
        lines.Add($"SMILES: {Smiles}");
        if (!string.IsNullOrWhiteSpace(InChI))
            lines.Add($"InChI: {InChI}");
        if (!string.IsNullOrWhiteSpace(InChIKey))
            lines.Add($"InChIKey: {InChIKey}");

        return string.Join("\r\n", lines);
    }

    private static string CleanTsvField(string? s)
    {
        if (string.IsNullOrEmpty(s)) return "";
        return s!.Replace("\t", " ").Replace("\r", "").Replace("\n", " ").Trim();
    }

    public string FormatExcelTsv(bool includeHeader = false)
    {
        if (IsReaction)
            return includeHeader ? "Type\tSMILES\r\nReaction\t" + CleanTsvField(Smiles) : "Reaction\t" + CleanTsvField(Smiles);

        var rowValues = new List<string>
        {
            CleanTsvField(SubstanceName),
            CleanTsvField(Formula),
            MolecularWeight > 0 ? FmtInv(MolecularWeight, "F2") : "",
            ExactMass > 0 ? FmtInv(ExactMass, "F4") : "",
            HasComputedLogP ? FmtInv(LogP, "F2") : "",
            HasComputedTpsa ? FmtInv(Tpsa, "F1") : "",
            ShowSmallMoleculeDescriptors ? HeavyAtomCount.ToString(CultureInfo.InvariantCulture) : "",
            ShowSmallMoleculeDescriptors ? RingCount.ToString(CultureInfo.InvariantCulture) : "",
            ShowSmallMoleculeDescriptors ? AromaticRingCount.ToString(CultureInfo.InvariantCulture) : "",
            ShowSmallMoleculeDescriptors ? FmtInv(Fsp3, "F2") : "",
            CleanTsvField(Smiles),
            CleanTsvField(InChIKey)
        };
        string row = string.Join("\t", rowValues);

        if (!includeHeader)
            return row;

        var headerValues = new[]
        {
            "Name", "Formula", "MW (g/mol)", "Exact Mass", "LogP", "TPSA (Å²)",
            "Heavy Atoms", "Rings", "Aromatic Rings", "Fsp3", "SMILES", "InChIKey"
        };
        string header = string.Join("\t", headerValues);
        return header + "\r\n" + row;
    }

    public string FormatMarkdownTable()
    {
        if (IsReaction)
            return "| Property | Value |\r\n| :--- | :--- |\r\n| **Type** | Chemical Reaction |\r\n| **SMILES** | `" + EscapeMarkdownCell(Smiles) + "` |\r\n";

        var sb = new StringBuilder();
        sb.AppendLine("| Property | Value |");
        sb.AppendLine("| :--- | :--- |");
        if (!string.IsNullOrWhiteSpace(SubstanceName))
            sb.AppendLine($"| **Substance Name** | {EscapeMarkdownCell(SubstanceName)} |");
        if (HasDistinctIupacName)
            sb.AppendLine($"| **IUPAC Name** | {EscapeMarkdownCell(IupacName)} |");
        if (!string.IsNullOrWhiteSpace(Formula))
            sb.AppendLine($"| **Formula** | {EscapeMarkdownCell(Formula)} |");
        if (MolecularWeight > 0)
            sb.AppendLine($"| **Molecular Weight** | {FmtInv(MolecularWeight, "F2")} g/mol |");
        if (ExactMass > 0)
            sb.AppendLine($"| **Exact Mass** | {FmtInv(ExactMass, "F4")} |");
        if (HasComputedLogP)
            sb.AppendLine($"| **LogP** | {FmtInv(LogP, "F2")} |");
        if (HasComputedTpsa)
            sb.AppendLine($"| **TPSA** | {FmtInv(Tpsa, "F1")} Å² |");
        if (ShowSmallMoleculeDescriptors)
        {
            sb.AppendLine($"| **Heavy Atoms** | {HeavyAtomCount} |");
            sb.AppendLine($"| **Rings (Total / Aromatic)** | {RingCount} / {AromaticRingCount} |");
            sb.AppendLine($"| **Fraction Csp3 (Fsp3)** | {FmtInv(Fsp3, "F2")} |");
        }
        sb.AppendLine($"| **SMILES** | `{EscapeMarkdownCell(Smiles)}` |");
        if (!string.IsNullOrWhiteSpace(InChI))
            sb.AppendLine($"| **InChI** | `{EscapeMarkdownCell(InChI)}` |");
        if (!string.IsNullOrWhiteSpace(InChIKey))
            sb.AppendLine($"| **InChIKey** | `{EscapeMarkdownCell(InChIKey)}` |");

        return sb.ToString().TrimEnd();
    }

    public string FormatJson()
    {
        if (IsReaction)
            return "{\r\n  \"type\": \"reaction\",\r\n  \"smiles\": \"" + EscapeJson(Smiles) + "\"\r\n}";

        var sb = new StringBuilder();
        sb.AppendLine("{");
        sb.AppendLine($"  \"name\": \"{EscapeJson(SubstanceName)}\",");
        if (HasDistinctIupacName)
            sb.AppendLine($"  \"iupacName\": \"{EscapeJson(IupacName)}\",");
        if (!string.IsNullOrWhiteSpace(Formula))
            sb.AppendLine($"  \"formula\": \"{EscapeJson(Formula)}\",");
        if (MolecularWeight > 0)
            sb.AppendLine($"  \"molecularWeight\": {FmtInv(MolecularWeight, "F2")},");
        if (ExactMass > 0)
            sb.AppendLine($"  \"exactMass\": {FmtInv(ExactMass, "F4")},");
        if (HasComputedLogP)
            sb.AppendLine($"  \"logP\": {FmtInv(LogP, "F2")},");
        if (HasComputedTpsa)
            sb.AppendLine($"  \"tpsa\": {FmtInv(Tpsa, "F1")},");
        if (ShowSmallMoleculeDescriptors)
        {
            sb.AppendLine($"  \"heavyAtomCount\": {HeavyAtomCount},");
            sb.AppendLine($"  \"ringCount\": {RingCount},");
            sb.AppendLine($"  \"aromaticRingCount\": {AromaticRingCount},");
            sb.AppendLine($"  \"fsp3\": {FmtInv(Fsp3, "F2")},");
        }
        sb.AppendLine($"  \"smiles\": \"{EscapeJson(Smiles)}\",");
        if (!string.IsNullOrWhiteSpace(InChI))
            sb.AppendLine($"  \"inchi\": \"{EscapeJson(InChI)}\",");
        sb.AppendLine($"  \"inchiKey\": \"{EscapeJson(InChIKey)}\"");
        sb.Append("}");
        return sb.ToString();
    }

    private static string EscapeJson(string? s)
    {
        if (string.IsNullOrEmpty(s)) return "";
        var sb = new StringBuilder(s!.Length + 8);
        foreach (char ch in s)
        {
            switch (ch)
            {
                case '\\': sb.Append("\\\\"); break;
                case '"': sb.Append("\\\""); break;
                case '\b': sb.Append("\\b"); break;
                case '\f': sb.Append("\\f"); break;
                case '\n': sb.Append("\\n"); break;
                case '\r': sb.Append("\\r"); break;
                case '\t': sb.Append("\\t"); break;
                default:
                    if (ch < 0x20)
                        sb.Append("\\u").Append(((int)ch).ToString("x4", CultureInfo.InvariantCulture));
                    else
                        sb.Append(ch);
                    break;
            }
        }
        return sb.ToString();
    }

    public string FormatHtmlTable()
    {
        var rows = new List<(string Key, string Val)>();
        if (IsReaction)
        {
            rows.Add(("Type", "Chemical Reaction"));
            rows.Add(("Reaction SMILES", Smiles));
        }
        else
        {
            if (!string.IsNullOrWhiteSpace(SubstanceName)) rows.Add(("Substance Name", SubstanceName));
            if (HasDistinctIupacName) rows.Add(("IUPAC Name", IupacName));
            if (!string.IsNullOrWhiteSpace(Formula)) rows.Add(("Formula", Formula));
            if (MolecularWeight > 0) rows.Add(("Molecular Weight", $"{FmtInv(MolecularWeight, "F2")} g/mol"));
            if (ExactMass > 0) rows.Add(("Exact Mass", FmtInv(ExactMass, "F4")));
            if (HasComputedLogP) rows.Add(("LogP", FmtInv(LogP, "F2")));
            if (HasComputedTpsa) rows.Add(("TPSA", $"{FmtInv(Tpsa, "F1")} Å²"));
            if (ShowSmallMoleculeDescriptors)
            {
                rows.Add(("Heavy Atoms", HeavyAtomCount.ToString(CultureInfo.InvariantCulture)));
                rows.Add(("Rings (Total / Aromatic)", $"{RingCount} / {AromaticRingCount}"));
                rows.Add(("Fraction Csp3 (Fsp3)", FmtInv(Fsp3, "F2")));
            }
            rows.Add(("SMILES", Smiles));
            if (!string.IsNullOrWhiteSpace(InChI)) rows.Add(("InChI", InChI));
            if (!string.IsNullOrWhiteSpace(InChIKey)) rows.Add(("InChIKey", InChIKey));
        }

        var sb = new StringBuilder();
        sb.Append("<table style=\"border-collapse:collapse;font-family:'Segoe UI',Arial,sans-serif;font-size:10pt;border:1px solid #d1d5db;\">");
        sb.Append("<thead><tr style=\"background-color:#184c78;color:#ffffff;\">");
        sb.Append("<th style=\"padding:6px 14px;border:1px solid #d1d5db;text-align:left;\">Property</th>");
        sb.Append("<th style=\"padding:6px 14px;border:1px solid #d1d5db;text-align:left;\">Value</th>");
        sb.Append("</tr></thead><tbody>");
        bool alt = false;
        foreach (var (k, v) in rows)
        {
            string bg = alt ? "#f9fafb" : "#ffffff";
            sb.Append($"<tr style=\"background-color:{bg};\">");
            sb.Append($"<td style=\"padding:5px 12px;border:1px solid #e5e7eb;font-weight:600;color:#374151;\">{WebUtility.HtmlEncode(k)}</td>");
            sb.Append($"<td style=\"padding:5px 12px;border:1px solid #e5e7eb;color:#111827;\">{WebUtility.HtmlEncode(v)}</td>");
            sb.Append("</tr>");
            alt = !alt;
        }
        sb.Append("</tbody></table>");
        return sb.ToString();
    }

    public string FormatHtmlHorizontalTable(bool includeHeader = true)
    {
        if (IsReaction)
        {
            return "<table style=\"border-collapse:collapse;font-family:'Segoe UI',Arial,sans-serif;font-size:10pt;border:1px solid #d1d5db;\">" +
                   "<thead><tr style=\"background-color:#184c78;color:#ffffff;\"><th style=\"padding:6px 14px;border:1px solid #d1d5db;text-align:left;\">Type</th><th style=\"padding:6px 14px;border:1px solid #d1d5db;text-align:left;\">SMILES</th></tr></thead>" +
                   $"<tbody><tr><td style=\"padding:5px 12px;border:1px solid #e5e7eb;\">Reaction</td><td style=\"padding:5px 12px;border:1px solid #e5e7eb;\">{WebUtility.HtmlEncode(Smiles)}</td></tr></tbody></table>";
        }

        var headerValues = new[]
        {
            "Name", "Formula", "MW (g/mol)", "Exact Mass", "LogP", "TPSA (Å²)",
            "Heavy Atoms", "Rings", "Aromatic Rings", "Fsp3", "SMILES", "InChIKey"
        };
        var rowValues = new[]
        {
            CleanTsvField(SubstanceName),
            CleanTsvField(Formula),
            MolecularWeight > 0 ? FmtInv(MolecularWeight, "F2") : "",
            ExactMass > 0 ? FmtInv(ExactMass, "F4") : "",
            HasComputedLogP ? FmtInv(LogP, "F2") : "",
            HasComputedTpsa ? FmtInv(Tpsa, "F1") : "",
            ShowSmallMoleculeDescriptors ? HeavyAtomCount.ToString(CultureInfo.InvariantCulture) : "",
            ShowSmallMoleculeDescriptors ? RingCount.ToString(CultureInfo.InvariantCulture) : "",
            ShowSmallMoleculeDescriptors ? AromaticRingCount.ToString(CultureInfo.InvariantCulture) : "",
            ShowSmallMoleculeDescriptors ? FmtInv(Fsp3, "F2") : "",
            CleanTsvField(Smiles),
            CleanTsvField(InChIKey)
        };

        var sb = new StringBuilder();
        sb.Append("<table style=\"border-collapse:collapse;font-family:'Segoe UI',Arial,sans-serif;font-size:10pt;border:1px solid #d1d5db;\">");
        if (includeHeader)
        {
            sb.Append("<thead><tr style=\"background-color:#184c78;color:#ffffff;\">");
            foreach (var h in headerValues)
            {
                sb.Append($"<th style=\"padding:6px 12px;border:1px solid #d1d5db;text-align:left;\">{WebUtility.HtmlEncode(h)}</th>");
            }
            sb.Append("</tr></thead>");
        }
        sb.Append("<tbody><tr>");
        foreach (var v in rowValues)
        {
            sb.Append($"<td style=\"padding:5px 12px;border:1px solid #e5e7eb;color:#111827;\">{WebUtility.HtmlEncode(v)}</td>");
        }
        sb.Append("</tr></tbody></table>");
        return sb.ToString();
    }

    public string? FormatHtmlForSummary(MoleculeSummaryFormat format)
    {
        return format switch
        {
            MoleculeSummaryFormat.MultiLine => FormatHtmlTable(),
            MoleculeSummaryFormat.ExcelTsvRow => FormatHtmlHorizontalTable(includeHeader: false),
            MoleculeSummaryFormat.ExcelTsvWithHeader => FormatHtmlHorizontalTable(includeHeader: true),
            MoleculeSummaryFormat.MarkdownTable => FormatHtmlTable(),
            _ => null
        };
    }

    public string FormatDisplayMessage()
    {
        if (IsReaction)
            return $"[Reaction]\n\n• Reaction SMILES: {Smiles}";

        var sb = new StringBuilder();
        if (!string.IsNullOrWhiteSpace(CompoundName))
            sb.AppendLine($"• Substance Name: {CompoundName}");
        if (!string.IsNullOrWhiteSpace(IupacName) && !string.Equals(IupacName, CompoundName, StringComparison.OrdinalIgnoreCase))
            sb.AppendLine($"• IUPAC Name: {IupacName}");
        if (!string.IsNullOrWhiteSpace(Formula))
            sb.AppendLine($"• Formula: {Formula}");
        if (MolecularWeight > 0)
            sb.AppendLine($"• Molecular Weight (MW): {FmtInv(MolecularWeight, "F2")} g/mol");
        if (ExactMass > 0)
            sb.AppendLine($"• Exact Mass: {FmtInv(ExactMass, "F4")}");
        if (HasComputedLogP || HasComputedTpsa)
        {
            var physParts = new List<string>(2);
            if (HasComputedLogP) physParts.Add($"LogP (Crippen): {FmtInv(LogP, "F2")}");
            if (HasComputedTpsa) physParts.Add($"TPSA: {FmtInv(Tpsa, "F1")} Å²");
            sb.AppendLine("• " + string.Join(" | ", physParts));
        }
        if (ShowSmallMoleculeDescriptors)
            sb.AppendLine($"• Complexity: Heavy={HeavyAtomCount}, Rings={RingCount} (Arom={AromaticRingCount}), Fsp3={FmtInv(Fsp3, "F2")}");
        sb.AppendLine($"• Canonical SMILES: {Smiles}");
        if (!string.IsNullOrWhiteSpace(InChI))
            sb.AppendLine($"• InChI: {InChI}");
        if (!string.IsNullOrWhiteSpace(InChIKey))
            sb.Append($"• InChIKey: {InChIKey}");
        return sb.ToString().TrimEnd();
    }
}
