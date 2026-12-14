using System;
using System.Collections.Generic;
using System.Text;
using Smiles2Img.Rendering;

namespace Smiles2Img.UI;

/// <summary>
/// Catalog of bundled open-source components and full third-party license notice generator
/// displayed in <see cref="AboutDialog"/>.
/// </summary>
internal static class ThirdPartyComponentCatalog
{
    internal sealed class ComponentInfo
    {
        public string Name { get; set; } = "";
        public string Version { get; set; } = "";
        public string License { get; set; } = "";
        public string Website { get; set; } = "";
        public string Copyright { get; set; } = "";
        public string Description { get; set; } = "";
    }

    public static string GetRuntimeRdkitVersion()
    {
        try
        {
            var v = NativeRdkit.RdkitVersion;
            if (!string.IsNullOrWhiteSpace(v) && !string.Equals(v, "unknown", StringComparison.OrdinalIgnoreCase))
                return v;
        }
        catch { }
        return "2026.09.3";
    }

    public static string GetRuntimeInchiVersion()
    {
        try
        {
            var v = NativeRdkit.InchiVersion;
            if (!string.IsNullOrWhiteSpace(v) && !string.Equals(v, "unknown", StringComparison.OrdinalIgnoreCase))
                return v;
        }
        catch { }
        return "1.07.3";
    }

    public static List<ComponentInfo> BuildComponents() =>
    [
        new()
        {
            Name = "RDKit (Native Clang Build)",
            Version = GetRuntimeRdkitVersion(),
            License = "BSD 3-Clause License",
            Website = "https://github.com/rdkit/rdkit",
            Copyright = "Copyright (c) 2006-2026 Greg Landrum and RDKit contributors",
            Description = "Industry-standard cheminformatics calculation engine powering physicochemical descriptors (MW, ExactMass, Formula, LogP, TPSA, Rings, Fsp3), chirality-aware SMARTS matching, canonical SMILES, and InChI/InChIKey generation."
        },
        new()
        {
            Name = "EPAM Ketcher",
            Version = "3.21.0",
            License = "Apache License 2.0",
            Website = "https://github.com/epam/ketcher",
            Copyright = "Copyright (c) 2011-2024 EPAM Systems, Inc.",
            Description = "High-performance standalone molecular structure editor, chemical reaction canvas, and KET format serialization."
        },
        new()
        {
            Name = "EPAM Indigo Toolkit",
            Version = "1.49.0",
            License = "Apache License 2.0",
            Website = "https://github.com/epam/Indigo",
            Copyright = "Copyright (c) 2009-2024 EPAM Systems, Inc.",
            Description = "2D molecular layout engine, high-resolution PNG/SVG structure rasterizer, substructure highlighting/alignment renderer, and Ketcher KET JSON bridge."
        },
        new()
        {
            Name = "Mol* (Molstar) 3D Viewer",
            Version = "5.13.1",
            License = "Apache License 2.0 / MIT",
            Website = "https://github.com/molstar/molstar",
            Copyright = "Copyright (c) 2018-2024 Mol* contributors",
            Description = "Comprehensive macromolecular 3D visualization engine for PDB and AlphaFold structures, supporting interactive 3D model (.glb) generation."
        },
        new()
        {
            Name = "IUPAC InChI Toolkit",
            Version = GetRuntimeInchiVersion(),
            License = "IUPAC / InChI-Trust Licence #1.0",
            Website = "https://www.inchi-trust.org",
            Copyright = "Copyright (c) IUPAC and InChI Trust Limited",
            Description = "Standard algorithm for International Chemical Identifier (InChI) conversion, structure normalization, and 27-character InChIKey hashing."
        },
        new()
        {
            Name = "Excel-DNA & IntelliSense",
            Version = "1.9.0",
            License = "zlib / MIT License",
            Website = "https://github.com/Excel-DNA/ExcelDna",
            Copyright = "Copyright (c) 2005-2024 Govert van Drimmelen",
            Description = "High-speed C-API add-in framework connecting .NET to Microsoft Excel, providing in-cell function auto-completion and argument tooltips."
        },
        new()
        {
            Name = "Microsoft.Web.WebView2",
            Version = "1.0.4370.26",
            License = "Microsoft Software License",
            Website = "https://developer.microsoft.com/en-us/microsoft-edge/webview2/",
            Copyright = "Copyright (c) Microsoft Corporation",
            Description = "Chromium-based native embedding runtime enabling EPAM Ketcher and Mol* canvases inside Office without external browser processes."
        },
        new()
        {
            Name = "System.Drawing.Common",
            Version = "4.7.2",
            License = "MIT License",
            Website = "https://github.com/dotnet/runtime",
            Copyright = "Copyright (c) .NET Foundation and Contributors",
            Description = "Cross-platform GDI+ graphics primitives for rasterization, font measurement, and in-memory image streaming."
        }
    ];

    public static string BuildFullNoticesText()
    {
        var sb = new StringBuilder();
        sb.AppendLine("================================================================");
        sb.AppendLine(" func_SMILES2IMG (Excel · Word · PowerPoint)");
        sb.AppendLine($" Version: {ReleaseUpdateService.GetProductVersion()}");
        sb.AppendLine(" Author: KimJuho (naramdash)");
        sb.AppendLine($" Repository: {ReleaseUpdateService.RepoUrl}");
        sb.AppendLine($" Documentation: {ReleaseUpdateService.DocsUrl}");
        sb.AppendLine(" License: MIT License");
        sb.AppendLine("================================================================");
        sb.AppendLine();
        sb.AppendLine("Copyright (c) 2026 KimJuho");
        sb.AppendLine();
        sb.AppendLine("Permission is hereby granted, free of charge, to any person obtaining a copy");
        sb.AppendLine("of this software and associated documentation files (the \"Software\"), to deal");
        sb.AppendLine("in the Software without restriction, including without limitation the rights");
        sb.AppendLine("to use, copy, modify, merge, publish, distribute, sublicense, and/or sell");
        sb.AppendLine("copies of the Software, and to permit persons to whom the Software is");
        sb.AppendLine("furnished to do so, subject to the following conditions:");
        sb.AppendLine();
        sb.AppendLine("The above copyright notice and this permission notice shall be included in all");
        sb.AppendLine("copies or substantial portions of the Software.");
        sb.AppendLine();
        sb.AppendLine("THE SOFTWARE IS PROVIDED \"AS IS\", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR");
        sb.AppendLine("IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,");
        sb.AppendLine("FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE");
        sb.AppendLine("AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER");
        sb.AppendLine("LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,");
        sb.AppendLine("OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE");
        sb.AppendLine("SOFTWARE.");
        sb.AppendLine();
        sb.AppendLine("================================================================");
        sb.AppendLine(" THIRD-PARTY COMPONENTS & OPEN-SOURCE NOTICES");
        sb.AppendLine("================================================================");
        sb.AppendLine();

        foreach (var c in BuildComponents())
        {
            sb.AppendLine($"--- {c.Name} (v{c.Version}) ---");
            sb.AppendLine($"• License:     {c.License}");
            sb.AppendLine($"• Copyright:   {c.Copyright}");
            sb.AppendLine($"• Website:     {c.Website}");
            sb.AppendLine($"• Description: {c.Description}");
            sb.AppendLine();
        }

        sb.AppendLine("Notice regarding RDKit & BSD 3-Clause License:");
        sb.AppendLine("smiles2img_rdkit.dll statically links RDKit (BSD 3-Clause), RingDecomposerLib (BSD 3-Clause),");
        sb.AppendLine($"Boost C++ Headers (Boost Software License 1.0), and IUPAC InChI {GetRuntimeInchiVersion()}.");
        sb.AppendLine("Redistribution and use in source and binary forms, with or without modification,");
        sb.AppendLine("are permitted provided that the BSD 3-Clause conditions in THIRD_PARTY_NOTICES.md are met.");
        sb.AppendLine();
        sb.AppendLine("Notice regarding Microsoft Visual C++ Runtime:");
        sb.AppendLine("Indigo.Net includes Microsoft Visual C++ runtime DLLs (vcruntime140.dll, msvcp140.dll).");
        sb.AppendLine("Their respective Microsoft license terms apply; they are not relicensed under Apache-2.0.");
        sb.AppendLine();
        sb.AppendLine("Notice regarding IUPAC InChI library:");
        sb.AppendLine("The IUPAC International Chemical Identifier (InChI) library is provided under");
        sb.AppendLine("the IUPAC/InChI-Trust Licence #1.0.");

        return sb.ToString();
    }
}
