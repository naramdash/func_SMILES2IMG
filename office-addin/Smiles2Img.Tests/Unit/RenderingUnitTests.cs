using System;
using System.Drawing;
using System.IO;
using System.Linq;
using com.epam.indigo;
using ExcelDna.Integration;
using Smiles2Img;
using static Smiles2Img.Tests.TestAssert;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.Editors;
using Smiles2Img.Office;
using Smiles2Img.Excel.Editors;
using Smiles2Img.Excel.Formulas;
using Smiles2Img.Excel.Images;

namespace Smiles2Img.Tests.Unit;

internal static class RenderingUnitTests
{
    public const string SampleKet = "{\"root\":{\"nodes\":[{\"$ref\":\"mol0\"}]},\"mol0\":{\"type\":\"molecule\",\"atoms\":[{\"label\":\"C\",\"location\":[0,0,0]},{\"label\":\"O\",\"location\":[1,0,0]}],\"bonds\":[{\"type\":1,\"atoms\":[0,1]}]}}";

    public static readonly Action[] Suites =
    [
        RunBasicPngRenderingTests,
        RunInvalidInputTests,
        RunExcelFunctionAttributeTests,
        RunFloatingPictureGeometryTests,
        RunParseOptionsAndDomainStyleTests,
        RunKetAndInchiRenderingTests,
        RunStructureMetadataAndMolstarSessionTests,
        RunChemDrawBinaryCdxAndMdlctTests,
        RunVectorSvgTests,
    ];

    private static void RunBasicPngRenderingTests()
    {
        var samples = new[] { "CCO", "c1ccccc1", "C[C@H](O)C(=O)O", "[NH4+].[Cl-]", "CC(=O)Oc1ccccc1C(=O)O", "Cn1cnc2c1c(=O)n(C)c(=O)n2C" };
        foreach (var smiles in samples)
        {
            var png = MoleculeRenderer.Render(smiles);
            Check(png.Take(8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }), "PNG signature");
            using var stream = new MemoryStream(png);
            using var bitmap = new Bitmap(stream);
            Check(bitmap.Width >= 200 && bitmap.Height >= 100, "PNG dimensions fit the molecule");
            var ink = 0;
            for (var y = 0; y < bitmap.Height; y++)
                for (var x = 0; x < bitmap.Width; x++)
                {
                    var color = bitmap.GetPixel(x, y);
                    if (color.A > 0 && (color.R < 220 || color.G < 220 || color.B < 220)) ink++;
                }
            Check(ink > 20, $"PNG must contain a visible molecule ({smiles})");
        }
        PassSuite("Unit: Basic 2D PNG Rendering (6 reference molecules)");
    }

    private static void RunInvalidInputTests()
    {
        foreach (var input in new[] { "", " ", new string('C', 16385), "not-a-smiles", "C1CC", "C(C" })
        {
            try
            {
                MoleculeRenderer.Render(input);
                throw new Exception("Accepted invalid SMILES: " + input);
            }
            catch (InvalidSmilesException) { }
        }
        Check(MoleculeRenderer.Normalize(new string('C', 2005)).Length == 2005, "Normalize accepts valid structures over 2000 characters up to 16384");
        PassSuite("Unit: Invalid SMILES Rejection & Input Guardrails");
    }

    private static void RunExcelFunctionAttributeTests()
    {
        var name = typeof(Functions).GetMethod(nameof(Functions.Img))!.GetCustomAttributes(typeof(ExcelFunctionAttribute), false)
            .Cast<ExcelFunctionAttribute>().Single().Name;
        Check(name == "SMILES2IMG", "Excel function name");

        var floatAttribute = typeof(FloatFunctions).GetMethod(nameof(FloatFunctions.ImgFloat))!.GetCustomAttributes(typeof(ExcelFunctionAttribute), false)
            .Cast<ExcelFunctionAttribute>().Single();
        Check(floatAttribute.Name == "SMILES2IMG.FLOAT", "Floating Excel function name");
        Check(floatAttribute.IsMacroType, "Floating function must be IsMacroType=true for caller reference");
        Check(floatAttribute.Description.StartsWith("[Excel 2016-2021]") && floatAttribute.Description.Length <= 255, "Floating function states its Excel requirement");

        var nativeAttribute = typeof(Functions).GetMethod(nameof(Functions.Img))!.GetCustomAttributes(typeof(ExcelFunctionAttribute), false)
            .Cast<ExcelFunctionAttribute>().Single();
        Check(nativeAttribute.IsMacroType, "Native function must be IsMacroType=true");
        Check(nativeAttribute.Description.StartsWith("[Excel 365/2024+]") && nativeAttribute.Description.Contains(".FLOAT") && nativeAttribute.Description.Length <= 255,
            "In-cell function states its Excel requirement");

        var inchiSmilesAttr = typeof(Functions).GetMethod(nameof(Functions.InchiSmiles))!.GetCustomAttributes(typeof(ExcelFunctionAttribute), false)
            .Cast<ExcelFunctionAttribute>().Single();
        Check(inchiSmilesAttr.Name == "INCHI2SMILES" && !inchiSmilesAttr.IsMacroType && inchiSmilesAttr.IsThreadSafe, "INCHI2SMILES bridge function registration");

        var inchiKeyAttr = typeof(Functions).GetMethod(nameof(Functions.InchiKey))!.GetCustomAttributes(typeof(ExcelFunctionAttribute), false)
            .Cast<ExcelFunctionAttribute>().Single();
        Check(inchiKeyAttr.Name == "INCHI2INCHIKEY" && !inchiKeyAttr.IsMacroType && inchiKeyAttr.IsThreadSafe, "INCHI2INCHIKEY bridge function registration");

        var nameSmilesAttr = typeof(Functions).GetMethod(nameof(Functions.NameSmiles))!.GetCustomAttributes(typeof(ExcelFunctionAttribute), false)
            .Cast<ExcelFunctionAttribute>().Single();
        Check(nameSmilesAttr.Name == "NAME2SMILES" && !nameSmilesAttr.IsMacroType, "NAME2SMILES bridge function registration");

        var smilesNameAttr = typeof(Functions).GetMethod(nameof(Functions.SmilesName))!.GetCustomAttributes(typeof(ExcelFunctionAttribute), false)
            .Cast<ExcelFunctionAttribute>().Single();
        Check(smilesNameAttr.Name == "SMILES2NAME" && !smilesNameAttr.IsMacroType, "SMILES2NAME bridge function registration");

        var casSmilesAttr = typeof(Functions).GetMethod(nameof(Functions.CasSmiles))!.GetCustomAttributes(typeof(ExcelFunctionAttribute), false)
            .Cast<ExcelFunctionAttribute>().Single();
        Check(casSmilesAttr.Name == "CAS2SMILES" && !casSmilesAttr.IsMacroType, "CAS2SMILES bridge function registration");

        var smilesCasAttr = typeof(Functions).GetMethod(nameof(Functions.SmilesCas))!.GetCustomAttributes(typeof(ExcelFunctionAttribute), false)
            .Cast<ExcelFunctionAttribute>().Single();
        Check(smilesCasAttr.Name == "SMILES2CAS" && !smilesCasAttr.IsMacroType, "SMILES2CAS bridge function registration");

        var casNameAttr = typeof(Functions).GetMethod(nameof(Functions.CasName))!.GetCustomAttributes(typeof(ExcelFunctionAttribute), false)
            .Cast<ExcelFunctionAttribute>().Single();
        Check(casNameAttr.Name == "CAS2NAME" && !casNameAttr.IsMacroType, "CAS2NAME bridge function registration");

        var nameCasAttr = typeof(Functions).GetMethod(nameof(Functions.NameCas))!.GetCustomAttributes(typeof(ExcelFunctionAttribute), false)
            .Cast<ExcelFunctionAttribute>().Single();
        Check(nameCasAttr.Name == "NAME2CAS" && !nameCasAttr.IsMacroType, "NAME2CAS bridge function registration");

        var udfCount = 0;
        foreach (var type in new[] { typeof(Functions), typeof(FloatFunctions) })
        {
            foreach (var method in type.GetMethods(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Static))
            {
                var fnAttr = method.GetCustomAttributes(typeof(ExcelFunctionAttribute), false).Cast<ExcelFunctionAttribute>().FirstOrDefault();
                if (fnAttr == null) continue;
                udfCount++;
                var desc = fnAttr.Description ?? string.Empty;
                Check(!string.IsNullOrWhiteSpace(desc) && desc.Length <= 255,
                    $"ExcelFunction {fnAttr.Name} description within 255-char Excel limit (len={desc.Length})");
                Check(!desc.Contains('\r') && !desc.Contains('\n'),
                    $"ExcelFunction {fnAttr.Name} description is single-line");

                if (fnAttr.Name!.EndsWith("2LOGP", StringComparison.Ordinal))
                    Check(desc.Contains("Wildman-Crippen") && desc.Contains("not experimental"),
                        $"ExcelFunction {fnAttr.Name} states Wildman-Crippen model caveat");
                if (fnAttr.Name.EndsWith("2TPSA", StringComparison.Ordinal))
                    Check(desc.Contains("RDKit") && desc.Contains("PubChem"),
                        $"ExcelFunction {fnAttr.Name} states RDKit vs PubChem TPSA mode");
                if (fnAttr.Name.EndsWith("2AROMATIC", StringComparison.Ordinal))
                    Check(desc.Contains("RDKit"),
                        $"ExcelFunction {fnAttr.Name} states RDKit aromaticity model");
                if (fnAttr.Name.EndsWith("2FSP3", StringComparison.Ordinal))
                    Check(desc.Contains("0.00"),
                        $"ExcelFunction {fnAttr.Name} states 0.00 range / carbon-free convention");
                if (fnAttr.Name.StartsWith("SMILES2", StringComparison.Ordinal) || fnAttr.Name == "SMILES.MATCH" ||
                    fnAttr.Name.StartsWith("INCHI2", StringComparison.Ordinal) || fnAttr.Name.StartsWith("CAS2", StringComparison.Ordinal))
                    Check(desc.Contains("#VALUE!"),
                        $"ExcelFunction {fnAttr.Name} documents #VALUE! strict input validation");
                if (fnAttr.Name.StartsWith("NAME2", StringComparison.Ordinal) || fnAttr.Name.EndsWith("2NAME", StringComparison.Ordinal) ||
                    fnAttr.Name.StartsWith("CAS2", StringComparison.Ordinal) || fnAttr.Name.EndsWith("2CAS", StringComparison.Ordinal))
                    Check(desc.Contains("PubChem"),
                        $"ExcelFunction {fnAttr.Name} documents PubChem lookup behavior");

                foreach (var param in method.GetParameters())
                {
                    var argAttr = param.GetCustomAttributes(typeof(ExcelArgumentAttribute), false).Cast<ExcelArgumentAttribute>().FirstOrDefault();
                    if (argAttr != null)
                    {
                        var argDesc = argAttr.Description ?? string.Empty;
                        Check(!string.IsNullOrWhiteSpace(argDesc) && argDesc.Length <= 255,
                            $"ExcelArgument {fnAttr.Name}.{param.Name} description within 255-char Excel limit (len={argDesc.Length})");
                        Check(!argDesc.Contains('\r') && !argDesc.Contains('\n'),
                            $"ExcelArgument {fnAttr.Name}.{param.Name} description is single-line");
                        if (param.Name == "style" && fnAttr.Name.Contains("2IMG"))
                            Check(argDesc.Contains("theme=") && argDesc.Contains("bg=") && argDesc.Contains("ink=") && argDesc.Contains("hl-color="),
                                $"ExcelArgument {fnAttr.Name}.style documents key=value options (theme=, bg=, ink=, hl-color=)");
                        if (param.Name == "highlight" && fnAttr.Name.Contains("2IMG"))
                            Check(argDesc.Contains("SMARTS") && argDesc.Contains("#VALUE!"),
                                $"ExcelArgument {fnAttr.Name}.highlight documents SMARTS and #VALUE!");
                    }
                }
            }
        }
        Check(udfCount == 22, $"Expected 22 registered Excel UDFs, found {udfCount}");

        PassSuite("Unit: Excel-DNA Function Registration & Metadata Attributes");
    }

    private static void RunFloatingPictureGeometryTests()
    {
        var wide = FloatingPictures.Fit(100, 50, 200, 100, 3.0);
        Check(Math.Abs(wide.Height - 96) < 1e-9 && Math.Abs(wide.Width - 288) > 1 && Math.Abs(wide.Width / wide.Height - 3.0) < 1e-9 || Math.Abs(wide.Width - 196) < 1e-9,
            "Fit keeps aspect ratio");
        var tall = FloatingPictures.Fit(0, 0, 100, 300, 2.0);
        Check(Math.Abs(tall.Width - 96) < 1e-9 && Math.Abs(tall.Height - 48) < 1e-9 && Math.Abs(tall.Left - 2) < 1e-9 && Math.Abs(tall.Top - 126) < 1e-9,
            "Fit centers a width-bound picture");
        var flat = FloatingPictures.Fit(0, 0, 300, 100, 1.0);
        Check(Math.Abs(flat.Width - 96) < 1e-9 && Math.Abs(flat.Height - 96) < 1e-9 && Math.Abs(flat.Left - 102) < 1e-9 && Math.Abs(flat.Top - 2) < 1e-9,
            "Fit centers a height-bound picture");
        var title = FloatingPictures.Title("C_ABC", 1.75);
        Check(FloatingPictures.TryParseTitle(title, out var titleKey, out var titleAspect) && titleKey == "C_ABC" && titleAspect == 1.75, "Title round-trip");
        Check(!FloatingPictures.TryParseTitle("Picture 1", out _, out _) && !FloatingPictures.TryParseTitle(null, out _, out _), "Foreign shapes are not owned");
        var aspectPng = MoleculeRenderer.Render("CCO");
        using (var aspectStream = new MemoryStream(aspectPng))
        using (var aspectBitmap = new Bitmap(aspectStream))
            Check(Math.Abs(FloatingPictures.Aspect(aspectPng) - (double)aspectBitmap.Width / aspectBitmap.Height) < 1e-9, "PNG aspect from header");

        PassSuite("Unit: FloatingPictures Fit, Title & Aspect Ratio Helpers");
    }

    private static void RunParseOptionsAndDomainStyleTests()
    {
        var opt1 = Functions.ParseOptions(null, null);
        Check(opt1.Color == true && opt1.Transform == null && opt1.Background == "transparent" && opt1.BaseColor == null,
            "ParseOptions default (transparent color)");
        var opt2 = Functions.ParseOptions("bg=trans");
        Check(opt2.Color == true && opt2.Transform == null && opt2.Background == "transparent", "ParseOptions bg=trans");
        var opt3 = Functions.ParseOptions("bg=white");
        Check(opt3.Color == true && opt3.Transform == null && opt3.Background == "white", "ParseOptions bg=white");
        var opt4 = Functions.ParseOptions("bg=yellow");
        Check(opt4.Color == true && opt4.Transform == null && opt4.Background == "yellow", "ParseOptions CSS color bg=yellow");
        var opt5 = Functions.ParseOptions("bg=#FFFF00 rot=90");
        Check(opt5.Color == true && opt5.Transform == "rot90" && opt5.Background == "#ffff00", "ParseOptions hex bg + rot=90");
        var opt6 = Functions.ParseOptions("theme=bw rot=90");
        Check(opt6.Color == false && opt6.Transform == "rot90" && opt6.Background == "transparent", "ParseOptions theme=bw + rot=90");

        var optBwNum = Functions.ParseOptions("theme=bw label=num");
        Check(optBwNum.Color == false && optBwNum.AtomNumbers == true && optBwNum.StereoLabels == false, "ParseOptions theme=bw label=num");
        var optStereoH = Functions.ParseOptions("bg=white label=stereo,h");
        Check(optStereoH.StereoLabels == true && optStereoH.UnfoldHydrogens == true && optStereoH.Background == "white", "ParseOptions bg=white label=stereo,h");
        var optDarkWhite = Functions.ParseOptions("theme=dark bg=#1e1e1e label=stereo");
        Check(optDarkWhite.Color == true && optDarkWhite.BaseColor == "white" && optDarkWhite.StereoLabels == true && optDarkWhite.Background == "#1e1e1e",
            "ParseOptions theme=dark bg=#1e1e1e label=stereo");
        var optDarkOrderFlipped = Functions.ParseOptions("bg=#1e1e1e theme=dark label=stereo");
        Check(optDarkWhite.ToKeyString() == optDarkOrderFlipped.ToKeyString(),
            "ParseOptions theme= and bg= are strictly orthogonal and order-independent");
        var optCustomInk = Functions.ParseOptions("ink=#003366 label=num,stereo rot=180");
        Check(optCustomInk.BaseColor == "#003366" && optCustomInk.AtomNumbers == true && optCustomInk.StereoLabels == true && optCustomInk.Transform == "rot180",
            "ParseOptions custom ink + label=num,stereo + rot=180");
        var optCarb = Functions.ParseOptions("carbon=all label=num");
        Check(optCarb.AllCarbons == true && optCarb.CarbonMode == CarbonLabelMode.All && optCarb.AtomNumbers == true, "ParseOptions carbon=all label=num");
        var optLabelUnion = Functions.ParseOptions("label=num label=stereo label=h");
        Check(optLabelUnion.AtomNumbers && optLabelUnion.StereoLabels && optLabelUnion.UnfoldHydrogens,
            "ParseOptions merges repeated label= tokens as a union");

        // v2.1: Excel XLL 255-char argument description guard + 13 canonical keys + preset= + ToMinimalStyleString()
        Check(Functions.ArgStyleDesc.Length <= 255, $"Excel XLL ArgStyleDesc length ({Functions.ArgStyleDesc.Length}) must be <= 255 chars");
        var optAcs = Functions.ParseOptions("preset=acs");
        Check(optAcs.Preset == StylePresetId.Acs && optAcs.Theme == ColorTheme.Bw && optAcs.Color == false &&
              optAcs.RelativeThickness == 1.0 && optAcs.EffectiveBondSpacingPercent == 18.0 && optAcs.CenterDoubleBondWhenStereoAdjacent,
            "ParseOptions preset=acs sets ACS 1996 monochrome parameters");
        var optAcsColor = Functions.ParseOptions("preset=acs theme=color label=stereo");
        Check(optAcsColor.Theme == ColorTheme.Color && optAcsColor.Color == true && optAcsColor.RelativeThickness == 1.0 && optAcsColor.StereoLabels,
            "ParseOptions preset=acs theme=color overrides palette while preserving ACS geometry");
        var optAcsColorPreset = Functions.ParseOptions("preset=acs-color");
        Check(optAcsColorPreset.Preset == StylePresetId.AcsColor && optAcsColorPreset.Theme == ColorTheme.Color &&
              optAcsColorPreset.RelativeThickness == 1.0 && optAcsColorPreset.EffectiveBondSpacingPercent == 18.0 &&
              optAcsColorPreset.CenterDoubleBondWhenStereoAdjacent,
            "ParseOptions preset=acs-color sets ACS 1996 thin geometry with CPK color");
        var optTextbook = Functions.ParseOptions("preset=textbook");
        Check(optTextbook.Preset == StylePresetId.Textbook && optTextbook.Theme == ColorTheme.Color &&
              optTextbook.EffectiveThickness == RenderOptions.DefaultRelativeThickness &&
              optTextbook.CarbonMode == CarbonLabelMode.All && !optTextbook.UnfoldHydrogens,
            "ParseOptions preset=textbook sets all-carbon CPK color textbook style");
        var optExpanded = Functions.ParseOptions("preset=expanded");
        Check(optExpanded.Preset == StylePresetId.Expanded && optExpanded.Theme == ColorTheme.Bw &&
              optExpanded.RelativeThickness == 1.4 && optExpanded.CarbonMode == CarbonLabelMode.All &&
              optExpanded.UnfoldHydrogens,
            "ParseOptions preset=expanded sets B&W 1.4 weight + all carbons + unfolded explicit hydrogens");
        var optExpandedToAcs = Functions.ParseOptions("preset=expanded preset=acs");
        Check(optExpandedToAcs.Preset == StylePresetId.Acs && !optExpandedToAcs.UnfoldHydrogens && optExpandedToAcs.CarbonMode == null,
            "ParseOptions preset=expanded preset=acs clears expanded UnfoldHydrogens cleanly");
        var optManualHKeep = Functions.ParseOptions("label=h preset=acs");
        Check(optManualHKeep.Preset == StylePresetId.Acs && optManualHKeep.UnfoldHydrogens,
            "ParseOptions label=h preset=acs preserves explicit user label=h across non-expanded preset");
        var optPatent = Functions.ParseOptions("preset=patent");
        Check(optPatent.Theme == ColorTheme.Bw && optPatent.RelativeThickness == 1.8 && optPatent.EffectiveBondSpacingPercent == 20.0 && optPatent.CarbonMode == CarbonLabelMode.Methyl,
            "ParseOptions preset=patent sets bold B&W + 20% spacing + terminal methyls");
        var optPatentSkel = Functions.ParseOptions("preset=patent carbon=skeletal");
        Check(optPatentSkel.CarbonMode == CarbonLabelMode.Skeletal && optPatentSkel.RelativeThickness == 1.8,
            "ParseOptions preset=patent carbon=skeletal cleanly overrides carbon mode");
        var optNumeric = Functions.ParseOptions("weight=1.25 size=96 spacing=22 margin=12 label=stereo,abs");
        Check(optNumeric.RelativeThickness == 1.25 && optNumeric.BondLength == 96.0 && optNumeric.BondSpacingPercent == 22.0 &&
              optNumeric.MarginPx == 12 && optNumeric.StereoLabels && optNumeric.EnhancedStereo,
            "ParseOptions numeric weight=/size=/spacing=/margin= and label=stereo,abs");
        var optLabelReset = Functions.ParseOptions("label=num,stereo label=none label=h");
        Check(!optLabelReset.AtomNumbers && !optLabelReset.StereoLabels && optLabelReset.UnfoldHydrogens,
            "ParseOptions label=none clears earlier labels before applying subsequent labels");

        foreach (var rtStyle in new[]
        {
            "", "preset=acs", "preset=acs-color", "preset=wiley", "preset=patent", "preset=textbook", "preset=expanded", "preset=slide", "preset=dark", "preset=dark-mono",
            "preset=acs label=stereo", "preset=acs theme=color", "preset=acs-color label=stereo", "preset=patent carbon=skeletal",
            "preset=textbook theme=bw", "preset=textbook carbon=skeletal",
            "preset=expanded label=stereo", "preset=expanded theme=color", "preset=expanded label=none", "preset=expanded label=none,stereo",
            "preset=dark bg=#0f172a ink=#f1f5f9", "weight=1.25 size=96 spacing=22 margin=12 carbon=methyl label=stereo,num,h,abs rot=45 align=c1ccccc1"
        })
        {
            var parsed1 = RenderOptions.Parse(rtStyle);
            var minimal = parsed1.ToMinimalStyleString();
            var parsed2 = RenderOptions.Parse(minimal);
            Check(parsed1.ToKeyString() == parsed2.ToKeyString(),
                $"ToMinimalStyleString round-trip invariant failed for '{rtStyle}' -> '{minimal}'");
        }
        Check(RenderOptions.Parse("preset=default").ToMinimalStyleString() == "", "Default preset serializes to empty string");
        Check(RenderOptions.Parse("preset=acs").ToMinimalStyleString() == "preset=acs", "ACS preset serializes cleanly to 'preset=acs'");
        Check(RenderOptions.Parse("preset=acs-color").ToMinimalStyleString() == "preset=acs-color", "ACS Color preset serializes cleanly to 'preset=acs-color'");
        Check(RenderOptions.Parse("preset=textbook").ToMinimalStyleString() == "preset=textbook", "Textbook preset serializes cleanly to 'preset=textbook'");
        Check(RenderOptions.Parse("preset=expanded").ToMinimalStyleString() == "preset=expanded", "Expanded preset serializes cleanly to 'preset=expanded'");
        Check(RenderOptions.Parse("preset=expanded label=stereo").ToMinimalStyleString() == "preset=expanded label=stereo", "Expanded + stereo omits redundant h flag");
        Check(RenderOptions.Parse("preset=expanded label=none").ToMinimalStyleString() == "preset=expanded label=none", "Expanded with H disabled round-trips via label=none");

        // Verify preset=expanded draws expanded methane structure (distinct from text 'CH4') in pure monochrome
        var methaneDefaultPng = MoleculeRenderer.Render("C", RenderOptions.Default);
        var methaneExpandedPng = MoleculeRenderer.Render("C", RenderOptions.Parse("preset=expanded"));
        Check(methaneExpandedPng.Length > 100 && !methaneExpandedPng.SequenceEqual(methaneDefaultPng),
            "preset=expanded renders expanded methane (C with 4 explicit -H bonds) distinct from default CH4");
        using (var msExp = new MemoryStream(methaneExpandedPng))
        using (var bmpExp = new Bitmap(msExp))
        {
            for (int y = 0; y < bmpExp.Height; y++)
                for (int x = 0; x < bmpExp.Width; x++)
                {
                    var p = bmpExp.GetPixel(x, y);
                    Check(p.R == p.G && p.G == p.B, "preset=expanded must render pure grayscale B&W pixels");
                }
        }

        // Regression: black background with theme=dark, bracket-aware SMARTS highlight arg, and hashed ToKeyString
        var optBlackBg = Functions.ParseOptions("bg=black theme=dark");
        Check(optBlackBg.Background == "black" && optBlackBg.BaseColor == "white" && optBlackBg.Color == true,
            "ParseOptions bg=black theme=dark renders black background with white ink + heteroatoms");
        var optHlOr = Functions.ParseOptions("label=num", "[N,O]");
        Check(optHlOr.HighlightQuery == "[N,O]" && optHlOr.AtomNumbers == true,
            $"ParseOptions preserves comma inside SMARTS brackets: '{optHlOr.HighlightQuery}'");
        var optHlSemi = Functions.ParseOptions("label=num", "[#6;R]");
        Check(optHlSemi.HighlightQuery == "[#6;R]" && optHlSemi.AtomNumbers == true,
            $"ParseOptions preserves semicolon inside SMARTS brackets: '{optHlSemi.HighlightQuery}'");
        var optHlPlus = Functions.ParseOptions("theme=bw", "[N+](=O)[O-]");
        Check(optHlPlus.Color == false && optHlPlus.HighlightQuery == "[N+](=O)[O-]",
            $"ParseOptions preserves [N+](=O)[O-] in highlight arg: '{optHlPlus.HighlightQuery}'");
        var optHlSlash = Functions.ParseOptions("theme=bw", "C/C=C/C");
        Check(optHlSlash.Color == false && optHlSlash.HighlightQuery == "C/C=C/C",
            $"ParseOptions preserves C/C=C/C in highlight arg: '{optHlSlash.HighlightQuery}'");
        var hlLowerKey = Functions.ParseOptions(null, "c1ccccc1").ToKeyString();
        var hlUpperKey = Functions.ParseOptions(null, "C1CCCCC1").ToKeyString();
        var hlWildcardKey = Functions.ParseOptions(null, "c1ccccc1*").ToKeyString();
        Check(hlLowerKey != hlUpperKey, "ToKeyString differentiates case-sensitive SMARTS highlights");
        Check(!hlWildcardKey.Contains("*"), "ToKeyString hashes highlight query without Excel wildcard characters");

        // Exact 1-based @atom-index highlight selector parsing, formatting, validation & pinpoint isolation
        Check(RenderOptions.IsAtomIndexToken("@1-6") && !RenderOptions.IsAtomIndexToken("c1ccccc1"),
            "IsAtomIndexToken distinguishes @atom selectors from SMARTS");
        Check(RenderOptions.FormatAtomIndexSelector([0, 1, 4, 5, 6, 7, 8, 9, 13]) == "@1,2,5-10,14",
            "FormatAtomIndexSelector collapses 3+ runs into ranges and keeps pairs crisp");
        Check(RenderOptions.TryParseAtomIndexToken("@1,2,5-10,14", out var parsedAtomSet, out _) &&
              parsedAtomSet.OrderBy(i => i).SequenceEqual([0, 1, 4, 5, 6, 7, 8, 9, 13]),
            "TryParseAtomIndexToken round-trips formatted selector to exact 0-based indices");
        foreach (var badAtomHl in new[] { "@", "@0", "@-1", "@abc", "@5-2", "@1,", "@,1", "@1--3", "@1-2-3", "@1-5000" })
        {
            Check(!RenderOptions.TryParse("", badAtomHl, out _, out var badAtomErr) && !string.IsNullOrWhiteSpace(badAtomErr),
                $"Strict TryParse rejects invalid @atom highlight '{badAtomHl}'");
            Check(!Functions.TryParseOptions("SMILES2IMG", null, badAtomHl, out _, out var badAtomExcelErr) &&
                  Equals(badAtomExcelErr, ExcelError.ExcelErrorValue),
                $"TryParseOptions rejects invalid @atom highlight '{badAtomHl}' with #VALUE!");
        }

        // Biphenyl (two symmetric phenyl rings): SMARTS matches all 12 atoms, whereas @1-6 isolates ONLY ring 1 (6 atoms)
        const string biphenyl = "c1ccc(cc1)c2ccccc2";
        Check(MoleculeRenderer.TryRenderInteractivePreview(biphenyl, Functions.ParseOptions("bg=white theme=bw", "c1ccccc1"), out var biphSmartsPng, out var biphSmartsMap, out _) &&
              biphSmartsMap != null && biphSmartsMap!.HighlightedAtoms.Count == 12,
            $"SMARTS c1ccccc1 highlights all 12 atoms of biphenyl (got {biphSmartsMap?.HighlightedAtoms.Count})");
        Check(MoleculeRenderer.TryRenderInteractivePreview(biphenyl, Functions.ParseOptions("bg=white theme=bw", "@1-6"), out var biphExact1Png, out var biphExact1Map, out _) &&
              biphExact1Map != null && biphExact1Map!.HighlightedAtoms.OrderBy(i => i).SequenceEqual([0, 1, 2, 3, 4, 5]),
            "Exact @1-6 highlights ONLY ring 1 (6 atoms) of symmetric biphenyl without touching ring 2");
        Check(MoleculeRenderer.TryRenderInteractivePreview(biphenyl, Functions.ParseOptions("bg=white theme=bw", "@7-12"), out var biphExact2Png, out var biphExact2Map, out _) &&
              biphExact2Map != null && biphExact2Map!.HighlightedAtoms.OrderBy(i => i).SequenceEqual([6, 7, 8, 9, 10, 11]),
            "Exact @7-12 highlights ONLY ring 2 (6 atoms) of symmetric biphenyl");
        Check(biphExact1Png != null && biphExact2Png != null && biphSmartsPng != null &&
              !biphExact1Png!.SequenceEqual(biphExact2Png!) && !biphExact1Png.SequenceEqual(biphSmartsPng!),
            "Pinpoint @1-6, @7-12, and SMARTS c1ccccc1 produce distinct biphenyl PNG renders");

        // Mixed SMARTS + @atom union, stereo+H index invariance, out-of-range graceful handling, and reaction @indices
        Check(MoleculeRenderer.TryRenderInteractivePreview("CC(C)Cc1ccc(cc1)[C@H](C)C(=O)O", Functions.ParseOptions("label=stereo,h", "@5-10"), out _, out var ibuExactStereoMap, out _) &&
              ibuExactStereoMap != null && ibuExactStereoMap!.HighlightedAtoms.OrderBy(i => i).SequenceEqual([4, 5, 6, 7, 8, 9]),
            "Exact @5-10 preserves heavy-atom indices cleanly under label=stereo,h");
        Check(MoleculeRenderer.TryRenderInteractivePreview("CC(C)Cc1ccc(cc1)[C@H](C)C(=O)O", Functions.ParseOptions("", "c1ccccc1 @14,15"), out _, out var ibuMixedMap, out _) &&
              ibuMixedMap != null && ibuMixedMap!.HighlightedAtoms.OrderBy(i => i).SequenceEqual([4, 5, 6, 7, 8, 9, 13, 14]),
            "Mixed SMARTS + @atom highlight computes exact union of matched atoms");
        var ccoBasePng = MoleculeRenderer.Render("CCO", Functions.ParseOptions("bg=white theme=bw"));
        var ccoOutOfRangePng = MoleculeRenderer.Render("CCO", Functions.ParseOptions("bg=white theme=bw", "@99"));
        Check(ccoBasePng.SequenceEqual(ccoOutOfRangePng), "Out-of-range @99 gracefully renders cleanly with no highlight");
        var rxnExactPng = MoleculeRenderer.Render("CC(=O)O.OCC>>CC(=O)OCC.O", Functions.ParseOptions("bg=white theme=bw", "@1-4"));
        Check(rxnExactPng.Length > 100, "Reaction SMILES renders cleanly with @1-4 exact atom highlight");

        var optUltimateSpace = Functions.ParseOptions("bg=white theme=bw carbon=all label=num,stereo,h rot=90");
        Check(optUltimateSpace.Color == false && optUltimateSpace.AtomNumbers == true &&
              optUltimateSpace.StereoLabels == true && optUltimateSpace.UnfoldHydrogens == true &&
              optUltimateSpace.AllCarbons == true && optUltimateSpace.Background == "white" &&
              optUltimateSpace.Transform == "rot90", "ParseOptions ultimate full-option (v2.1 key=value)");

        // Strict validation: bare flags, legacy syntax, removed label=all-c, non-string Excel types must fail cleanly -> #VALUE!
        foreach (var badStyle in new[] { "bw", "white", "num", "rot90", "hl:c1ccccc1", "theme=bw,label=num", "theme=bw|label=num", "bg=FFFF00", "bg=light", "ink=trans", "thickness=2", "dpi=300", "flip=x", "label=num,", "label=all-c", "preset=unknown", "carbon=auto", "spacing=5", "margin=99", "weight=4.0", "size=10" })
        {
            Check(!RenderOptions.TryParse(badStyle, null, out _, out var err) && !string.IsNullOrWhiteSpace(err),
                $"Strict TryParse rejects invalid/legacy style '{badStyle}'");
        }
        Check(!Functions.TryParseOptions("SMILES2IMG", false, null, out _, out var boolErr) && Equals(boolErr, ExcelError.ExcelErrorValue),
            "TryParseOptions rejects legacy boolean style with #VALUE!");
        Check(!Functions.TryParseOptions("SMILES2IMG", 0.0, null, out _, out var numErr) && Equals(numErr, ExcelError.ExcelErrorValue),
            "TryParseOptions rejects legacy numeric style with #VALUE!");
        Check(!Functions.TryParseOptions("SMILES2IMG", null, 123.0, out _, out var hlNumErr) && Equals(hlNumErr, ExcelError.ExcelErrorValue),
            "TryParseOptions rejects non-string highlight with #VALUE!");
        Check(!Functions.TryParseOptions("SMILES2IMG", ExcelError.ExcelErrorDiv0, null, out _, out var propErr) && Equals(propErr, ExcelError.ExcelErrorDiv0),
            "TryParseOptions propagates ExcelError from style");

        var bwPng = MoleculeRenderer.Render("CCO", color: false);
        using (var bwStream = new MemoryStream(bwPng))
        using (var bwBitmap = new Bitmap(bwStream))
        {
            var hasInk = false;
            for (var y = 0; y < bwBitmap.Height; y++)
                for (var x = 0; x < bwBitmap.Width; x++)
                {
                    var c = bwBitmap.GetPixel(x, y);
                    Check(c.R == c.G && c.G == c.B, "B/W image must only contain grayscale pixels");
                    if (c.R < 220) hasInk = true;
                }
            Check(hasInk, "B/W image must contain visible ink");
        }

        var numPng = MoleculeRenderer.Render("CCO", Functions.ParseOptions("label=num"));
        Check(numPng.Length > 100, "Render with atom numbers");
        var stereoPng = MoleculeRenderer.Render("C[C@H](O)C(=O)O", Functions.ParseOptions("label=stereo"));
        Check(stereoPng.Length > 100, "Render with stereo labels");
        var hPng = MoleculeRenderer.Render("CCO", Functions.ParseOptions("label=h"));
        Check(hPng.Length > 100, "Render with unfolded hydrogens");
        var carbPng = MoleculeRenderer.Render("c1ccccc1", Functions.ParseOptions("carbon=all"));
        Check(carbPng.Length > 100, "Render with explicit carbons");
        var comboPng = MoleculeRenderer.Render("C[C@H](O)C(=O)O", Functions.ParseOptions("theme=bw label=num,stereo"));
        Check(comboPng.Length > 100, "Render with composite theme=bw label=num,stereo");
        var stereoHlRotPng = MoleculeRenderer.Render("CC(C)Cc1ccc(cc1)[C@H](C)/C=C/C(=O)O", Functions.ParseOptions("preset=acs label=stereo rot=90", "c1ccccc1"));
        var plainAcsRotPng = MoleculeRenderer.Render("CC(C)Cc1ccc(cc1)[C@H](C)/C=C/C(=O)O", Functions.ParseOptions("preset=acs rot=90"));
        Check(stereoHlRotPng.Length > 100 && !stereoHlRotPng.SequenceEqual(plainAcsRotPng),
            "Combined preset=acs + label=stereo (R/S + E/Z) + rot=90 + [highlight] renders distinctly");
        var ccoAutoPng = MoleculeRenderer.Render("CCO", RenderOptions.Default);
        var ccoForceSkelPng = MoleculeRenderer.Render("CCO", Functions.ParseOptions("carbon=skeletal"));
        Check(!ccoAutoPng.SequenceEqual(ccoForceSkelPng), "Small molecule CCO keeps auto terminal-CH3 unless carbon=skeletal is explicitly forced");
        var ultimatePng = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", optUltimateSpace);
        Check(ultimatePng.Length > 100, "Render with ultimate full-option");

        // Dark pastel CPK regression: Caffeine with carbon=methyl on #0F172A must have bright white CH3 & pastel N/O, NEVER pitch-black carbon labels!
        var darkOptions = Functions.ParseOptions("preset=dark bg=#0f172a carbon=methyl label=stereo");
        var darkPng = MoleculeRenderer.Render("CN1C=NC2=C1C(=O)N(C(=O)N2C)C", darkOptions);
        using (var darkStream = new MemoryStream(darkPng))
        using (var darkBmp = new Bitmap(darkStream))
        {
            var bgPixel = darkBmp.GetPixel(0, 0);
            Check(bgPixel.R == 0x0f && bgPixel.G == 0x17 && bgPixel.B == 0x2a, "Dark background color match (#0F172A)");
            var hasWhiteInk = false;
            var hasPastelBlue = false;
            var hasPitchBlack = false;
            for (var y = 0; y < darkBmp.Height; y++)
                for (var x = 0; x < darkBmp.Width; x++)
                {
                    var p = darkBmp.GetPixel(x, y);
                    if (p.R > 230 && p.G > 230 && p.B > 230) hasWhiteInk = true;
                    if (p.B > 200 && p.G > 130 && p.R < 150) hasPastelBlue = true;
                    if (p.R < 8 && p.G < 8 && p.B < 8) hasPitchBlack = true;
                }
            Check(hasWhiteInk, "Dark pastel mode image must contain pure white carbon/CH3 ink");
            Check(hasPastelBlue, "Dark pastel mode image must contain high-contrast sky-blue N heteroatoms");
            Check(!hasPitchBlack, "Dark pastel mode must NEVER draw pitch-black CH3 carbon text on dark backgrounds");
        }

        var aflatoxinPng = MoleculeRenderer.Render("O1C=C[C@H]([C@H]1O2)c3c2cc(OC)c4c3OC(=O)C5=C4CCC(=O)5");
        Check(aflatoxinPng.Length > 100, "Aflatoxin native Indigo render");
        var micPng = MoleculeRenderer.Render("CN=C=O");
        Check(micPng.Length > 100, "MIC small molecule render");
        var nicRotPng = MoleculeRenderer.Render("CN1CCC[C@H]1c2cccnc2", color: true, transform: "rot90");
        Check(nicRotPng.Length > 100, "Nicotine rot90 transform render");
        var artemisininPng = MoleculeRenderer.Render("C[C@@H]1CC[C@H]2[C@@H](C)C(=O)O[C@@H]3O[C@@]4(C)CC[C@@H]1[C@]23OO4");
        Check(artemisininPng.Length > 100, "Artemisinin render");

        using (var ms = new MemoryStream(MoleculeRenderer.Render("CCO")))
        using (var bmp = new Bitmap(ms))
            Check(bmp.GetPixel(0, 0).A == 0, "Default background corner pixel must have alpha 0 (transparent)");

        using (var ms = new MemoryStream(MoleculeRenderer.Render("CCO", background: "yellow")))
        using (var bmp = new Bitmap(ms))
        {
            var corner = bmp.GetPixel(0, 0);
            Check(corner.R > 240 && corner.G > 240 && corner.B < 20 && corner.A == 255, "CSS color 'yellow' corner pixel");
        }

        using (var ms = new MemoryStream(MoleculeRenderer.Render("CCO", background: "white")))
        using (var bmp = new Bitmap(ms))
        {
            var corner = bmp.GetPixel(0, 0);
            Check(corner.R == 255 && corner.G == 255 && corner.B == 255 && corner.A == 255, "Explicit white background corner pixel");
        }

        // Regression: rigid planar rotations preserve exact stereochemistry (R/S), and mirror reflection is ignored
        NativeIndigo.EnsureInitialized();
        using (var indigo = new Indigo())
        {
            foreach (var rot in new[] { "rot90", "rot180", "rot270" })
            {
                using var alaMol = indigo.loadMolecule("C[C@H](N)C(=O)O");
                alaMol.dearomatize();
                alaMol.layout();
                MoleculeRenderer.ApplyTransform(alaMol, rot);
                var rotatedMolfile = alaMol.molfile();
                using var reloaded = indigo.loadMolecule(rotatedMolfile);
                Check(reloaded.canonicalSmiles() == "C[C@H](N)C(O)=O",
                    $"Transform '{rot}' preserves L-Alanine (S) configuration, got: {reloaded.canonicalSmiles()}");
            }
        }
        var rotAlaPng = MoleculeRenderer.Render("C[C@H](N)C(=O)O", transform: "rot90");
        Check(rotAlaPng.Length > 100, "Render rotated chiral L-Alanine produces valid PNG");

        // Regression: pure Indigo rendering never mutates isocyanide, 13C-methyl, or deuterated ring junctions
        Check(MoleculeRenderer.RenderSvg("[13CH3]Oc1ccccc1") != MoleculeRenderer.RenderSvg("COc1ccccc1"),
            "Pure Indigo SVG preserves [13CH3] isotope label cleanly");
        Check(MoleculeRenderer.RenderSvg("c1ccccc1[N+]#[C-]") != MoleculeRenderer.RenderSvg("Cc1ccccc1"),
            "Pure Indigo SVG preserves isocyanide [N+]#[C-] cleanly");

        const string aflaNormal = "O1C=C[C@H]([C@H]1O2)c3c2cc(OC)c4c3OC(=O)C5=C4CCC(=O)5";
        const string aflaDeut = "O1C=C[C@H]([C@H]1O2)c3c2cc(OC([2H])([2H])[2H])c4c3OC(=O)C5=C4CCC(=O)5";
        Check(MoleculeRenderer.RenderSvg(aflaDeut) != MoleculeRenderer.RenderSvg(aflaNormal),
            "Pure Indigo SVG preserves deuterium [2H] atoms on ring-junction chiral aflatoxin");

        // Regression: SMILES: prefix and R-group structures accepted by MoleculeRenderer.Render
        Check(MoleculeRenderer.Render("SMILES:CCO").Length > 100, "MoleculeRenderer.Render accepts SMILES: prefix");
        Check(MoleculeRenderer.Render("*c1ccccc1").Length > 100, "MoleculeRenderer.Render renders R-group structure *c1ccccc1");

        File.WriteAllBytes(SamplePath("1_nicotine_default.png"), MoleculeRenderer.Render("CN1CCC[C@H]1c2cccnc2"));
        File.WriteAllBytes(SamplePath("1_nicotine_rot90.png"), nicRotPng);
        File.WriteAllBytes(SamplePath("2_oenanthotoxin.png"), MoleculeRenderer.Render("CCC[C@@H](O)CC/C=C\\C=C/C#CC#C/C=C/CO"));
        File.WriteAllBytes(SamplePath("3_pyrethrin.png"), MoleculeRenderer.Render("CC1=C(C(=O)C[C@@H]1OC(=O)[C@@H]2[C@H](C2(C)C)/C=C(\\C)/C(=O)OC)C/C=C\\C=C"));
        File.WriteAllBytes(SamplePath("4_aflatoxin.png"), aflatoxinPng);
        File.WriteAllBytes(SamplePath("5_glucose.png"), MoleculeRenderer.Render("OC[C@@H](O1)[C@@H](O)[C@H](O)[C@@H](O)[C@H](O)1"));
        File.WriteAllBytes(SamplePath("6_bergenin.png"), MoleculeRenderer.Render("OC[C@@H](O1)[C@@H](O)[C@H](O)[C@@H]2[C@H]1c3c(O)c(OC)c(O)cc3C(=O)O2"));
        File.WriteAllBytes(SamplePath("7_pheromone.png"), MoleculeRenderer.Render("CC(=O)OCCC(/C)=C\\C[C@H](C(=C)C)CCC=C"));
        File.WriteAllBytes(SamplePath("8_chalcogran.png"), MoleculeRenderer.Render("CC[C@H](O1)CC[C@@]12CCCO2"));
        File.WriteAllBytes(SamplePath("9_thujone.png"), MoleculeRenderer.Render("CC(C)[C@@]12C[C@@H]1[C@@H](C)C(=O)C2"));
        File.WriteAllBytes(SamplePath("10_thiamine_default.png"), MoleculeRenderer.Render("OCCSc1c(C)[n+](cs1)Cc2cnc(C)nc2N"));
        File.WriteAllBytes(SamplePath("10_thiamine_rot180.png"), MoleculeRenderer.Render("OCCSc1c(C)[n+](cs1)Cc2cnc(C)nc2N", color: true, transform: "rot180"));
        File.WriteAllBytes(SamplePath("mic.png"), micPng);
        File.WriteAllBytes(SamplePath("methanol.png"), MoleculeRenderer.Render("CO"));
        File.WriteAllBytes(SamplePath("sample_bw_num.png"), comboPng);
        File.WriteAllBytes(SamplePath("sample_stereo.png"), stereoPng);
        File.WriteAllBytes(SamplePath("sample_unfold_h.png"), hPng);
        File.WriteAllBytes(SamplePath("sample_dark_mode.png"), darkPng);

        PassSuite("Unit: ParseOptions, Domain Styles (B/W, Dark, Atom#, Stereo, Unfold-H, Substructure Highlight) & Sample Gallery");
    }

    private static void RunKetAndInchiRenderingTests()
    {
        Check(MoleculeRenderer.IsKet(SampleKet), "MoleculeRenderer.IsKet identifies KET JSON");
        Check(MoleculeRenderer.IsKet("KET:" + SampleKet), "MoleculeRenderer.IsKet identifies KET: prefix");
        Check(!MoleculeRenderer.IsKet("CCO"), "MoleculeRenderer.IsKet rejects SMILES");
        Check(MoleculeRenderer.CleanKet("KET:" + SampleKet) == SampleKet, "MoleculeRenderer.CleanKet strips prefix");

        var ketPng = MoleculeRenderer.RenderKet(SampleKet);
        Check(ketPng != null && ketPng.Length > 100, "MoleculeRenderer renders KET data directly");
        Check(ketPng!.Take(8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }), "KET PNG signature");

        var ketOptPng = MoleculeRenderer.RenderKet(SampleKet, new RenderOptions { Background = "white", Transform = "rot90" });
        Check(ketOptPng != null && ketOptPng.Length > 100, "MoleculeRenderer renders KET with options");

        // Regression: KET rendering honors num, stereo, h, and all-c style options
        using (var indigo = new Indigo())
        {
            using var ala = indigo.loadMolecule("C[C@H](N)C(=O)O");
            ala.layout();
            var realKet = ala.json();
            var ketDefaultPng = MoleculeRenderer.RenderKet(realKet, RenderOptions.Default)!;
            foreach (var styleToken in new[] { "label=num", "label=stereo", "label=h", "carbon=all", "preset=acs", "preset=acs-color", "preset=textbook", "preset=expanded", "preset=dark" })
            {
                var styledPng = MoleculeRenderer.RenderKet(realKet, Functions.ParseOptions(styleToken));
                Check(styledPng != null && styledPng.Length > 100 && !ketDefaultPng.SequenceEqual(styledPng),
                    $"RenderKet honors '{styleToken}' style option");
            }
        }

        var ethanolInchi = MoleculeRenderer.TryConvertToInchi("CCO")!;
        Check(MoleculeRenderer.IsInchi(ethanolInchi), "IsInchi identifies InChI string");
        Check(MoleculeRenderer.IsInchi("1S/C2H6O/c1-2-3/h3H,2H2,1H3"), "IsInchi identifies prefix-less InChI");
        Check(MoleculeRenderer.NormalizeInchi("1S/C2H6O/c1-2-3/h3H,2H2,1H3") == ethanolInchi, "NormalizeInchi prepends InChI=");

        var inchiPng = MoleculeRenderer.Render(ethanolInchi);
        Check(inchiPng != null && inchiPng.Length > 200, "MoleculeRenderer.Render renders InChI to PNG");
        var inchiNoPrefixPng = MoleculeRenderer.Render("1S/C2H6O/c1-2-3/h3H,2H2,1H3");
        Check(inchiNoPrefixPng != null && inchiNoPrefixPng.Length > 200, "MoleculeRenderer.Render renders prefix-less InChI to PNG");

        Check(MoleculeRenderer.TryRenderStructure("c1ccccc1", null, out var quickSmilesPng, out _, out var quickSmiles)
              && quickSmilesPng != null && quickSmilesPng.Length > 100 && !string.IsNullOrEmpty(quickSmiles),
              "TryRenderStructure renders SMILES");
        Check(MoleculeRenderer.TryRenderStructure(SampleKet, null, out var quickKetPng, out var quickKetOut, out _)
              && quickKetPng != null && quickKetPng.Length > 100 && quickKetOut == SampleKet,
              "TryRenderStructure renders KET");

        PassSuite("Unit: Native KET & InChI 2D Rendering & TryRenderStructure");
    }

    private static void RunStructureMetadataAndMolstarSessionTests()
    {
        var formattedAlt = StructureMetadata.FormatAlternativeText(SampleKet, "CO");
        var formattedTitle = StructureMetadata.FormatTitle("CO");
        Check(StructureMetadata.ExtractStructure(formattedAlt, formattedTitle) == SampleKet, "StructureMetadata extracts KET from AltText");
        Check(StructureMetadata.ExtractSmiles(formattedTitle, formattedAlt) == "CO", "StructureMetadata extracts SMILES from Title");
        Check(StructureMetadata.ExtractStructure($"KET:{SampleKet}\nSMILES:CO") == SampleKet, "StructureMetadata strips trailing SMILES tag from KET");

        var png = MoleculeRenderer.Render("c1ccccc1");
        var fitBounds = ImageBoundsHelper.FitReplacementBounds(100f, 100f, 200f, 200f, png);
        Check(fitBounds.Width > 0 && fitBounds.Height > 0, "StructureMetadata FitReplacementBounds computes valid geometry");

        var prettyKet = "{\n  \"root\": {\n    \"nodes\": [\n      {\"type\": \"atom\"}\n    ]\n  }\n}";
        var compact = StructureMetadata.CompactKet(prettyKet);
        Check(!compact.Contains("\n") && !compact.Contains("  ") && compact.Contains("\"root\""), "CompactKet minifies JSON without newlines");
        Check(StructureMetadata.CompactKet(null) == "", "CompactKet handles null");

        Check(MoleculeRenderer.TryConvertToSmiles(SampleKet) == "CO", "TryConvertToSmiles converts methanol KET to CO");
        Check(StructureMetadata.ExtractSmiles($"KET:{SampleKet}") == "CO", "ExtractSmiles converts KET without SMILES tag to CO");

        var convertedKetFromSmiles = MoleculeRenderer.TryConvertToKet("CCO");
        Check(!string.IsNullOrEmpty(convertedKetFromSmiles) && convertedKetFromSmiles!.Contains("\"root\""), "TryConvertToKet converts CCO SMILES to valid KET JSON");
        var convertedKetFromKet = MoleculeRenderer.TryConvertToKet(SampleKet);
        Check(!string.IsNullOrEmpty(convertedKetFromKet) && convertedKetFromKet!.Contains("\"root\""), "TryConvertToKet processes SampleKet properly");

        var metaIn = new MolstarMetadata
        {
            Id = "test-session-123",
            Pdb = "1CRN",
            Mode = "3dmodel",
            Embed = true,
            Background = "transparent"
        };
        var altText = MolstarSessionManager.FormatAltText(metaIn);
        Check(StructureMetadata.IsMolstar(altText), "StructureMetadata.IsMolstar identifies Molstar AltText");
        var metaOut = MolstarSessionManager.ParseAltText(altText);
        Check(metaOut != null && metaOut.Id == "test-session-123" && metaOut.Pdb == "1CRN" && metaOut.Mode == "3dmodel" && metaOut.Embed && metaOut.Background == "transparent",
            "MolstarSessionManager AltText round-trip");

        var sampleSessionJson = "{\"version\":\"5.13.1\",\"snapshot\":{\"camera\":[1.0,2.0,3.0],\"name\":\"crambin\"}}";
        var compressed = MolstarSessionManager.CompressGzip(sampleSessionJson);
        Check(compressed.Length > 0 && compressed.Length < sampleSessionJson.Length + 50, "CompressGzip compresses JSON");
        Check(MolstarSessionManager.DecompressGzip(compressed) == sampleSessionJson, "DecompressGzip restores exact session JSON");

        var escapedSmiles = "CC(=O)Oc1ccccc1C(=O)O".Replace("\"", "\"\"");
        Check($"=SMILES2IMG(\"{escapedSmiles}\")" == "=SMILES2IMG(\"CC(=O)Oc1ccccc1C(=O)O\")", "SMILES in-cell formula generation");

        // CDXML export, parsing, rendering & PasteStructure round-trip (molecule + reaction)
        var aspirinCdxml = MoleculeRenderer.TryConvertToCdxml("CC(=O)Oc1ccccc1C(=O)O");
        Check(!string.IsNullOrWhiteSpace(aspirinCdxml) && MoleculeRenderer.IsCdxml(aspirinCdxml),
            "TryConvertToCdxml generates valid ChemDraw CDXML for Aspirin");
        Check(MoleculeRenderer.TryConvertCdxmlToKetAndSmiles(aspirinCdxml, out var cdxmlKet, out var cdxmlSmiles) &&
              !string.IsNullOrWhiteSpace(cdxmlKet) &&
              MoleculeRenderer.TryConvertToInchiKey(cdxmlSmiles) == "BSYNRYMUTXBXSQ-UHFFFAOYSA-N",
            "TryConvertCdxmlToKetAndSmiles preserves Aspirin connectivity and KET geometry");
        Check(MoleculeRenderer.TryRenderStructure(aspirinCdxml, RenderOptions.Default, out var cdxmlPng, out var cdxmlOutKet, out var cdxmlOutSmiles) &&
              cdxmlPng != null && cdxmlPng.Length > 200 && !string.IsNullOrWhiteSpace(cdxmlOutKet) && !string.IsNullOrWhiteSpace(cdxmlOutSmiles),
            "TryRenderStructure renders CDXML to PNG with KET and SMILES");
        Check(PasteStructureWorkflow.TryResolveInput(aspirinCdxml, RenderOptions.Default, out var cdxmlPasteRes, resolvePubChem: false) &&
              cdxmlPasteRes != null && cdxmlPasteRes.SourceKind == PasteStructureSourceKind.ExplicitStructure &&
              !cdxmlPasteRes.RequiresConfirmation && !string.IsNullOrWhiteSpace(cdxmlPasteRes.Smiles),
            "TryResolvePasteStructureInput accepts CDXML without confirmation");

        var rxnCdxml = MoleculeRenderer.TryConvertToCdxml("CC(=O)O.OCC>>CC(=O)OCC.O");
        Check(!string.IsNullOrWhiteSpace(rxnCdxml) && MoleculeRenderer.IsCdxml(rxnCdxml),
            "TryConvertToCdxml generates valid ChemDraw CDXML for reaction SMILES");
        Check(MoleculeRenderer.TryConvertCdxmlToKetAndSmiles(rxnCdxml, out var rxnCdxmlKet, out var rxnCdxmlSmiles) &&
              !string.IsNullOrWhiteSpace(rxnCdxmlKet) && !string.IsNullOrWhiteSpace(rxnCdxmlSmiles) && rxnCdxmlSmiles!.Contains(">>"),
            "TryConvertCdxmlToKetAndSmiles round-trips reaction CDXML");

        // Strict Excel Ketcher canvas validation (blocks non-SMILES canvas objects & invalid SMILES)
        Check(MoleculeRenderer.TryValidateExcelFormulaStructure("CCO", MoleculeRenderer.TryConvertToKet("CCO"), out var valSmi, out _) && valSmi == "CCO",
            "Excel canvas validator accepts standard molecule SMILES");
        Check(MoleculeRenderer.TryValidateExcelFormulaStructure("CC(=O)O.OCC>>CC(=O)OCC.O", MoleculeRenderer.TryConvertToKet("CC(=O)O.OCC>>CC(=O)OCC.O"), out var valRxn, out _) && valRxn == "CC(=O)O.OCC>>CC(=O)OCC.O",
            "Excel canvas validator accepts simple single-arrow reaction SMILES");

        const string ketWithText = "{\"root\":{\"nodes\":[{\"$ref\":\"mol0\"},{\"$ref\":\"text0\"}]},\"mol0\":{\"type\":\"molecule\",\"atoms\":[{\"label\":\"C\",\"location\":[0,0,0]}],\"bonds\":[]},\"text0\":{\"type\":\"text\",\"content\":\"Pd/C, 80 C\"}}";
        Check(MoleculeRenderer.HasNonSmilesKetFeatures(ketWithText, out var textReason) && textReason!.Contains("text"),
            "HasNonSmilesKetFeatures detects canvas text / reaction condition annotation");
        Check(!MoleculeRenderer.TryValidateExcelFormulaStructure("C", ketWithText, out _, out var textWarn) && !string.IsNullOrWhiteSpace(textWarn),
            "Excel canvas validator blocks KET containing text annotations even when SMILES is non-empty");

        const string ketWithTwoArrows = "{\"root\":{\"nodes\":[{\"type\":\"arrow\",\"data\":{\"mode\":\"open-angle\"}},{\"type\":\"arrow\",\"data\":{\"mode\":\"open-angle\"}}]}}";
        Check(MoleculeRenderer.HasNonSmilesKetFeatures(ketWithTwoArrows, out var arrowReason) && arrowReason!.Contains("multi-step"),
            "HasNonSmilesKetFeatures detects multi-step reaction arrows");
        Check(!MoleculeRenderer.TryValidateExcelFormulaStructure("C>>CC", ketWithTwoArrows, out _, out _),
            "Excel canvas validator blocks multi-step reaction arrows");

        const string ketWithShape = "{\"root\":{\"nodes\":[{\"type\":\"simpleObject\",\"mode\":\"rectangle\"}]}}";
        Check(MoleculeRenderer.HasNonSmilesKetFeatures(ketWithShape, out _),
            "HasNonSmilesKetFeatures detects drawn shapes");

        const string ketWithRetroArrow = "{\"root\":{\"nodes\":[{\"type\":\"arrow\",\"data\":{\"mode\":\"retrosynthetic\"}}]}}";
        Check(MoleculeRenderer.HasNonSmilesKetFeatures(ketWithRetroArrow, out _),
            "HasNonSmilesKetFeatures detects non-standard retrosynthetic arrow");

        const string ketWithPolymer = "{\"root\":{\"nodes\":[{\"$ref\":\"mol0\"}]},\"mol0\":{\"type\":\"molecule\",\"atoms\":[{\"label\":\"C\",\"location\":[0,0,0]}],\"bonds\":[],\"sgroups\":[{\"type\":\"SRU\",\"atoms\":[0]}]}}";
        Check(MoleculeRenderer.HasNonSmilesKetFeatures(ketWithPolymer, out _),
            "HasNonSmilesKetFeatures detects polymer SRU bracket S-group");

        Check(!MoleculeRenderer.TryValidateExcelFormulaStructure("", SampleKet, out _, out _),
            "Excel canvas validator blocks empty SMILES");

        // Freeform 2D Picture (KET) renderable-content detection, fallback prompt & bounds helpers
        const string emptyKetcherKet = "{\"root\":{\"nodes\":[]}}";
        Check(!MoleculeRenderer.HasRenderableKetContent(null), "HasRenderableKetContent rejects null");
        Check(!MoleculeRenderer.HasRenderableKetContent(""), "HasRenderableKetContent rejects empty string");
        Check(!MoleculeRenderer.HasRenderableKetContent(emptyKetcherKet), "HasRenderableKetContent rejects empty Ketcher canvas JSON");
        Check(MoleculeRenderer.HasRenderableKetContent(SampleKet), "HasRenderableKetContent accepts molecule KET");
        Check(MoleculeRenderer.HasRenderableKetContent(ketWithText), "HasRenderableKetContent accepts KET with text annotations");
        Check(MoleculeRenderer.HasRenderableKetContent(ketWithTwoArrows), "HasRenderableKetContent accepts KET with multi-step arrows");

        var fallbackExisting = ExcelStructureManager.BuildFloatingFallbackPrompt(textWarn, hasExistingFormula: true);
        Check(fallbackExisting.Contains("Freeform 2D Picture (KET)") &&
              fallbackExisting.Contains("existing cell formula will remain unchanged") &&
              fallbackExisting.Contains("Return to Ketcher"),
            "BuildFloatingFallbackPrompt preserves existing cell formula notice for Ketcher fallback");
        var fallbackPaste = ExcelStructureManager.BuildFloatingFallbackPrompt(textWarn, hasExistingFormula: false, fromPaste: true);
        Check(fallbackPaste.Contains("Freeform 2D Picture (KET)") &&
              fallbackPaste.Contains("active cell will remain unchanged") &&
              fallbackPaste.Contains("Cancel paste"),
            "BuildFloatingFallbackPrompt adapts No-action wording for Paste Structure fallback");

        var samplePng = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Default);
        var (fW, fH) = ExcelStructureManager.ComputeFloating2DSize(samplePng!);
        Check(fW >= 140f && fW <= 460.1f && fH > 0f && fH <= 340.1f,
            $"ComputeFloating2DSize bounds Aspirin PNG cleanly (got {fW:F1}x{fH:F1})");
        var (emptyW, emptyH) = ExcelStructureManager.ComputeFloating2DSize(Array.Empty<byte>());
        Check(emptyW == 240f && emptyH == 160f,
            $"ComputeFloating2DSize falls back to 240x160 on empty PNG (got {emptyW:F1}x{emptyH:F1})");

        Check(KetcherResultHelper.MergeResultBackgroundIntoStyle(null, null, "transparent") == null,
            "MergeResultBackgroundIntoStyle keeps null style on default transparent background");
        Check(KetcherResultHelper.MergeResultBackgroundIntoStyle(null, null, "white") == "bg=white",
            "MergeResultBackgroundIntoStyle records bg=white when toggling transparent -> white in Ketcher");
        Check(KetcherResultHelper.MergeResultBackgroundIntoStyle("theme=bw", null, "white") == "theme=bw bg=white",
            "MergeResultBackgroundIntoStyle merges bg=white cleanly with existing theme=bw style");

        Check(KetcherResultHelper.ExtractPreloadForKetcher("CCO") == "CCO", "ExtractPreloadForKetcher preloads valid SMILES");
        Check(KetcherResultHelper.ExtractPreloadForKetcher("Aspirin") == "CC(=O)Oc1ccccc1C(=O)O", "ExtractPreloadForKetcher preloads built-in offline name");
        Check(KetcherResultHelper.ExtractPreloadForKetcher(SampleKet) == SampleKet, "ExtractPreloadForKetcher preloads KET JSON");

        // Phase 2: In-cell parity — SMILES -> KET produces Kekule (no aromatic type=4 bonds) horizontal layout,
        // and KetcherForm.BuildCanvasOptions syncs ChemDraw defaults + existing style presets cleanly.
        var aspirinKet = MoleculeRenderer.TryConvertToKet("CC(=O)Oc1ccccc1C(=O)O");
        Check(!string.IsNullOrEmpty(aspirinKet) &&
              aspirinKet!.Contains("\"root\"") &&
              aspirinKet.Contains("\"type\":2") &&
              !aspirinKet.Contains("\"type\":4"),
            "TryConvertToKet dearomatizes aromatic SMILES to Kekule alternating double bonds matching in-cell rendering");
        var preparedFromSmiles = KetcherResultHelper.PrepareInitialStructureForCanvas("CC(=O)Oc1ccccc1C(=O)O");
        Check(MoleculeRenderer.IsKet(preparedFromSmiles) && !preparedFromSmiles.Contains("\"type\":4"),
            "PrepareInitialStructureForCanvas converts SMILES preload into dearomatized Indigo horizontal KET");
        Check(KetcherResultHelper.PrepareInitialStructureForCanvas(SampleKet) == SampleKet,
            "PrepareInitialStructureForCanvas preserves existing KET geometry verbatim");

        var defaultCanvasOpts = KetcherForm.BuildCanvasOptions(null, out var defaultWhiteBg);
        Check((bool)defaultCanvasOpts["atomColoring"] &&
              (bool)defaultCanvasOpts["dearomatize-on-load"] &&
              !(bool)defaultCanvasOpts["aromaticCircle"] &&
              !(bool)defaultCanvasOpts["showStereoFlags"] &&
              !(bool)defaultCanvasOpts["carbonExplicitly"] &&
              (string)defaultCanvasOpts["showHydrogenLabels"] == "Hetero" &&
              Convert.ToInt32(defaultCanvasOpts["bondSpacing"]) == 18 &&
              Math.Abs(Convert.ToDouble(defaultCanvasOpts["bondThickness"]) - 1.5) < 1e-6 &&
              !defaultWhiteBg,
            "BuildCanvasOptions default matches ChemDraw proportions + Standard Color + Kekule + Hetero H");

        var acsCanvasOpts = KetcherForm.BuildCanvasOptions("preset=acs", out var acsWhiteBg);
        Check(!(bool)acsCanvasOpts["atomColoring"] &&
              Math.Abs(Convert.ToDouble(acsCanvasOpts["bondThickness"]) - 1.2) < 1e-6 &&
              Convert.ToInt32(acsCanvasOpts["bondSpacing"]) == 18 &&
              !acsWhiteBg,
            "BuildCanvasOptions syncs preset=acs to monochrome thin ACS canvas");

        var acsColorOpts = KetcherForm.BuildCanvasOptions("preset=acs-color", out _);
        Check((bool)acsColorOpts["atomColoring"] &&
              Math.Abs(Convert.ToDouble(acsColorOpts["bondThickness"]) - 1.2) < 1e-6,
            "BuildCanvasOptions syncs preset=acs-color to color thin ACS canvas");

        var patentOpts = KetcherForm.BuildCanvasOptions("preset=patent", out _);
        Check(!(bool)patentOpts["atomColoring"] &&
              Math.Abs(Convert.ToDouble(patentOpts["bondThickness"]) - 2.0) < 1e-6 &&
              Convert.ToInt32(patentOpts["bondSpacing"]) == 20 &&
              (string)patentOpts["showHydrogenLabels"] == "Terminal and Hetero",
            "BuildCanvasOptions syncs preset=patent to bold B&W methyl-labeled canvas");

        var textbookOpts = KetcherForm.BuildCanvasOptions("preset=textbook", out _);
        Check((bool)textbookOpts["atomColoring"] &&
              (bool)textbookOpts["carbonExplicitly"] &&
              (string)textbookOpts["showHydrogenLabels"] == "On",
            "BuildCanvasOptions syncs preset=textbook to all-carbon labeled color canvas");

        var customBwWhiteOpts = KetcherForm.BuildCanvasOptions("theme=bw bg=white label=abs", out var customWhiteBg);
        Check(!(bool)customBwWhiteOpts["atomColoring"] &&
              (bool)customBwWhiteOpts["showStereoFlags"] &&
              customWhiteBg,
            "BuildCanvasOptions syncs bg=white and label=abs enhanced stereo flags");
        Check(KetcherResultHelper.ExtractPreloadForKetcher("Figure 1: Introduction") == "", "ExtractPreloadForKetcher skips non-chemical prose");
        foreach (var ambiguousText in new[] { "I", "C", "N", "O", "CO", "NO", "COP", "POP", "COCO", "ICON" })
        {
            Check(PasteStructureWorkflow.IsAmbiguousPlainAlphaSmiles(ambiguousText),
                $"IsAmbiguousPlainAlphaSmiles flags '{ambiguousText}'");
            Check(KetcherResultHelper.ExtractPreloadForKetcher(ambiguousText) == "",
                $"ExtractPreloadForKetcher skips ambiguous word/symbol '{ambiguousText}'");
        }
        Check(!PasteStructureWorkflow.IsAmbiguousPlainAlphaSmiles("SMILES:CO"), "IsAmbiguousPlainAlphaSmiles allows explicit SMILES: prefix");
        Check(!PasteStructureWorkflow.IsAmbiguousPlainAlphaSmiles("CCO"), "IsAmbiguousPlainAlphaSmiles allows aliphatic chain CCO");

        Check(OfflineCompoundCatalog.IsValidCasNumber("50-78-2"), "CAS checksum accepts Aspirin 50-78-2");
        Check(OfflineCompoundCatalog.IsValidCasNumber("58-08-2"), "CAS checksum accepts Caffeine 58-08-2");
        Check(OfflineCompoundCatalog.IsValidCasNumber("103-90-2"), "CAS checksum accepts Paracetamol 103-90-2");
        Check(!OfflineCompoundCatalog.IsValidCasNumber("50-78-9"), "CAS checksum rejects invalid check digit 50-78-9");
        Check(!OfflineCompoundCatalog.IsValidCasNumber("00-78-2"), "CAS checksum rejects leading zero CAS");
        Check(!OfflineCompoundCatalog.IsValidCasNumber("12345"), "CAS checksum rejects plain numbers");

        foreach (var (pasteInput, expectedKind, expectedSmiles, expectConfirm, expectKet) in new[]
        {
            ("c1ccccc1", PasteStructureSourceKind.ExplicitStructure, "c1ccccc1", false, false),
            ("CCO", PasteStructureSourceKind.ExplicitStructure, "CCO", false, false),
            ("SMILES:CO", PasteStructureSourceKind.ExplicitStructure, "CO", false, false),
            ("InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3", PasteStructureSourceKind.ExplicitStructure, "CCO", false, false),
            (SampleKet, PasteStructureSourceKind.ExplicitStructure, "CO", false, true),
            ("50-78-2", PasteStructureSourceKind.ValidatedCas, "CC(=O)Oc1ccccc1C(=O)O", false, false),
            ("CO", PasteStructureSourceKind.AmbiguousSmiles, "CO", true, false),
            ("COP", PasteStructureSourceKind.AmbiguousSmiles, "COP", true, false),
            ("Aspirin", PasteStructureSourceKind.ChemicalName, "CC(=O)Oc1ccccc1C(=O)O", true, false),
            ("Paracetamol", PasteStructureSourceKind.ChemicalName, "CC(=O)Nc1ccc(O)cc1", true, false),
            ("THF", PasteStructureSourceKind.ChemicalName, "C1CCOC1", true, false)
        })
        {
            Check(PasteStructureWorkflow.TryResolveInput(pasteInput, RenderOptions.Default, out var pRes, resolvePubChem: false)
                  && pRes != null
                  && pRes.PngBytes.Length > 100
                  && pRes.SourceKind == expectedKind
                  && pRes.RequiresConfirmation == expectConfirm
                  && pRes.Smiles == expectedSmiles
                  && (!expectKet || pRes.Ket == SampleKet),
                $"TryResolvePasteStructureInput('{pasteInput}') -> {expectedKind}, confirm={expectConfirm}");
        }

        foreach (var rejectedInput in new[]
        {
            "",
            "   ",
            "50-78-9",
            "This is a long regular prose sentence with many words.",
            "https://example.com/aspirin",
            "http://example.com"
        })
        {
            Check(!PasteStructureWorkflow.TryResolveInput(rejectedInput, RenderOptions.Default, out _, resolvePubChem: false),
                $"TryResolvePasteStructureInput rejects '{rejectedInput}'");
        }

        var largeFit = ImageBoundsHelper.FitTextBoxReplacementBounds(50f, 60f, 300f, 200f, 960f, 540f, png);
        Check(largeFit.Left >= 50f && largeFit.Top >= 60f
              && largeFit.Left + largeFit.Width <= 350.01f
              && largeFit.Top + largeFit.Height <= 260.01f
              && largeFit.Width > 0f && largeFit.Height > 0f,
            "FitTextBoxReplacementBounds keeps large TextBox replacement inside original bounds");

        var thinFit = ImageBoundsHelper.FitTextBoxReplacementBounds(56f, 188f, 416f, 42f, 960f, 540f, png);
        var thinCx = thinFit.Left + thinFit.Width / 2f;
        var thinCy = thinFit.Top + thinFit.Height / 2f;
        Check(thinFit.Height >= 70f && thinFit.Height <= 130f
              && Math.Abs(thinCx - 264f) <= 2f
              && Math.Abs(thinCy - 209f) <= 2f
              && thinFit.Left >= 12f && thinFit.Top >= 12f
              && thinFit.Left + thinFit.Width <= 948f
              && thinFit.Top + thinFit.Height <= 528f,
            $"FitTextBoxReplacementBounds expands thin single-line TextBox cleanly (h={thinFit.Height}, cx={thinCx}, cy={thinCy})");

        using (var form = new MolstarForm("Word Document", "1CRN"))
        {
            var meta = MolstarSessionManager.BuildReplacementMetadata(form, new MolstarMetadata { Id = "old-session", Pdb = "1CRN" });
            bool rolledBack = false;
            bool deletedOriginal = false;
            try
            {
                MolstarSessionManager.CommitReplacement(null, form, meta,
                    () => throw new InvalidOperationException("Metadata write failed"),
                    () => rolledBack = true, () => deletedOriginal = true);
            }
            catch (InvalidOperationException ex) when (ex.Message == "Metadata write failed") { }
            Check(rolledBack && !deletedOriginal, "Mol* replacement removes the staged shape and preserves the original when configuration fails");

            rolledBack = false;
            try
            {
                MolstarSessionManager.CommitReplacement(null, form, meta,
                    () => { }, () => rolledBack = true, () => throw new InvalidOperationException("Old shape deletion failed"));
            }
            catch (InvalidOperationException ex) when (ex.Message == "Old shape deletion failed") { }
            Check(!rolledBack, "Mol* preserves its configured replacement after an ambiguous COM deletion failure");
        }

        PassSuite("Unit: StructureMetadata, Format Conversions & MolstarSessionManager GZip Round-Trip");
    }

    private static void RunChemDrawBinaryCdxAndMdlctTests()
    {
        // 1. Single molecules, stereochemistry, E/Z alkenes, and multi-component salts: binary CDX + CDXML + MDLCT round-trip
        var moleculeCases = new[]
        {
            ("Aspirin", "CC(=O)Oc1ccccc1C(=O)O"),
            ("Caffeine", "Cn1cnc2c1c(=O)n(C)c(=O)n2C"),
            ("(S)-Ibuprofen", "CC(C)Cc1ccc([C@@H](C)C(=O)O)cc1"),
            ("Trans-2-butene", "C/C=C/C"),
            ("Cis-2-butene", "C/C=C\\C"),
            ("Sodium acetate", "CC(=O)O.[Na+]")
        };

        string? aspirinCdxB64 = null;
        foreach (var (name, smi) in moleculeCases)
        {
            Check(MoleculeRenderer.TryConvertToChemDrawPayloads(smi, out var cdxBytes, out var cdxml, out var mdlctBytes),
                $"TryConvertToChemDrawPayloads succeeds for {name}");
            Check(MoleculeRenderer.HasCdxMagicHeader(cdxBytes),
                $"Binary CDX starts with VjCD0100 magic header for {name}");
            Check(MoleculeRenderer.IsCdxml(cdxml),
                $"Companion CDXML generated cleanly for {name}");
            Check(mdlctBytes != null && mdlctBytes.Length >= 20,
                $"Companion Windows MDLCT bytes generated for {name}");

            var cdxToken = "CDX:" + Convert.ToBase64String(cdxBytes!);
            if (name == "Aspirin") aspirinCdxB64 = cdxToken;

            Check(MoleculeRenderer.IsCdxBase64(cdxToken), $"IsCdxBase64 accepts {name} binary CDX token");
            Check(!MoleculeRenderer.IsStrictSmilesFormulaInput(cdxToken), $"IsStrictSmilesFormulaInput rejects CDX token for {name}");
            Check(!MoleculeRenderer.IsLikelySmiles(cdxToken), $"IsLikelySmiles rejects CDX token for {name}");
            Check(!PasteStructureWorkflow.IsAmbiguousPlainAlphaSmiles(cdxToken), $"IsAmbiguousPlainAlphaSmiles allows explicit CDX: prefix for {name}");

            Check(MoleculeRenderer.TryConvertCdxBytesToKetAndSmiles(cdxBytes, out var ket, out var rtSmiles),
                $"TryConvertCdxBytesToKetAndSmiles parses binary CDX for {name}");
            Check(!string.IsNullOrWhiteSpace(ket) && ket!.Contains("\"root\"") && ket.Contains("\"location\"") && !ket.Contains("\"type\":4"),
                $"Binary CDX -> KET preserves 2D coordinates and Kekule bonds for {name}");
            Check(!string.IsNullOrWhiteSpace(rtSmiles), $"Binary CDX -> SMILES populated for {name}");

            var origIk = MoleculeRenderer.TryConvertToInchiKey(smi);
            var cdxIk = MoleculeRenderer.TryConvertToInchiKey(cdxToken);
            Check(!string.IsNullOrEmpty(origIk) && origIk == cdxIk,
                $"Binary CDX round-trip preserves exact InChIKey & stereochemistry for {name} ({origIk} vs {cdxIk})");

            var cdxSvg = MoleculeRenderer.RenderSvg(cdxToken);
            Check(!string.IsNullOrEmpty(cdxSvg) && cdxSvg!.Contains("<svg") && cdxSvg.Contains("</svg>"),
                $"RenderSvg renders binary CDX cleanly for {name}");

            Check(PasteStructureWorkflow.TryResolveInput(cdxToken, RenderOptions.Default, out var pRes, resolvePubChem: false) &&
                  pRes != null &&
                  pRes.SourceKind == PasteStructureSourceKind.ExplicitStructure &&
                  !pRes.RequiresConfirmation &&
                  pRes.PngBytes.Length > 100 &&
                  !string.IsNullOrWhiteSpace(pRes.Ket) &&
                  !string.IsNullOrWhiteSpace(pRes.Smiles),
                $"PasteStructureWorkflow resolves binary CDX without confirmation for {name}");

            Check(MoleculeRenderer.TryValidateExcelFormulaStructure(pRes!.Smiles, pRes.Ket, out var validExcelSmiles, out _) &&
                  !string.IsNullOrWhiteSpace(validExcelSmiles),
                $"Excel formula validation accepts single-molecule binary CDX for {name}");

            // MDLCT length-prefixed decode (including trailing Win32 GlobalAlloc zero padding) + 2D render round-trip
            var paddedMdlct = new byte[mdlctBytes!.Length + 16];
            Buffer.BlockCopy(mdlctBytes, 0, paddedMdlct, 0, mdlctBytes.Length);
            Check(MoleculeRenderer.TryDecodeMdlctBytes(paddedMdlct, out var decodedMol) &&
                  !string.IsNullOrWhiteSpace(decodedMol) &&
                  decodedMol!.Contains("M  END"),
                $"TryDecodeMdlctBytes decodes zero-padded MDLCT for {name}");
            Check(MoleculeRenderer.TryRenderStructure(decodedMol, RenderOptions.Default, out var molPng, out var molKet, out var molSmi) &&
                  molPng != null && molPng.Length > 100 &&
                  !string.IsNullOrWhiteSpace(molKet) &&
                  !string.IsNullOrWhiteSpace(molSmi),
                $"Decoded MDLCT Molfile renders with preserved KET coordinates and SMILES for {name}");
        }

        // 2. Reaction binary CDX + MDLCT ($RXN) round-trip
        const string rxnInput = "CC(=O)O.OCC>>CC(=O)OCC.O";
        Check(MoleculeRenderer.TryConvertToChemDrawPayloads(rxnInput, out var rxnCdx, out var rxnCdxml, out var rxnMdlct),
            "TryConvertToChemDrawPayloads succeeds for esterification reaction");
        Check(MoleculeRenderer.HasCdxMagicHeader(rxnCdx), "Reaction binary CDX has valid VjCD0100 header");
        Check(MoleculeRenderer.IsCdxml(rxnCdxml), "Reaction CDXML generated cleanly");
        Check(MoleculeRenderer.TryConvertCdxBytesToKetAndSmiles(rxnCdx, out var rxnKet, out var rxnSmi) &&
              !string.IsNullOrWhiteSpace(rxnKet) && rxnKet!.Contains("\"arrow\"") &&
              !string.IsNullOrWhiteSpace(rxnSmi) && rxnSmi!.Contains(">>"),
            "Reaction binary CDX preserves reaction arrow KET and '>>' SMILES");
        var rxnCdxToken = "CDX:" + Convert.ToBase64String(rxnCdx!);
        Check(PasteStructureWorkflow.TryResolveInput(rxnCdxToken, RenderOptions.Default, out var rxnRes, resolvePubChem: false) &&
              rxnRes != null &&
              rxnRes.SourceKind == PasteStructureSourceKind.ExplicitStructure &&
              rxnRes.PngBytes.Length > 100 &&
              !string.IsNullOrWhiteSpace(rxnRes.Ket) &&
              !string.IsNullOrWhiteSpace(rxnRes.Smiles) &&
              MoleculeRenderer.TryValidateExcelFormulaStructure(rxnRes.Smiles, rxnRes.Ket, out _, out _),
            "PasteStructureWorkflow & Excel formula validation accept simple '>>' reaction binary CDX");
        Check(rxnMdlct != null &&
              MoleculeRenderer.TryDecodeMdlctBytes(rxnMdlct, out var decodedRxn) &&
              decodedRxn!.StartsWith("$RXN", StringComparison.Ordinal) &&
              MoleculeRenderer.TryRenderStructure(decodedRxn, RenderOptions.Default, out var rxnMolPng, out var rxnMolKet, out _) &&
              rxnMolPng != null && rxnMolPng.Length > 100 && !string.IsNullOrWhiteSpace(rxnMolKet),
            "Reaction MDLCT ($RXN) decodes and renders cleanly");

        // 3. Selection-First invariant: valid selected text always beats clipboard binary CDX; prose falls through to CDX
        var selFirstCandidates = new PasteStructureCandidate<int>[]
        {
            new("c1ccccc1", tag: 0),
            new(aspirinCdxB64, tag: 1)
        };
        Check(PasteStructureWorkflow.ResolveCandidates(selFirstCandidates, RenderOptions.Default, IntPtr.Zero, out var selRes, out var selTag) == PasteStructureOutcome.Resolved &&
              selTag == 0 && selRes != null && selRes.Smiles == "c1ccccc1",
            "Selection-First priority: valid selected SMILES beats clipboard binary CDX");

        var proseFallbackCandidates = new PasteStructureCandidate<int>[]
        {
            new("This is an ordinary manuscript paragraph.", tag: 0),
            new(aspirinCdxB64, tag: 1)
        };
        Check(PasteStructureWorkflow.ResolveCandidates(proseFallbackCandidates, RenderOptions.Default, IntPtr.Zero, out var clipRes, out var clipTag) == PasteStructureOutcome.Resolved &&
              clipTag == 1 && clipRes != null && !string.IsNullOrWhiteSpace(clipRes.Ket) && clipRes.Smiles == "CC(=O)Oc1ccccc1C(=O)O",
            "Selection-First fallback: non-chemical selection falls through cleanly to clipboard binary CDX");

        // 4. Malformed / hostile binary CDX & MDLCT guardrails
        Check(!MoleculeRenderer.HasCdxMagicHeader(null) &&
              !MoleculeRenderer.HasCdxMagicHeader(new byte[8]) &&
              !MoleculeRenderer.HasCdxMagicHeader(new byte[32]),
            "HasCdxMagicHeader rejects null, short, and non-VjCD0100 buffers");
        var fakeHeader = new byte[24];
        System.Text.Encoding.ASCII.GetBytes("VjCD0100").CopyTo(fakeHeader, 0);
        Check(MoleculeRenderer.HasCdxMagicHeader(fakeHeader) &&
              !MoleculeRenderer.TryConvertCdxBytesToKetAndSmiles(fakeHeader, out _, out _),
            "Corrupt body behind VjCD0100 header fails safely without throwing");
        Check(!MoleculeRenderer.IsStrictSmilesFormulaInput("CDX:not_valid_base64!!!") &&
              !MoleculeRenderer.IsCdxBase64("CDX:not_valid_base64!!!") &&
              !PasteStructureWorkflow.TryResolveInput("CDX:not_valid_base64!!!", RenderOptions.Default, out _, out var blockedCdx, resolvePubChem: false) &&
              !blockedCdx,
            "Invalid CDX: prefix string is rejected strictly without triggering name/PubChem lookup");
        Check(!MoleculeRenderer.TryDecodeMdlctBytes(new byte[] { 0xFF, 0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07, 0x08, 0x09, 0x0A, 0x0B, 0x0C }, out _),
            "TryDecodeMdlctBytes rejects corrupt binary garbage safely");

        PassSuite("Unit: ChemDraw Binary CDX (VjCD0100), MDLCT & Selection-First Round-Trip");
    }

    private static void RunVectorSvgTests()
    {
        var svgXml = MoleculeRenderer.RenderSvg("CC(=O)Oc1ccccc1C(=O)O");
        Check(!string.IsNullOrEmpty(svgXml) && svgXml!.Contains("<svg") && svgXml.Contains("</svg>"), "MoleculeRenderer.RenderSvg generates valid SVG XML");
        Check(SvgClipboardHelper.CopySvgToClipboard(svgXml), "SvgClipboardHelper copies SVG to Windows Clipboard");
        PassSuite("Unit: Vector SVG Generation & Clipboard Registration");
    }
}
