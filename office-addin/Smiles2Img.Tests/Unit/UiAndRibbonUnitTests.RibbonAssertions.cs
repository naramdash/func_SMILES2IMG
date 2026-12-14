using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Xml.Linq;
using static Smiles2Img.Tests.TestAssert;

namespace Smiles2Img.Tests.Unit;

internal static partial class UiAndRibbonUnitTests
{
    private static readonly HashSet<string> KnownInvalidImageMsos = new(StringComparer.OrdinalIgnoreCase)
    {
        "FormatBullet", "Key", "FontName", "ShapesGallery", "HighContrast",
        "TableCustom", "DocumentSummary", "SourceCodeInsert", "DrawingCanvasInsert", "ShapeFillColorPicker",
        "Tag", "InvertColors", "Dark", "NightMode"
    };

    private static readonly HashSet<string> VerifiedValidOfficeImageMsos = new(StringComparer.OrdinalIgnoreCase)
    {
        "PensGallery",
        "TextBoxInsert",
        "SmartArtInsert",
        "SmartArtEditIn2D",
        "Insert3DModelFromFile",
        "Paste",
        "Copy",
        "SignatureLineInsert",
        "CopyPicture",
        "FileProperties",
        "FontSize",
        "Subscript",
        "Calculator",
        "FilePermission",
        "GetExternalDataFromWeb",
        "FileDocumentInspect",
        "TableInsert",
        "Bullets",
        "TableOfContentsGallery",
        "PictureRecolorGallery",
        "ColorMenu",
        "BlackAndWhiteGrayscale",
        "BlackAndWhiteLightGrayscale",
        "BlackAndWhiteBlack",
        "DatabaseQueryNew",
        "ImportTextFile",
        "FileSaveAs",
        "WatchWindow",
        "Info",
        "DesignMode",
        "EquationInsertNew",
        "FunctionWizard",
        "GroupTaskProperties",
        "PropertySheet"
    };

    private static void ValidateRibbonXml(string xml, Type addInType, string appName)
    {
        Check(!string.IsNullOrWhiteSpace(xml), $"{appName} Ribbon XML is non-empty");
        var doc = XDocument.Parse(xml);
        Check(doc.Root != null, $"{appName} XML has root element");

        var onLoad = (string?)doc.Root!.Attribute("onLoad");
        if (!string.IsNullOrEmpty(onLoad))
        {
            var loadMethod = addInType.GetMethod(onLoad!, BindingFlags.Public | BindingFlags.Instance);
            Check(loadMethod != null && loadMethod!.GetParameters().Length == 1,
                $"{appName} onLoad callback '{onLoad}' must exist on {addInType.Name} with 1 parameter");
        }

        foreach (var el in doc.Descendants())
        {
            var action = (string?)el.Attribute("onAction");
            if (!string.IsNullOrEmpty(action))
            {
                var method = addInType.GetMethod(action!, BindingFlags.Public | BindingFlags.Instance);
                Check(method != null, $"{appName} onAction callback '{action}' must exist on {addInType.Name}");
                if (el.Name.LocalName == "toggleButton")
                {
                    var pars = method!.GetParameters();
                    Check(pars.Length == 2 && pars[1].ParameterType == typeof(bool),
                        $"{appName} toggleButton onAction '{action}' must take (IRibbonControl, bool)");
                }
                else
                {
                    Check(method!.GetParameters().Length == 1,
                        $"{appName} {el.Name.LocalName} onAction '{action}' must take 1 parameter");
                }
            }

            foreach (var (attrName, expectedRet) in new[]
            {
                ("getLabel", typeof(string)),
                ("getScreentip", typeof(string)),
                ("getSupertip", typeof(string)),
                ("getImageMso", typeof(string)),
                ("getImage", typeof(object)),
                ("getPressed", typeof(bool)),
                ("getEnabled", typeof(bool))
            })
            {
                var cb = (string?)el.Attribute(attrName);
                if (string.IsNullOrEmpty(cb)) continue;
                var m = addInType.GetMethod(cb!, BindingFlags.Public | BindingFlags.Instance);
                Check(m != null && m!.GetParameters().Length == 1 && m.ReturnType == expectedRet,
                    $"{appName} {attrName} callback '{cb}' must exist on {addInType.Name} returning {expectedRet.Name}");
            }

            Check(!(el.Attribute("imageMso") != null && el.Attribute("getImage") != null),
                $"{appName} control '{(string?)el.Attribute("id")}' must not specify both imageMso and getImage");

            if (el.Name.LocalName == "box")
            {
                foreach (var childBtn in el.Elements().Where(c => c.Name.LocalName == "button"))
                {
                    Check(childBtn.Attribute("size") == null,
                        $"{appName} <box> child button '{(string?)childBtn.Attribute("id")}' must not set 'size' attribute (CT_ButtonRegular schema rule)");
                }
            }
        }

        var allIds = doc.Descendants()
            .Select(e => (string?)e.Attribute("id"))
            .Where(id => !string.IsNullOrEmpty(id))
            .ToList();
        var duplicates = allIds.GroupBy(x => x).Where(g => g.Count() > 1).Select(g => g.Key).ToList();
        Check(duplicates.Count == 0, $"{appName} duplicate control IDs: {string.Join(", ", duplicates)}");

        var imageMsos = doc.Descendants()
            .Select(e => (string?)e.Attribute("imageMso"))
            .Where(img => !string.IsNullOrEmpty(img))
            .ToList();
        foreach (var img in imageMsos)
        {
            Check(!KnownInvalidImageMsos.Contains(img!), $"{appName} uses forbidden/invalid imageMso '{img}'");
            Check(VerifiedValidOfficeImageMsos.Contains(img!), $"{appName} uses unverified imageMso '{img}'. Please verify it is a valid Office button icon and add to VerifiedValidOfficeImageMsos and .agents/ribbon-and-icons.md.");
        }
    }
}
