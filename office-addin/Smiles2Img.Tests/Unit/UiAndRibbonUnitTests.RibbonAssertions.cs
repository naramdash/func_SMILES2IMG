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
        ValidateStructureTools(doc, appName);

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

    private static void ValidateStructureTools(XDocument doc, string appName)
    {
        var ns = doc.Root!.Name.Namespace;
        var group = doc.Descendants(ns + "group").Single(group => (string?)group.Attribute("id") == "grpStructureTools");
        Check(group.Elements().Select(e => e.Name.LocalName).SequenceEqual(new[] { "splitButton", "splitButton", "button" }),
            $"{appName} Structure Tools has separate SMILES and PNG split buttons followed by Molecule Info");
        var copyButtons = group.Elements(ns + "splitButton").ToArray();
        foreach (var (split, label, action, icon, menuActions, menuIcons) in new[]
        {
            (copyButtons[0], "Copy SMILES", "OnCopySmiles", "Copy",
                new[] { "OnCopyInchi", "OnCopyInchiKey", "OnCopyCas", "OnCopyCdxml", "OnCopyKet" },
                new[] { "SignatureLineInsert", "FilePermission", "GroupTaskProperties", "Copy", "SmartArtEditIn2D" }),
            (copyButtons[1], "Copy PNG", "OnCopyImage", "CopyPicture",
                new[] { "OnCopySvg" },
                new[] { "CopyPicture" })
        })
        {
            var button = split.Element(ns + "button")!;
            Check((string?)split.Attribute("size") == "large" && (string?)button.Attribute("label") == label &&
                  (string?)button.Attribute("onAction") == action && (string?)button.Attribute("imageMso") == icon,
                $"{appName} {label} has the expected primary action and icon");
            var menuItems = split.Element(ns + "menu")!.Elements();
            Check(menuItems.Select(e => (string?)e.Attribute("onAction")).SequenceEqual(menuActions) &&
                  menuItems.Select(e => (string?)e.Attribute("imageMso")).SequenceEqual(menuIcons),
                $"{appName} {label} has the expected drop-down actions and icons");
        }
        Check((string?)group.Element(ns + "button")!.Attribute("onAction") == "OnCopyMoleculeInfo",
            $"{appName} Molecule Info opens the dialog directly");
        Check((string?)group.ElementsBeforeSelf().Last().Attribute("id") == "grpStyles",
            $"{appName} has an independent Styles group before Structure Tools");
        foreach (var context in doc.Descendants(ns + "contextMenu")
            .SelectMany(e => e.Elements(ns + "menu"))
            .Where(e => e.Elements(ns + "button").Any(b => (string?)b.Attribute("onAction") == "OnCopySmiles")))
        {
            string?[] actions = context.Elements(ns + "button").Select(e => (string?)e.Attribute("onAction")).ToArray();
            foreach (var action in new[] { "OnCopyInchiKey", "OnCopyCas", "OnCopyImage", "OnCopySvg", "OnCopyMoleculeInfo" })
                Check(actions.Count(a => a == action) == 1, $"{appName} context {context.Attribute("id")} has one direct {action} command");
            Check(!context.Elements(ns + "menu").Any(), $"{appName} property actions are in the dialog");
        }
    }
}
