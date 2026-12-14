using System;
using System.Runtime.InteropServices;
using System.Xml.Linq;

namespace Smiles2Img.Network;

/// <summary>
/// Serializes and reads/writes per-file Online Lookup opt-in flags inside Office OOXML CustomXMLParts
/// across Excel Workbooks, Word Documents, and PowerPoint Presentations.
/// </summary>
public static class CustomXmlPolicyStorage
{
    public const string Namespace = "http://smiles2img.local/network-policy/v1";
    private const string RootName = "Smiles2ImgNetworkPolicy";
    private const string OnlineAttr = "onlineLookup";

    public static string BuildPolicyXml(bool onlineEnabled)
    {
        var doc = new XDocument(
            new XElement(XName.Get(RootName, Namespace),
                new XAttribute(OnlineAttr, onlineEnabled ? "true" : "false")));
        return doc.ToString(SaveOptions.DisableFormatting);
    }

    public static bool TryParsePolicyXml(string? xml, out bool onlineEnabled)
    {
        onlineEnabled = false;
        if (string.IsNullOrWhiteSpace(xml)) return false;
        try
        {
            var xdoc = XDocument.Parse(xml!);
            var root = xdoc.Root;
            if (root == null || !string.Equals(root.Name.LocalName, RootName, StringComparison.OrdinalIgnoreCase))
                return false;

            var attr = root.Attribute(OnlineAttr)?.Value?.Trim();
            if (string.Equals(attr, "true", StringComparison.OrdinalIgnoreCase) || attr == "1")
            {
                onlineEnabled = true;
                return true;
            }
            if (string.Equals(attr, "false", StringComparison.OrdinalIgnoreCase) || attr == "0")
            {
                onlineEnabled = false;
                return true;
            }
        }
        catch { }
        return false;
    }

    /// <summary>
    /// Reads the per-file Online Lookup preference from an Office document's CustomXMLParts.
    /// Returns null when absent (which defaults to OFF).
    /// </summary>
    private static void ReleaseIfComObject(object? obj)
    {
        if (obj != null && Marshal.IsComObject(obj))
        {
            try { Marshal.ReleaseComObject(obj); } catch { }
        }
    }

    public static bool? Load(object? document)
    {
        if (document == null) return null;
        object? xmlPartsObj = null;
        object? partsObj = null;
        try
        {
            dynamic doc = document;
            xmlPartsObj = doc.CustomXMLParts;
            if (xmlPartsObj == null) return null;

            partsObj = ((dynamic)xmlPartsObj).SelectByNamespace(Namespace);
            if (partsObj == null) return null;

            dynamic parts = partsObj;
            int count = (int)parts.Count;
            for (int i = count; i >= 1; i--)
            {
                object? pObj = null;
                try
                {
                    pObj = parts.Item(i);
                    if (pObj == null) continue;
                    string? xml = Convert.ToString((object?)((dynamic)pObj).XML);
                    if (TryParsePolicyXml(xml, out bool parsed))
                        return parsed;
                }
                finally
                {
                    ReleaseIfComObject(pObj);
                }
            }
        }
        catch (Exception ex)
        {
            DiagnosticLog.Warn("NetworkPolicy", "Failed to load policy from CustomXMLParts: " + ex.Message);
        }
        finally
        {
            ReleaseIfComObject(partsObj);
            ReleaseIfComObject(xmlPartsObj);
        }
        return null;
    }

    /// <summary>
    /// Writes (when true) or removes (when false) the per-file Online Lookup XML part in an
    /// Office document's CustomXMLParts so offline documents stay clean without extra CustomXML.
    /// </summary>
    public static bool Save(object? document, bool onlineEnabled)
    {
        if (document == null) return false;
        object? xmlPartsObj = null;
        object? partsObj = null;
        try
        {
            dynamic doc = document;
            xmlPartsObj = doc.CustomXMLParts;
            if (xmlPartsObj == null) return false;
            dynamic xmlParts = xmlPartsObj;

            // Propagate deletion failures so turning Online Lookup OFF never falsely reports success
            // while leaving an existing onlineLookup="true" part embedded in the document.
            partsObj = xmlParts.SelectByNamespace(Namespace);
            if (partsObj != null)
            {
                dynamic parts = partsObj;
                int count = (int)parts.Count;
                for (int i = count; i >= 1; i--)
                {
                    object? pObj = null;
                    try
                    {
                        pObj = parts.Item(i);
                        if (pObj != null)
                            ((dynamic)pObj).Delete();
                    }
                    finally
                    {
                        ReleaseIfComObject(pObj);
                    }
                }
            }

            if (onlineEnabled)
                xmlParts.Add(BuildPolicyXml(true));

            return true;
        }
        catch (Exception ex)
        {
            DiagnosticLog.Warn("NetworkPolicy", "Failed to save policy to CustomXMLParts: " + ex.Message);
            return false;
        }
        finally
        {
            ReleaseIfComObject(partsObj);
            ReleaseIfComObject(xmlPartsObj);
        }
    }
}
