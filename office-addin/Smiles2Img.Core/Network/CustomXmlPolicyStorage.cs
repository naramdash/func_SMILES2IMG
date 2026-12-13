using System;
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
    public static bool? Load(object? document)
    {
        if (document == null) return null;
        try
        {
            dynamic doc = document;
            dynamic? xmlParts = doc.CustomXMLParts;
            if (xmlParts == null) return null;

            dynamic? parts = xmlParts.SelectByNamespace(Namespace);
            if (parts == null) return null;

            int count = (int)parts.Count;
            for (int i = count; i >= 1; i--)
            {
                object? pObj = parts.Item(i);
                if (pObj == null) continue;
                string? xml = Convert.ToString((object?)((dynamic)pObj).XML);
                if (TryParsePolicyXml(xml, out bool parsed))
                    return parsed;
            }
        }
        catch (Exception ex)
        {
            DiagnosticLog.Warn("NetworkPolicy", "Failed to load policy from CustomXMLParts: " + ex.Message);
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
        try
        {
            dynamic doc = document;
            dynamic? xmlParts = doc.CustomXMLParts;
            if (xmlParts == null) return false;

            try
            {
                dynamic? parts = xmlParts.SelectByNamespace(Namespace);
                if (parts != null)
                {
                    int count = (int)parts.Count;
                    for (int i = count; i >= 1; i--)
                    {
                        object? pObj = parts.Item(i);
                        if (pObj != null)
                            ((dynamic)pObj).Delete();
                    }
                }
            }
            catch { }

            if (onlineEnabled)
                xmlParts.Add(BuildPolicyXml(true));

            return true;
        }
        catch (Exception ex)
        {
            DiagnosticLog.Warn("NetworkPolicy", "Failed to save policy to CustomXMLParts: " + ex.Message);
            return false;
        }
    }
}
