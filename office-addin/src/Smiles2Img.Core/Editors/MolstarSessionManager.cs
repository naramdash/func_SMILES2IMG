using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Web.Script.Serialization;
using System.Xml.Linq;
using Smiles2Img.UI;
using Smiles2Img.Office;

namespace Smiles2Img.Editors;

public sealed class MolstarMetadata
{
    public string Id { get; set; } = "";
    public string Pdb { get; set; } = "";
    public string Mode { get; set; } = "image"; // "image" or "3dmodel"
    public bool Embed { get; set; } = true;
    public string Background { get; set; } = "transparent";
}

public static class MolstarSessionManager
{
    public const string AltTextPrefix = "MOLSTAR:";
    public const string CustomXmlNamespace = "urn:smiles2img:molstar-session";
    private const int MaxLocalCacheFiles = 200;
    private const long MaxLocalCacheBytes = 100L * 1024 * 1024;

    [ThreadStatic]
    private static JavaScriptSerializer? _threadSerializer;
    private static JavaScriptSerializer Serializer => _threadSerializer ??= new JavaScriptSerializer { MaxJsonLength = int.MaxValue };

    private static readonly System.Text.RegularExpressions.Regex PdbIdPattern =
        new(@"^[1-9][0-9A-Za-z]{3}$", System.Text.RegularExpressions.RegexOptions.Compiled);

    /// <summary>
    /// Extracts a PDB ID (e.g. "4HHB", "PDB:1CRN") or local macromolecular structure path
    /// from cell or document text to preload into the Mol* 3D viewer.
    /// </summary>
    public static string ExtractInitialPdbTarget(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return "";
        var trimmed = text!.Trim();
        if (PdbIdPattern.IsMatch(trimmed))
            return trimmed.ToUpperInvariant();
        if (trimmed.StartsWith("PDB:", StringComparison.OrdinalIgnoreCase))
            return trimmed.Substring(4).Trim();
        if (trimmed.EndsWith(".pdb", StringComparison.OrdinalIgnoreCase) ||
            trimmed.EndsWith(".cif", StringComparison.OrdinalIgnoreCase) ||
            trimmed.EndsWith(".bcif", StringComparison.OrdinalIgnoreCase) ||
            trimmed.EndsWith(".ent", StringComparison.OrdinalIgnoreCase) ||
            trimmed.EndsWith(".mol", StringComparison.OrdinalIgnoreCase) ||
            trimmed.EndsWith(".mol2", StringComparison.OrdinalIgnoreCase) ||
            trimmed.EndsWith(".sdf", StringComparison.OrdinalIgnoreCase))
            return trimmed;
        return "";
    }

    private static string GetCacheDirectory(bool ensureExists)
    {
        var dir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "Smiles2Img", "MolstarSessions");
        if (ensureExists)
            Directory.CreateDirectory(dir);
        return dir;
    }

    public static MolstarMetadata BuildAndPersistMetadata(object? hostDocument, MolstarForm form, string? existingSessionId = null)
    {
        var sessionId = string.IsNullOrEmpty(existingSessionId) ? Guid.NewGuid().ToString("N") : existingSessionId!;
        var meta = new MolstarMetadata
        {
            Id = sessionId,
            Pdb = form.ResultPdbId,
            Mode = form.ResultMode,
            Embed = form.ResultEmbedInDoc,
            Background = form.ResultBackground
        };

        if (!string.IsNullOrEmpty(form.ResultSnapshotJson))
        {
            // Compress once and reuse across both local cache and embedded Office CustomXMLParts.
            var gz = CompressGzip(form.ResultSnapshotJson!);
            SaveLocalCacheBytes(sessionId, gz);
            if (form.ResultEmbedInDoc && hostDocument != null)
            {
                SaveToCustomXmlPartsBytes(hostDocument, sessionId, form.ResultPdbId, gz);
            }
        }
        return meta;
    }

    public static string FormatTitle(string? pdbId) =>
        $"Mol* 3D: {(string.IsNullOrWhiteSpace(pdbId) ? "Structure" : pdbId!.Trim())}";

    public static string FormatAltText(MolstarMetadata meta)
    {
        return AltTextPrefix + Serializer.Serialize(new Dictionary<string, object>
        {
            ["id"] = meta.Id,
            ["pdb"] = meta.Pdb ?? "",
            ["mode"] = meta.Mode ?? "image",
            ["embed"] = meta.Embed,
            ["bg"] = meta.Background ?? "transparent"
        });
    }

    public static MolstarMetadata? ParseAltText(params string?[] texts)
    {
        foreach (var text in texts)
        {
            if (string.IsNullOrWhiteSpace(text)) continue;
            var trimmed = text!.Trim();
            int idx = trimmed.IndexOf(AltTextPrefix, StringComparison.OrdinalIgnoreCase);
            if (idx < 0) continue;

            var jsonPart = trimmed.Substring(idx + AltTextPrefix.Length).Trim();
            try
            {
                var dict = Serializer.Deserialize<Dictionary<string, object>>(jsonPart);
                if (dict != null)
                {
                    return new MolstarMetadata
                    {
                        Id = dict.TryGetValue("id", out var id) && id is string sId ? sId : "",
                        Pdb = dict.TryGetValue("pdb", out var pdb) && pdb is string sPdb ? sPdb : "",
                        Mode = dict.TryGetValue("mode", out var mode) && mode is string sMode ? sMode : "image",
                        Embed = dict.TryGetValue("embed", out var embed) && embed is bool bEmbed ? bEmbed : true,
                        Background = dict.TryGetValue("bg", out var bg) && bg is string sBg ? sBg : "transparent"
                    };
                }
            }
            catch { }
        }
        return null;
    }

    public static byte[] CompressGzip(string text)
    {
        if (string.IsNullOrEmpty(text)) return Array.Empty<byte>();
        using var ms = new MemoryStream();
        using (var gz = new GZipStream(ms, CompressionLevel.Optimal, leaveOpen: true))
        using (var writer = new StreamWriter(gz, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false)))
        {
            writer.Write(text);
        }
        return ms.ToArray();
    }

    public static string DecompressGzip(byte[] gzipBytes)
    {
        if (gzipBytes == null || gzipBytes.Length == 0) return "";
        using var ms = new MemoryStream(gzipBytes);
        using var gz = new GZipStream(ms, CompressionMode.Decompress);
        using var reader = new StreamReader(gz, Encoding.UTF8);
        return reader.ReadToEnd();
    }

    public static void SaveLocalCache(string sessionId, string snapshotJson)
    {
        if (string.IsNullOrWhiteSpace(sessionId) || string.IsNullOrWhiteSpace(snapshotJson)) return;
        SaveLocalCacheBytes(sessionId, CompressGzip(snapshotJson));
    }

    private static void SaveLocalCacheBytes(string sessionId, byte[] gz)
    {
        if (string.IsNullOrWhiteSpace(sessionId) || gz == null || gz.Length == 0) return;
        try
        {
            var dir = GetCacheDirectory(ensureExists: true);
            var path = Path.Combine(dir, $"{sessionId}.molj.gz");
            var tempPath = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            File.WriteAllBytes(tempPath, gz);
            try
            {
                if (File.Exists(path))
                    File.Replace(tempPath, path, null);
                else
                    File.Move(tempPath, path);
            }
            finally
            {
                try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
            }
            TrimLocalCacheIfNeeded(dir);
        }
        catch { }
    }

    private static void TrimLocalCacheIfNeeded(string dir)
    {
        try
        {
            var files = new DirectoryInfo(dir).GetFiles("*.molj.gz");
            if (files.Length <= MaxLocalCacheFiles)
            {
                long totalSize = 0;
                foreach (var f in files) totalSize += f.Length;
                if (totalSize <= MaxLocalCacheBytes) return;
            }

            Array.Sort(files, (a, b) => b.LastWriteTimeUtc.CompareTo(a.LastWriteTimeUtc));
            long keptBytes = 0;
            for (int i = 0; i < files.Length; i++)
            {
                if (i >= MaxLocalCacheFiles || keptBytes + files[i].Length > MaxLocalCacheBytes)
                {
                    try { files[i].Delete(); } catch { }
                }
                else
                {
                    keptBytes += files[i].Length;
                }
            }
        }
        catch { }
    }

    public static string? LoadLocalCache(string sessionId)
    {
        if (string.IsNullOrWhiteSpace(sessionId)) return null;
        try
        {
            var path = Path.Combine(GetCacheDirectory(ensureExists: false), $"{sessionId}.molj.gz");
            if (File.Exists(path))
            {
                var gz = File.ReadAllBytes(path);
                return DecompressGzip(gz);
            }
        }
        catch { }
        return null;
    }

    /// <summary>
    /// Builds a properly XML-escaped &lt;molstar-session&gt; XML document string.
    /// Handles arbitrary special characters (&amp;, &quot;, &lt;, non-ASCII paths) safely.
    /// </summary>
    internal static string BuildSessionXml(string sessionId, string? pdbId, byte[] gzBytes)
    {
        var element = new XElement(
            XName.Get("molstar-session", CustomXmlNamespace),
            new XAttribute("id", sessionId),
            new XAttribute("pdb", pdbId ?? ""),
            Convert.ToBase64String(gzBytes));
        return element.ToString(SaveOptions.DisableFormatting);
    }

    private static bool PartMatchesSessionId(dynamic part, string sessionId)
    {
        try
        {
            // Fast path: check only the root @id attribute via Office XPath without marshalling MBs of Base64 XML.
            dynamic? idNode = part.SelectSingleNode("/*/@id");
            if (idNode != null)
            {
                string? idVal = Convert.ToString((object?)idNode.NodeValue);
                return string.Equals(idVal, sessionId, StringComparison.Ordinal);
            }
        }
        catch { }

        try
        {
            string? pXml = Convert.ToString((object?)part.XML);
            if (string.IsNullOrEmpty(pXml)) return false;
            var root = XDocument.Parse(pXml!).Root;
            return string.Equals(root?.Attribute("id")?.Value, sessionId, StringComparison.Ordinal);
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Stores the gzip+base64 session payload into the Office Document's CustomXMLParts.
    /// Works seamlessly across PowerPoint, Excel, and Word.
    /// </summary>
    public static bool SaveToCustomXmlParts(object? document, string sessionId, string pdbId, string snapshotJson)
    {
        if (document == null || string.IsNullOrWhiteSpace(sessionId) || string.IsNullOrWhiteSpace(snapshotJson))
            return false;
        return SaveToCustomXmlPartsBytes(document, sessionId, pdbId, CompressGzip(snapshotJson));
    }

    private static bool SaveToCustomXmlPartsBytes(object? document, string sessionId, string pdbId, byte[] gz)
    {
        if (document == null || string.IsNullOrWhiteSpace(sessionId) || gz == null || gz.Length == 0)
            return false;

        try
        {
            dynamic doc = document;
            dynamic? xmlParts = doc.CustomXMLParts;
            if (xmlParts == null) return false;

            var xml = BuildSessionXml(sessionId, pdbId, gz);

            // Remove any existing part with the same sessionId
            try
            {
                dynamic parts = xmlParts.SelectByNamespace(CustomXmlNamespace);
                if (parts != null)
                {
                    for (int i = parts.Count; i >= 1; i--)
                    {
                        object? pObj = parts.Item(i);
                        if (pObj != null && PartMatchesSessionId(pObj, sessionId))
                        {
                            ((dynamic)pObj).Delete();
                        }
                    }
                }
            }
            catch { }

            xmlParts.Add(xml);
            return true;
        }
        catch (Exception ex)
        {
            DiagnosticLog.Warn("Molstar", "Failed to save to CustomXMLParts: " + ex.Message);
            return false;
        }
    }

    /// <summary>
    /// Loads and decompresses the session snapshot from the Office Document's CustomXMLParts.
    /// </summary>
    public static string? LoadFromCustomXmlParts(object? document, string sessionId)
    {
        if (document == null || string.IsNullOrWhiteSpace(sessionId))
            return null;

        try
        {
            dynamic doc = document;
            dynamic? xmlParts = doc.CustomXMLParts;
            if (xmlParts == null) return null;

            dynamic parts = xmlParts.SelectByNamespace(CustomXmlNamespace);
            if (parts == null) return null;

            for (int i = 1; i <= parts.Count; i++)
            {
                object? pObj = parts.Item(i);
                if (pObj == null || !PartMatchesSessionId(pObj, sessionId)) continue;

                string? xml = Convert.ToString((object?)((dynamic)pObj).XML);
                if (!string.IsNullOrEmpty(xml))
                {
                    var xdoc = XDocument.Parse(xml!);
                    var b64 = xdoc.Root?.Value;
                    if (!string.IsNullOrWhiteSpace(b64))
                    {
                        var gz = Convert.FromBase64String(b64!.Trim());
                        return DecompressGzip(gz);
                    }
                }
            }
        }
        catch (Exception ex)
        {
            DiagnosticLog.Warn("Molstar", "Failed to load from CustomXMLParts: " + ex.Message);
        }
        return null;
    }

    /// <summary>
    /// Restores a Mol* session snapshot from local cache first, falling back to the owning Office document's CustomXMLParts.
    /// </summary>
    public static string? RestoreSnapshot(object? ownerDocument, string sessionId)
    {
        var snapshotJson = LoadLocalCache(sessionId);
        if (!string.IsNullOrEmpty(snapshotJson) || ownerDocument == null)
            return snapshotJson;

        try { return LoadFromCustomXmlParts(ownerDocument, sessionId); }
        catch { return null; }
    }

    /// <summary>
    /// Shared cross-host workflow for opening the Mol* 3D viewer to insert a new structure.
    /// </summary>
    public static void ShowInsertDialog(
        string hostTitle,
        string initialPdb,
        IntPtr ownerHwnd,
        Action<MolstarForm> onApply)
    {
        using var form = MolstarForm.Rent(hostTitle, initialPdb);
        var result = DialogHelper.ShowModalDialog(form, ownerHwnd);
        if (result == System.Windows.Forms.DialogResult.OK &&
            (form.ResultImageBytes != null || form.ResultGlbBytes != null))
        {
            onApply(form);
        }
    }

    /// <summary>
    /// Shared cross-host workflow for restoring and re-editing an existing Mol* 3D shape or image.
    /// </summary>
    public static void ShowEditDialog(
        string hostTitle,
        string? altText,
        string? title,
        Func<object?> getOwnerDocument,
        IntPtr ownerHwnd,
        string notMolstarMessage,
        Action<MolstarForm, MolstarMetadata> onApply)
    {
        var meta = ParseAltText(altText, title);
        if (meta == null)
        {
            DialogHelper.ShowInfo(notMolstarMessage, ownerHwnd);
            return;
        }

        object? ownerDoc = null;
        try { ownerDoc = getOwnerDocument(); } catch { }
        var snapshotJson = RestoreSnapshot(ownerDoc, meta.Id);

        using var form = MolstarForm.Rent(hostTitle, meta.Pdb, snapshotJson);
        var result = DialogHelper.ShowModalDialog(form, ownerHwnd);
        if (result == System.Windows.Forms.DialogResult.OK &&
            (form.ResultImageBytes != null || form.ResultGlbBytes != null))
        {
            onApply(form, meta);
        }
    }

    /// <summary>
    /// Attempts to insert a Mol* 3D .glb model using the host-specific COM callback,
    /// cleanly falling back to 2D image mode when 3D models are unsupported by the host version.
    /// </summary>
    public static TShape? TryAdd3DModelShape<TShape>(
        MolstarMetadata meta,
        MolstarForm form,
        Func<string, TShape> addModel) where TShape : class
    {
        if (form.ResultMode != "3dmodel" || form.ResultGlbBytes == null || form.ResultGlbBytes.Length == 0)
            return null;

        try
        {
            return StructureMetadata.WithTempFile(form.ResultGlbBytes, $"molstar_{meta.Id}", "glb", addModel);
        }
        catch (Exception ex)
        {
            DiagnosticLog.Warn("Molstar", "3D model insertion unavailable, falling back to 2D image: " + ex.Message);
            meta.Mode = "image";
            return null;
        }
    }
}
