using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using ExcelDna.Integration;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Images;

internal static class NativeImageWorkbook
{
    private static readonly byte[] TemplateBytes = LoadTemplateBytes();

    private static byte[] LoadTemplateBytes()
    {
        using var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("Smiles2Img.NativeImageTemplate.xlsx")!;
        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        return ms.ToArray();
    }

    /// <summary>
    /// Builds an authentic Excel 365/2024+ OpenXML RichValue workbook containing N in-cell PNG images
    /// placed in Sheet1!A1:A{N}, using uncompressed PNG storage to eliminate wasted deflate work.
    /// </summary>
    internal static byte[] BuildBatchWorkbookBytes(IReadOnlyList<byte[]> pngs)
    {
        if (pngs == null || pngs.Count == 0)
            throw new ArgumentException("At least one PNG is required.", nameof(pngs));

        using var ms = new MemoryStream(TemplateBytes.Length + pngs.Count * 16384);
        ms.Write(TemplateBytes, 0, TemplateBytes.Length);
        ms.Position = 0;

        using (var archive = new ZipArchive(ms, ZipArchiveMode.Update, leaveOpen: true))
        {
            if (pngs.Count == 1)
            {
                archive.GetEntry("xl/media/image1.png")?.Delete();
                var singleEntry = archive.CreateEntry("xl/media/image1.png", CompressionLevel.NoCompression);
                using var s = singleEntry.Open();
                s.Write(pngs[0], 0, pngs[0].Length);
            }
            else
            {
                int n = pngs.Count;
                archive.GetEntry("xl/media/image1.png")?.Delete();
                for (int i = 0; i < n; i++)
                {
                    var imgEntry = archive.CreateEntry($"xl/media/image{i + 1}.png", CompressionLevel.NoCompression);
                    using var imgStream = imgEntry.Open();
                    imgStream.Write(pngs[i], 0, pngs[i].Length);
                }

                ReplaceTextEntry(archive, "xl/richData/_rels/richValueRel.xml.rels", BuildRichValueRelsXml(n));
                ReplaceTextEntry(archive, "xl/richData/richValueRel.xml", BuildRichValueRelXml(n));
                ReplaceTextEntry(archive, "xl/richData/rdrichvalue.xml", BuildRdRichValueXml(n));
                ReplaceTextEntry(archive, "xl/metadata.xml", BuildMetadataXml(n));
                ReplaceTextEntry(archive, "xl/worksheets/sheet1.xml", BuildSheet1Xml(n));
            }
        }

        return ms.ToArray();
    }

    private static void ReplaceTextEntry(ZipArchive archive, string entryPath, string xmlContent)
    {
        archive.GetEntry(entryPath)?.Delete();
        var entry = archive.CreateEntry(entryPath, CompressionLevel.Fastest);
        using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        writer.Write(xmlContent);
    }

    private static string BuildRichValueRelsXml(int count)
    {
        var sb = new StringBuilder(160 + count * 115);
        sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        sb.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
        for (int i = 1; i <= count; i++)
        {
            sb.Append("<Relationship Id=\"rId").Append(i.ToString(CultureInfo.InvariantCulture))
              .Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image")
              .Append(i.ToString(CultureInfo.InvariantCulture)).Append(".png\"/>");
        }
        sb.Append("</Relationships>");
        return sb.ToString();
    }

    private static string BuildRichValueRelXml(int count)
    {
        var sb = new StringBuilder(220 + count * 22);
        sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        sb.Append("<richValueRels xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
        for (int i = 1; i <= count; i++)
            sb.Append("<rel r:id=\"rId").Append(i.ToString(CultureInfo.InvariantCulture)).Append("\"/>");
        sb.Append("</richValueRels>");
        return sb.ToString();
    }

    private static string BuildRdRichValueXml(int count)
    {
        var sb = new StringBuilder(160 + count * 34);
        sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        sb.Append("<rvData xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata\" count=\"")
          .Append(count.ToString(CultureInfo.InvariantCulture)).Append("\">");
        for (int i = 0; i < count; i++)
            sb.Append("<rv s=\"0\"><v>").Append(i.ToString(CultureInfo.InvariantCulture)).Append("</v><v>5</v></rv>");
        sb.Append("</rvData>");
        return sb.ToString();
    }

    private static string BuildMetadataXml(int count)
    {
        var countStr = count.ToString(CultureInfo.InvariantCulture);
        var sb = new StringBuilder(512 + count * 125);
        sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        sb.Append("<metadata xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:xlrd=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata\">");
        sb.Append("<metadataTypes count=\"1\"><metadataType name=\"XLRICHVALUE\" minSupportedVersion=\"120000\" copy=\"1\" pasteAll=\"1\" pasteValues=\"1\" merge=\"1\" splitFirst=\"1\" rowColShift=\"1\" clearFormats=\"1\" clearComments=\"1\" assign=\"1\" coerce=\"1\"/></metadataTypes>");
        sb.Append("<futureMetadata name=\"XLRICHVALUE\" count=\"").Append(countStr).Append("\">");
        for (int i = 0; i < count; i++)
        {
            sb.Append("<bk><extLst><ext uri=\"{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}\"><xlrd:rvb i=\"")
              .Append(i.ToString(CultureInfo.InvariantCulture)).Append("\"/></ext></extLst></bk>");
        }
        sb.Append("</futureMetadata><valueMetadata count=\"").Append(countStr).Append("\">");
        for (int i = 0; i < count; i++)
            sb.Append("<bk><rc t=\"1\" v=\"").Append(i.ToString(CultureInfo.InvariantCulture)).Append("\"/></bk>");
        sb.Append("</valueMetadata></metadata>");
        return sb.ToString();
    }

    private static string BuildSheet1Xml(int count)
    {
        var countStr = count.ToString(CultureInfo.InvariantCulture);
        var sb = new StringBuilder(700 + count * 84);
        sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        sb.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"x14ac xr xr2 xr3\" xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\" xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\" xmlns:xr2=\"http://schemas.microsoft.com/office/spreadsheetml/2015/revision2\" xmlns:xr3=\"http://schemas.microsoft.com/office/spreadsheetml/2016/revision3\" xr:uid=\"{BE2C774D-B261-4020-9834-50D4BBFCCB54}\">");
        sb.Append("<dimension ref=\"A1:A").Append(countStr).Append("\"/>");
        sb.Append("<sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\"/></sheetViews>");
        sb.Append("<sheetFormatPr defaultRowHeight=\"16.5\" x14ac:dyDescent=\"0.3\"/>");
        sb.Append("<sheetData>");
        for (int i = 1; i <= count; i++)
        {
            var idx = i.ToString(CultureInfo.InvariantCulture);
            sb.Append("<row r=\"").Append(idx).Append("\" spans=\"1:1\" x14ac:dyDescent=\"0.3\">")
              .Append("<c r=\"A").Append(idx).Append("\" t=\"e\" vm=\"").Append(idx).Append("\"><v>#VALUE!</v></c></row>");
        }
        sb.Append("</sheetData>");
        sb.Append("<phoneticPr fontId=\"1\" type=\"noConversion\"/>");
        sb.Append("<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>");
        sb.Append("</worksheet>");
        return sb.ToString();
    }

    // An Excel-created single-cell rich-image package. Importing an existing rich
    // value avoids the asynchronous UI conversion performed by PlacePictureInCell.
    internal static void CopyTo(MSExcel.Range destination, byte[] png)
        => CopyBatchTo(destination, [png]);

    /// <summary>
    /// Copies N rich-value PNGs into destination range (starting at destination's top-left cell)
    /// using a single temporary workbook open/copy/close COM round-trip.
    /// </summary>
    internal static void CopyBatchTo(MSExcel.Range destinationTopLeft, IReadOnlyList<byte[]> pngs)
    {
        if (pngs == null || pngs.Count == 0) return;

        var path = Path.Combine(Path.GetTempPath(), "smiles2img-native-" + Guid.NewGuid().ToString("N") + ".xlsx");
        MSExcel.Workbook? source = null;
        MSExcel.Worksheet? sourceSheet = null;
        MSExcel.Range? sourceRange = null;
        try
        {
            var workbookBytes = BuildBatchWorkbookBytes(pngs);
            File.WriteAllBytes(path, workbookBytes);

            var application = (MSExcel.Application)ExcelDnaUtil.Application;
            source = application.Workbooks.Open(path, UpdateLinks: 0, ReadOnly: true, AddToMru: false);
            sourceSheet = (MSExcel.Worksheet)source.Worksheets.Item[1];
            sourceRange = pngs.Count == 1
                ? sourceSheet.Range["A1"]
                : sourceSheet.Range[$"A1:A{pngs.Count}"];
            sourceRange.Copy(Destination: destinationTopLeft);
            application.CutCopyMode = 0;
        }
        finally
        {
            if (sourceRange != null) { try { Marshal.ReleaseComObject(sourceRange); } catch { } }
            if (sourceSheet != null) { try { Marshal.ReleaseComObject(sourceSheet); } catch { } }
            try { source?.Close(SaveChanges: false); } catch { }
            if (source != null) { try { Marshal.ReleaseComObject(source); } catch { } }
            if (File.Exists(path)) { try { File.Delete(path); } catch { } }
        }
    }
}
