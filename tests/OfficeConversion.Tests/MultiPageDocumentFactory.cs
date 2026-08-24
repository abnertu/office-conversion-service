using System.IO.Compression;
using System.Security;
using System.Text;

namespace OfficeConversion.Tests;

internal static class MultiPageDocumentFactory
{
    public static string CreateWordRtf(string directory)
    {
        var path = Path.Combine(directory, "multi-page-word.rtf");
        var document = new StringBuilder();
        document.AppendLine(@"{\rtf1\ansi\deff0");
        document.AppendLine(@"{\fonttbl{\f0 Arial;}{\f1 Microsoft JhengHei;}}");
        document.AppendLine(@"{\header\pard\qr\f0\fs18 Multi-page layout fixture\par}");
        document.AppendLine(
            @"{\footer\pard\qc\f0\fs18 Page {\field{\*\fldinst PAGE}{\fldrslt 1}} of {\field{\*\fldinst NUMPAGES}{\fldrslt 1}}\par}");
        document.AppendLine(
            @"\sectd\paperw11907\paperh16840\margl1134\margr1134\margt1134\margb1134");
        document.AppendLine(
            @"\pard\keepn\sb120\sa120\f1\fs32 Multi-page pagination baseline\par");

        for (var paragraph = 1; paragraph <= 95; paragraph++)
        {
            document.AppendLine(
                $@"\pard\sa120\f0\fs22 WP{paragraph:D3} Paragraph {paragraph:D3}: This line verifies natural pagination, line wrapping, and stable page boundaries across renderers.\par");
        }

        document.AppendLine(@"\pard\keepn\sb240\sa120\b\f0\fs28 Cross-page table\b0\par");
        for (var row = 1; row <= 45; row++)
        {
            document.AppendLine(
                $@"\trowd\trgaph108\trleft0\cellx1800\cellx9000\intbl\f0\fs20 WT{row:D2} Row {row:D2}\cell Table content used to detect rows moving between pages or being clipped during conversion.\cell\row");
        }

        document.AppendLine(@"\pard\sa120\f0\fs22 End-of-document anchor.\par}");
        File.WriteAllText(path, document.ToString(), Encoding.ASCII);
        return path;
    }

    public static string CreateExcelWorkbook(string directory)
    {
        var path = Path.Combine(directory, "multi-page-excel.xlsx");
        using var archive = ZipFile.Open(path, ZipArchiveMode.Create);

        WriteEntry(
            archive,
            "[Content_Types].xml",
            """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
              <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
              <Default Extension="xml" ContentType="application/xml"/>
              <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
              <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
              <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
            </Types>
            """);
        WriteEntry(
            archive,
            "_rels/.rels",
            """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
            </Relationships>
            """);
        WriteEntry(
            archive,
            "xl/workbook.xml",
            """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <sheets><sheet name="Report" sheetId="1" r:id="rId1"/></sheets>
              <definedNames>
                <definedName name="_xlnm.Print_Area" localSheetId="0">'Report'!$A$1:$D$220</definedName>
                <definedName name="_xlnm.Print_Titles" localSheetId="0">'Report'!$1:$1</definedName>
              </definedNames>
              <calcPr calcId="0"/>
            </workbook>
            """);
        WriteEntry(
            archive,
            "xl/_rels/workbook.xml.rels",
            """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
              <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
            </Relationships>
            """);
        WriteEntry(
            archive,
            "xl/styles.xml",
            """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <fonts count="2">
                <font><sz val="11"/><name val="Calibri"/><family val="2"/></font>
                <font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font>
              </fonts>
              <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
              <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
              <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
              <cellXfs count="2">
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
                <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
              </cellXfs>
              <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
              <dxfs count="0"/>
            </styleSheet>
            """);
        WriteEntry(archive, "xl/worksheets/sheet1.xml", CreateWorksheet());

        return path;
    }

    private static string CreateWorksheet()
    {
        var worksheet = new StringBuilder();
        worksheet.AppendLine(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        worksheet.AppendLine(
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
        worksheet.AppendLine("<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>");
        worksheet.AppendLine("<dimension ref=\"A1:D220\"/>");
        worksheet.AppendLine(
            "<sheetViews><sheetView workbookViewId=\"0\"><selection activeCell=\"A1\" sqref=\"A1\"/></sheetView></sheetViews>");
        worksheet.AppendLine("<sheetFormatPr defaultRowHeight=\"15\"/>");
        worksheet.AppendLine(
            "<cols><col min=\"1\" max=\"1\" width=\"12\" customWidth=\"1\"/><col min=\"2\" max=\"4\" width=\"24\" customWidth=\"1\"/></cols>");
        worksheet.AppendLine("<sheetData>");
        worksheet.AppendLine(
            "<row r=\"1\"><c r=\"A1\" s=\"1\" t=\"inlineStr\"><is><t>Row</t></is></c><c r=\"B1\" s=\"1\" t=\"inlineStr\"><is><t>Description</t></is></c><c r=\"C1\" s=\"1\" t=\"inlineStr\"><is><t>Category</t></is></c><c r=\"D1\" s=\"1\" t=\"inlineStr\"><is><t>Amount</t></is></c></row>");

        for (var row = 2; row <= 220; row++)
        {
            var description = SecurityElement.Escape(
                $"XR{row:D3} Multi-page row {row:D3} verifies print titles and page breaks");
            worksheet.AppendLine(
                $"<row r=\"{row}\" ht=\"15\" customHeight=\"1\"><c r=\"A{row}\" t=\"n\"><v>{row - 1}</v></c><c r=\"B{row}\" t=\"inlineStr\"><is><t>{description}</t></is></c><c r=\"C{row}\" t=\"inlineStr\"><is><t>Group {(row - 2) / 25 + 1}</t></is></c><c r=\"D{row}\" t=\"n\"><v>{row * 1.25:F2}</v></c></row>");
        }

        worksheet.AppendLine("</sheetData>");
        worksheet.AppendLine(
            "<printOptions horizontalCentered=\"1\" headings=\"0\" gridLines=\"1\"/>");
        worksheet.AppendLine(
            "<pageMargins left=\"0.4\" right=\"0.4\" top=\"0.6\" bottom=\"0.6\" header=\"0.2\" footer=\"0.2\"/>");
        worksheet.AppendLine(
            "<pageSetup paperSize=\"9\" orientation=\"portrait\" fitToWidth=\"1\" fitToHeight=\"0\"/>");
        worksheet.AppendLine(
            "<headerFooter><oddHeader>&amp;CMulti-page spreadsheet fixture</oddHeader><oddFooter>&amp;CPage &amp;P of &amp;N</oddFooter></headerFooter>");
        worksheet.AppendLine(
            "<rowBreaks count=\"3\" manualBreakCount=\"3\"><brk id=\"55\" min=\"0\" max=\"3\" man=\"1\"/><brk id=\"110\" min=\"0\" max=\"3\" man=\"1\"/><brk id=\"165\" min=\"0\" max=\"3\" man=\"1\"/></rowBreaks>");
        worksheet.AppendLine("</worksheet>");
        return worksheet.ToString();
    }

    private static void WriteEntry(
        ZipArchive archive,
        string name,
        string content)
    {
        var entry = archive.CreateEntry(name, CompressionLevel.Optimal);
        using var writer = new StreamWriter(
            entry.Open(),
            new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        writer.Write(content);
    }
}
