using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using OKO.Core;
using OKO.Core.Excel;
using OKO.Core.Excel.Audit;
using OKO.Core.Outlook;
using OKO.Shared;

namespace OKO.Tests
{
    public static class Wave1HardeningAndSpeedTests
    {
        [Test]
        public static void LocalPathGuardRejectsUncMixedSlashesDevicesAdsAndReservedNames()
        {
            string[] badPaths =
            {
                null,
                "",
                "   ",
                @"\\attacker\share\file.xlsx",
                @"//attacker/share/file.xlsx",
                @"\/attacker\share\file.xlsx",
                @"/\attacker/share/file.xlsx",
                @"\??\UNC\attacker\share\file.xlsx",
                @"\\?\C:\temp\file.xlsx",
                @"\\.\pipe\oko_test",
                @"C:\",
                @"C:",
                @"C:\temp\file.txt:ads",
                @"C:\temp\CON.json",
                @"C:\temp\aux\file.json",
                @"C:\temp\NUL",
                @"C:\temp\COM1.txt",
                @"C:\temp\LPT9.xlsx",
                "C:\\temp\\bad\0name.json",
                "C:\\temp\\bad\nname.json",
                @"relative\path\file.json"
            };

            foreach (string path in badPaths)
            {
                Assert.IsFalse(
                    LocalPathGuard.TryValidateLocalPath(path, rejectDriveRoot: true, checkAncestorsForReparsePoints: false, out _, out _),
                    "Expected LocalPathGuard to reject: " + (path ?? "<null>"));
            }

            string tempFile = Path.Combine(Path.GetTempPath(), "oko_guard_" + Guid.NewGuid().ToString("N") + ".txt");
            try
            {
                Assert.IsTrue(LocalPathGuard.TryValidateLocalPath(tempFile, rejectDriveRoot: true, checkAncestorsForReparsePoints: true, out string normalized, out _));
                Assert.AreEqual(Path.GetFullPath(tempFile), normalized);
                Assert.IsFalse(LocalPathGuard.TryValidateLocalPath(tempFile, out _, out _, requireExistingFile: true));

                LocalPathGuard.WriteAllTextAtomic(tempFile, "hello-guard");
                Assert.IsTrue(LocalPathGuard.TryValidateLocalPath(tempFile, out string existing, out _, requireExistingFile: true));
                Assert.AreEqual("hello-guard", LocalPathGuard.ReadAllTextBounded(existing, 1024));
            }
            finally
            {
                try { if (File.Exists(tempFile)) File.Delete(tempFile); } catch { }
            }
        }

        [Test]
        public static void M365OperatorNormalizationHandlesDeepNestingWithoutStackOverflow()
        {
            Assert.AreEqual("=@A1+B2#", ExcelFormulaReferenceParser.NormalizeM365OperatorsOutsideStrings("=_xlfn.SINGLE(A1)+_xlfn.ANCHORARRAY(B2)"));

            var sb = new StringBuilder(16000);
            sb.Append('=');
            const int depth = 1200;
            for (int i = 0; i < depth; i++) sb.Append("_xlfn.SINGLE(");
            sb.Append("A1");
            for (int i = 0; i < depth; i++) sb.Append(')');

            string normalized = ExcelFormulaReferenceParser.NormalizeM365OperatorsOutsideStrings(sb.ToString());
            Assert.NotNull(normalized);
            Assert.IsTrue(normalized.Length > 0);
        }

        [Test]
        public static void OpenXmlWorkbookReaderCapsDefinedNamesHiddenColsAndArrayPropagation()
        {
            string tempXlsx = Path.Combine(Path.GetTempPath(), "oko_cap_" + Guid.NewGuid().ToString("N") + ".xlsx");
            try
            {
                string hugeDefinedName = "=" + new string('A', 20000);
                using (var fs = File.Create(tempXlsx))
                using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    WriteZipText(zip, "[Content_Types].xml",
                        @"<?xml version=""1.0"" encoding=""UTF-8""?>
<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">
  <Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>
  <Default Extension=""xml"" ContentType=""application/xml""/>
  <Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/>
  <Override PartName=""/xl/worksheets/sheet1.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>
</Types>");
                    WriteZipText(zip, "_rels/.rels",
                        @"<?xml version=""1.0"" encoding=""UTF-8""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""xl/workbook.xml""/>
</Relationships>");
                    WriteZipText(zip, "xl/workbook.xml",
                        $@"<?xml version=""1.0"" encoding=""UTF-8""?>
<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">
  <sheets><sheet name=""Sheet1"" sheetId=""1"" r:id=""rId1""/></sheets>
  <definedNames><definedName name=""GiantName"">{hugeDefinedName}</definedName></definedNames>
</workbook>");
                    WriteZipText(zip, "xl/_rels/workbook.xml.rels",
                        @"<?xml version=""1.0"" encoding=""UTF-8""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet1.xml""/>
</Relationships>");
                    WriteZipText(zip, "xl/worksheets/sheet1.xml",
                        @"<?xml version=""1.0"" encoding=""UTF-8""?>
<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
  <cols><col min=""2"" max=""3"" hidden=""1""/></cols>
  <sheetData>
    <row r=""1"">
      <c r=""A1""><f t=""array"" ref=""A1:Z500"">SUM(1,2)</f><v>3</v></c>
      <c r=""B1""><v>42</v></c>
      <c r=""D1""><v>7</v></c>
    </row>
  </sheetData>
</worksheet>");
                }

                WorkbookSnapshot snap = OpenXmlWorkbookReader.ReadFromFile(tempXlsx, maxCellsPerSheet: 100);
                Assert.NotNull(snap);
                Assert.AreEqual(1, snap.Sheets.Count);
                Assert.AreEqual(1, snap.DefinedNames.Count);
                Assert.IsTrue(snap.DefinedNames[0].RefersTo.Length <= 16384, "Oversized definedName formula must be capped.");
                Assert.IsTrue(snap.Sheets[0].HiddenColCount == 2, "Hidden columns 2..3 must be counted via bitmap.");
                Assert.IsTrue(snap.Sheets[0].Cells.Count <= 100, "Propagated array slaves must respect maxCellsPerSheet cap.");
                Assert.IsTrue(snap.Sheets[0].TryGetCell(1, 2, out CellSnapshot b1) && b1.ValueKind == CellValueKind.Number, "Column B cell must be read.");
            }
            finally
            {
                try { if (File.Exists(tempXlsx)) File.Delete(tempXlsx); } catch { }
            }
        }

        [Test]
        public static void PromptHtmlInjectionQuarantinesUntrustedHeadAndVerifiesHtmlBoundary()
        {
            string prompt = "Review this email carefully.";
            string bid = "test-boundary-123";
            string headerHtml = PromptTemplates.BuildPromptBoundaryHeaderHtml(prompt, "Subject: Test", bid);
            string footerHtml = PromptTemplates.BuildPromptBoundaryFooterHtml(bid);

            string hostileHtml =
                "<html><head><title>Secret</title><style>body{display:none!important}</style></head>" +
                "<body><p>Email body</p></style><style>p{color:red}<div class=\"unclosed\"></body></html>";

            string injected = PromptTemplates.InjectHtmlIntoBody(hostileHtml, headerHtml, footerHtml, normalizeMetaCharsetToUtf8: true);
            Assert.IsTrue(PromptTemplates.VerifyPromptExportHtml(injected, prompt, bid), "Valid injected HTML must pass verification.");

            int headEnd = injected.IndexOf("</head>", StringComparison.OrdinalIgnoreCase);
            Assert.IsTrue(headEnd > 0);
            string headPart = injected.Substring(0, headEnd);
            Assert.DoesNotContain("display:none", headPart);
            Assert.Contains("charset=utf-8", headPart);

            // Tampering outside markers must fail HTML verification
            Assert.IsFalse(PromptTemplates.VerifyPromptExportHtml("<html><body>SMUGGLED " + injected.Substring(injected.IndexOf("<body>", StringComparison.OrdinalIgnoreCase) + 6), prompt, bid));
        }

        [Test]
        public static void ReferenceFormatterHardensFormulaTriggerSheetsUncCacheAndCloudHost()
        {
            // Formula-trigger sheet names must stay quoted even when quoteSheetName == false
            foreach (string trig in new[] { "=Calc", "+Plus", "-Minus", "@At", "|Pipe" })
            {
                string formatted = ReferenceFormatter.FormatSheetName(trig, quoteSheetName: false);
                Assert.IsTrue(formatted.StartsWith("'", StringComparison.Ordinal) && formatted.EndsWith("'", StringComparison.Ordinal),
                    "Expected formula-trigger sheet name to stay quoted: " + formatted);
            }

            // Cached UNC file:// URL must be rejected
            string uncPayload = ReferenceFormatter.BuildCommentReferencePayload(
                clipboardText: "Sheet1!A1",
                lastCopiedSheetRef: "Sheet1!A1",
                lastCopiedRangeUrl: @"file://attacker/share/model.xlsx",
                lastCopyWasRefAndLink: true);
            Assert.DoesNotContain("attacker", uncPayload);

            // Cloud host validation restricts unrelated third-party domains when activeCloudHost is known
            Assert.IsTrue(ReferenceFormatter.LooksLikeOfficeCloudLink(
                "https://contoso.sharepoint.com/sites/tax/Shared%20Documents/Model.xlsx",
                activeCloudHost: "contoso.sharepoint.com"));
            Assert.IsFalse(ReferenceFormatter.LooksLikeOfficeCloudLink(
                "https://evil.example.com/:x:/sites/phish/Model.xlsx?sourcedoc=123",
                activeCloudHost: "contoso.sharepoint.com"));
        }

        [Test]
        public static void NumericColumnAnalyzerBracketedNegativeRejectsProseNotes()
        {
            Assert.IsTrue(NumericColumnAnalyzer.IsBracketedNegative("(1,234.50)"));
            Assert.IsTrue(NumericColumnAnalyzer.IsBracketedNegative("$(100)"));
            Assert.IsTrue(NumericColumnAnalyzer.IsBracketedNegative("(0.5%)"));
            Assert.IsTrue(NumericColumnAnalyzer.IsBracketedNegative("(42)%"));
            Assert.IsTrue(NumericColumnAnalyzer.IsBracketedNegative("A$(1,200)"));

            Assert.IsFalse(NumericColumnAnalyzer.IsBracketedNegative("Note (1)"));
            Assert.IsFalse(NumericColumnAnalyzer.IsBracketedNegative("FY (2026)"));
            Assert.IsFalse(NumericColumnAnalyzer.IsBracketedNegative("See schedule (3)"));
            Assert.IsFalse(NumericColumnAnalyzer.IsBracketedNegative("Total (a)"));
        }

        [Test]
        public static void OkoDiagnosticsRingBufferCapsAt200AndFormatsReport()
        {
            OkoDiagnostics.Clear();
            for (int i = 1; i <= 250; i++)
            {
                OkoDiagnostics.LogInfo("TestArea", "Entry-" + i);
            }
            string[] snap = OkoDiagnostics.GetSnapshot();
            Assert.AreEqual(200, snap.Length);
            Assert.Contains("Entry-51", snap[0]);
            Assert.Contains("Entry-250", snap[199]);

            string report = OkoDiagnostics.FormatReport("Excel");
            Assert.Contains("OKO Diagnostics (Excel,", report);
            Assert.Contains("Entry-250", report);
            OkoDiagnostics.Clear();
        }

        [Test]
        public static void ReverseDependencyIndexMatchesUnindexedDependentTracing()
        {
            var snap = new WorkbookSnapshot { WorkbookName = "TraceTest.xlsx" };
            var s = new SheetSnapshot { Name = "Calc" };
            s.SetCell(new CellSnapshot { Row = 1, Col = 1, ValueKind = CellValueKind.Number, NumericValue = 10 }); // A1
            s.SetCell(new CellSnapshot { Row = 1, Col = 2, ValueKind = CellValueKind.Number, NumericValue = 20 }); // B1
            s.SetCell(new CellSnapshot { Row = 2, Col = 1, ValueKind = CellValueKind.Number, NumericValue = 30 }); // A2
            s.SetCell(new CellSnapshot { Row = 3, Col = 1, ValueKind = CellValueKind.Number, Formula = "=A1*2" }); // point dep
            s.SetCell(new CellSnapshot { Row = 3, Col = 2, ValueKind = CellValueKind.Number, Formula = "=SUM(A1:B1)" }); // single-row dep
            s.SetCell(new CellSnapshot { Row = 3, Col = 3, ValueKind = CellValueKind.Number, Formula = "=SUM(A1:A2)" }); // single-col dep
            s.SetCell(new CellSnapshot { Row = 3, Col = 4, ValueKind = CellValueKind.Number, Formula = "=SUM(A1:B2)" }); // multi-area dep
            snap.Sheets.Add(s);

            var unindexed = PrecedentDependentTracer.Trace(snap, "Calc", 1, 1, TraceDirection.Dependents, maxDepth: 2);
            var revIdx = PrecedentDependentTracer.BuildReverseDependencyIndex(snap);
            var indexed = PrecedentDependentTracer.Trace(snap, "Calc", 1, 1, TraceDirection.Dependents, maxDepth: 2, prebuiltReverseIndex: revIdx);

            Assert.AreEqual(4, unindexed.Children.Count);
            Assert.AreEqual(unindexed.Children.Count, indexed.Children.Count);
            for (int i = 0; i < unindexed.Children.Count; i++)
            {
                Assert.AreEqual(unindexed.Children[i].Address, indexed.Children[i].Address);
            }
        }

        private static void WriteZipText(ZipArchive zip, string entryName, string content)
        {
            var entry = zip.CreateEntry(entryName);
            using (var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false)))
            {
                writer.Write(content);
            }
        }
    }
}
