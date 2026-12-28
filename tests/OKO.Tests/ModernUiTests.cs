using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using OKO.Core;
using OKO.Core.Excel.Audit;

namespace OKO.Tests
{
    public static class ModernUiTests
    {
        [Test]
        public static void OkoSettings_DefaultsToModernUiTrue_AndPreservesDefaultForLegacyJson()
        {
            var fresh = new OkoSettings();
            Assert.IsTrue(fresh.UseModernUi, "New OkoSettings should default UseModernUi to true.");

            string tempDir = Path.Combine(Path.GetTempPath(), "OKO_ModernUiTest_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                // Simulate a pre-Modern-UI settings.json that does not contain UseModernUi
                string settingsPath = Path.Combine(tempDir, "settings.json");
                File.WriteAllText(settingsPath, "{\"ExcelShowOkoXlTab\":true,\"TimeZoneId\":\"UTC\"}");

                var store = new SettingsStore(tempDir);
                OkoSettings loaded = store.Load();
                Assert.IsTrue(loaded.UseModernUi, "Legacy settings.json omitting UseModernUi must default to true.");
                Assert.IsTrue(loaded.ExcelShowOkoXlTab, "Existing settings keys must remain intact.");

                // Explicit false round-trips cleanly
                loaded.UseModernUi = false;
                store.Save(loaded);

                OkoSettings reloaded = store.Load();
                Assert.IsFalse(reloaded.UseModernUi, "Saved UseModernUi=false must round-trip cleanly.");

                // Explicit true round-trips cleanly
                reloaded.UseModernUi = true;
                store.Save(reloaded);
                Assert.IsTrue(store.Load().UseModernUi, "Saved UseModernUi=true must round-trip cleanly.");
            }
            finally
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }
        }

        [Test]
        public static void OfficeThemeDetector_MapsAllOfficeCodesAndSystemFallbacks()
        {
            Assert.AreEqual(OfficeUiThemeMode.Light, OfficeThemeDetector.MapOfficeThemeCode(0, windowsSystemIsDark: true)); // Colorful
            Assert.AreEqual(OfficeUiThemeMode.DarkGray, OfficeThemeDetector.MapOfficeThemeCode(3, windowsSystemIsDark: false)); // Dark Gray
            Assert.AreEqual(OfficeUiThemeMode.Black, OfficeThemeDetector.MapOfficeThemeCode(4, windowsSystemIsDark: false)); // Black
            Assert.AreEqual(OfficeUiThemeMode.Light, OfficeThemeDetector.MapOfficeThemeCode(5, windowsSystemIsDark: true)); // White
            Assert.AreEqual(OfficeUiThemeMode.Light, OfficeThemeDetector.MapOfficeThemeCode(6, windowsSystemIsDark: false)); // System Light
            Assert.AreEqual(OfficeUiThemeMode.Black, OfficeThemeDetector.MapOfficeThemeCode(6, windowsSystemIsDark: true)); // System Dark
            Assert.AreEqual(OfficeUiThemeMode.Black, OfficeThemeDetector.MapOfficeThemeCode(7, windowsSystemIsDark: true)); // System Dark
            Assert.AreEqual(OfficeUiThemeMode.Light, OfficeThemeDetector.MapOfficeThemeCode(99, windowsSystemIsDark: false));
            Assert.AreEqual(OfficeUiThemeMode.Black, OfficeThemeDetector.MapOfficeThemeCode(99, windowsSystemIsDark: true));

            Assert.IsFalse(OfficeThemeDetector.IsDark(OfficeUiThemeMode.Light));
            Assert.IsTrue(OfficeThemeDetector.IsDark(OfficeUiThemeMode.DarkGray));
            Assert.IsTrue(OfficeThemeDetector.IsDark(OfficeUiThemeMode.Black));

            Assert.Contains("Light", OfficeThemeDetector.FormatThemeDisplayName(OfficeUiThemeMode.Light));
            Assert.Contains("Dark Gray", OfficeThemeDetector.FormatThemeDisplayName(OfficeUiThemeMode.DarkGray));
            Assert.Contains("Black", OfficeThemeDetector.FormatThemeDisplayName(OfficeUiThemeMode.Black));
        }

        [Test]
        public static void OfficeThemeDetector_RespectsTestOverrideDeterministically()
        {
            OfficeUiThemeMode? previous = OfficeThemeDetector.TestOverride;
            try
            {
                OfficeThemeDetector.TestOverride = OfficeUiThemeMode.Black;
                Assert.AreEqual(OfficeUiThemeMode.Black, OfficeThemeDetector.Detect());
                Assert.IsTrue(OfficeThemeDetector.IsDark());

                OfficeThemeDetector.TestOverride = OfficeUiThemeMode.DarkGray;
                Assert.AreEqual(OfficeUiThemeMode.DarkGray, OfficeThemeDetector.Detect());
                Assert.IsTrue(OfficeThemeDetector.IsDark());

                OfficeThemeDetector.TestOverride = OfficeUiThemeMode.Light;
                Assert.AreEqual(OfficeUiThemeMode.Light, OfficeThemeDetector.Detect());
                Assert.IsFalse(OfficeThemeDetector.IsDark());
            }
            finally
            {
                OfficeThemeDetector.TestOverride = previous;
            }
        }

        [Test]
        public static void OpenXmlWorkbookReader_ResolvesOfficeDocumentWhenExtendedPropertiesListedFirst()
        {
            using (var ms = new MemoryStream())
            {
                using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
                {
                    AddZipEntry(zip, "_rels/.rels",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" Target=\"docProps/app.xml\"/>" +
                        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/>" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                        "</Relationships>");
                    AddZipEntry(zip, "docProps/app.xml", "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"/>");
                    AddZipEntry(zip, "xl/workbook.xml",
                        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                        "<sheets><sheet name=\"Summary\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
                    AddZipEntry(zip, "xl/_rels/workbook.xml.rels",
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                        "</Relationships>");
                    AddZipEntry(zip, "xl/worksheets/sheet1.xml",
                        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" +
                        "<row r=\"1\"><c r=\"A1\"><f>10+20</f><v>30</v></c></row>" +
                        "</sheetData></worksheet>");
                }

                ms.Position = 0;
                WorkbookSnapshot snap = OpenXmlWorkbookReader.ReadFromStream(ms, "NativeExcel365.xlsx");
                Assert.AreEqual(1, snap.Sheets.Count, "Must resolve xl/workbook.xml instead of docProps/app.xml.");
                Assert.AreEqual("Summary", snap.Sheets[0].Name);
                Assert.IsTrue(snap.Sheets[0].TryGetCell(1, 1, out CellSnapshot a1) && a1.Formula == "=10+20");
            }
        }

        private static void AddZipEntry(ZipArchive zip, string path, string content)
        {
            var e = zip.CreateEntry(path);
            using (var sw = new StreamWriter(e.Open(), new UTF8Encoding(false)))
            {
                sw.Write(content);
            }
        }
    }
}
