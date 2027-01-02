using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using OKO.Core.Excel;

namespace OKO.Tests
{
    public static class WorkbookNameImporterTests
    {
        private static MemoryStream BuildSyntheticXlsxStream()
        {
            var ms = new MemoryStream();
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
            {
                AddXmlEntry(zip, "xl/workbook.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">
  <sheets>
    <sheet name=""Guide &amp; Rules"" sheetId=""1"" r:id=""rId1""/>
    <sheet name=""O'Brien Config"" sheetId=""2"" r:id=""rId2""/>
  </sheets>
  <definedNames>
    <definedName name=""OKO_Custom_Helper"" comment=""Standalone helper"">_xlfn.LAMBDA(_xlpm.x, _xlop.mult, _xlpm.x * IF(_xlfn.ISOMITTED(_xlpm.mult), 2, _xlpm.mult))</definedName>
    <definedName name=""OKO_Custom_Main"" comment=""Uses helper and table"">_xlfn.LAMBDA(_xlpm.val, _xlfn.LET(_xlpm.h, OKO_Custom_Helper(_xlpm.val), _xlfn.XLOOKUP(_xlpm.h, tbl_Sample_Rules[Key], tbl_Sample_Rules[Outcome], ""None"")))</definedName>
    <definedName name=""OKO_Custom_SheetRef"">_xlfn.LAMBDA(_xlpm.k, 'O''Brien Config'!$A$1 &amp; _xlpm.k)</definedName>
    <definedName name=""_xlnm.Print_Area"" localSheetId=""0"">'Guide &amp; Rules'!$A$1:$D$10</definedName>
    <definedName name=""SheetLocalOnly"" localSheetId=""0"">_xlfn.LAMBDA(_xlpm.a, _xlpm.a + 1)</definedName>
    <definedName name=""HiddenInternal"" hidden=""1"">_xlfn.LAMBDA(_xlpm.a, _xlpm.a)</definedName>
    <definedName name=""BrokenRef"">#REF!</definedName>
    <definedName name=""ExternalLinkName"">[1]Sheet1!$A$1</definedName>
    <definedName name=""ExternalNamedBook"">'[OtherBook.xlsx]Sheet1'!$A$1</definedName>
  </definedNames>
</workbook>");

                AddXmlEntry(zip, "xl/_rels/workbook.xml.rels", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet1.xml""/>
  <Relationship Id=""rId2"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet2.xml""/>
</Relationships>");

                AddXmlEntry(zip, "xl/worksheets/sheet1.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""><sheetData/></worksheet>");

                AddXmlEntry(zip, "xl/worksheets/_rels/sheet1.xml.rels", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"" Target=""../tables/table1.xml""/>
</Relationships>");

                AddXmlEntry(zip, "xl/tables/table1.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<table xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" id=""1"" name=""tbl_Sample_Rules"" displayName=""tbl_Sample_Rules"" ref=""A1:B3""/>");

                AddXmlEntry(zip, "xl/worksheets/sheet2.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""><sheetData/></worksheet>");
            }
            ms.Position = 0;
            return ms;
        }

        private static void AddXmlEntry(ZipArchive zip, string path, string content)
        {
            var entry = zip.CreateEntry(path);
            using (var sw = new StreamWriter(entry.Open(), new UTF8Encoding(false)))
            {
                sw.Write(content);
            }
        }

        [Test]
        public static void ScanArchiveDiscoversLambdasStripsPrefixesDetectsDependenciesAndFiltersUnsafeNames()
        {
            using (var ms = BuildSyntheticXlsxStream())
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Read, leaveOpen: false))
            {
                WorkbookNameScanResult scan = WorkbookNameImporter.ScanArchive(zip, "Sample.xlsx", "Sample.xlsx");

                Assert.AreEqual(2, scan.SheetNames.Count);
                Assert.IsTrue(scan.TableToSheetMap.ContainsKey("tbl_Sample_Rules"));
                Assert.AreEqual("Guide & Rules", scan.TableToSheetMap["tbl_Sample_Rules"]);

                // Only the 3 safe workbook-scoped names should be returned; 6 system/local/hidden/broken/external names skipped
                Assert.AreEqual(3, scan.Names.Count);
                Assert.AreEqual(6, scan.SkippedCount);

                var helper = scan.Names.First(n => n.Name == "OKO_Custom_Helper");
                Assert.IsTrue(helper.IsLambda);
                Assert.DoesNotContain("_xlfn.", helper.Formula);
                Assert.DoesNotContain("_xlpm.", helper.Formula);
                Assert.DoesNotContain("_xlop.", helper.Formula);
                Assert.Contains("[mult]", helper.Formula);
                Assert.IsTrue(helper.Formula.StartsWith("=LAMBDA(", StringComparison.OrdinalIgnoreCase));
                Assert.IsFalse(helper.RequiresCompanionSheet);
                Assert.AreEqual(0, helper.Dependencies.Length);

                var main = scan.Names.First(n => n.Name == "OKO_Custom_Main");
                Assert.IsTrue(main.IsLambda);
                Assert.DoesNotContain("_xlfn.", main.Formula);
                Assert.DoesNotContain("_xlpm.", main.Formula);
                Assert.Contains("tbl_Sample_Rules[[#Data],[Key]]", main.Formula);
                Assert.IsTrue(main.Dependencies.Contains("OKO_Custom_Helper", StringComparer.OrdinalIgnoreCase));
                Assert.IsTrue(main.ReferencedTables.Contains("tbl_Sample_Rules", StringComparer.OrdinalIgnoreCase));
                Assert.IsTrue(main.ReferencedSheets.Contains("Guide & Rules", StringComparer.OrdinalIgnoreCase));
                Assert.IsTrue(main.RequiresCompanionSheet);

                var sheetRef = scan.Names.First(n => n.Name == "OKO_Custom_SheetRef");
                Assert.IsTrue(sheetRef.RequiresCompanionSheet);
                Assert.IsTrue(sheetRef.ReferencedSheets.Contains("O'Brien Config", StringComparer.OrdinalIgnoreCase));

                // Dependency ordering places helper before main
                var ordered = WorkbookNameImporter.ResolveImportOrder(new[] { "OKO_Custom_Main" }, scan.Names);
                Assert.AreEqual(2, ordered.Count);
                Assert.AreEqual("OKO_Custom_Helper", ordered[0].Name);
                Assert.AreEqual("OKO_Custom_Main", ordered[1].Name);

                // Dependent lookup locks helper when main is selected
                var dependents = WorkbookNameImporter.FindSelectedDependents("OKO_Custom_Helper", new[] { "OKO_Custom_Helper", "OKO_Custom_Main" }, scan.Names);
                Assert.AreEqual(1, dependents.Count);
                Assert.AreEqual("OKO_Custom_Main", dependents[0]);

                var requiredSheets = WorkbookNameImporter.ResolveRequiredSheets(ordered);
                Assert.AreEqual(1, requiredSheets.Count);
                Assert.AreEqual("Guide & Rules", requiredSheets[0]);
            }
        }

        [Test]
        public static void ScanOpenXmlFileValidatesPathAndReadsDiskWorkbook()
        {
            bool rejectedUnc = false;
            try { WorkbookNameImporter.ScanOpenXmlFile(@"\\server\share\book.xlsx"); }
            catch (ArgumentException) { rejectedUnc = true; }
            Assert.IsTrue(rejectedUnc, "UNC path must be rejected.");

            bool rejectedExt = false;
            try { WorkbookNameImporter.ScanOpenXmlFile(Path.Combine(Path.GetTempPath(), "not-a-book.xlsb")); }
            catch (ArgumentException) { rejectedExt = true; }
            Assert.IsTrue(rejectedExt, "Non-.xlsx/.xlsm extension must be rejected.");

            string tempXlsx = Path.Combine(Path.GetTempPath(), "oko-import-unit-" + Guid.NewGuid().ToString("N") + ".xlsx");
            try
            {
                using (var ms = BuildSyntheticXlsxStream())
                {
                    File.WriteAllBytes(tempXlsx, ms.ToArray());
                }
                WorkbookNameScanResult scan = WorkbookNameImporter.ScanOpenXmlFile(tempXlsx);
                Assert.AreEqual(3, scan.Names.Count);
                Assert.AreEqual(Path.GetFileName(tempXlsx), scan.SourceDisplayName);
            }
            finally
            {
                try { if (File.Exists(tempXlsx)) File.Delete(tempXlsx); } catch { }
            }
        }

        [Test]
        public static void CustomNameStorePersistsAtomicallyBlocksCoreShadowingAndIntegratesWithCatalog()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "oko-custom-store-" + Guid.NewGuid().ToString("N"));
            try
            {
                var store = new CustomNameStore(tempDir);
                Assert.AreEqual(0, store.LoadAll().Count);

                int saved = store.UpsertNames(new[]
                {
                    new CustomDefinedNameEntry
                    {
                        Name = "OKO_SafeDivide", // Built-in core name: must be ignored so it cannot shadow core library
                        Formula = "=LAMBDA(a,b,0)",
                        SourceWorkbook = "AttemptedShadow.xlsx"
                    },
                    new CustomDefinedNameEntry
                    {
                        Name = "OKO_User_Base",
                        Category = "Imported",
                        Description = "Base helper",
                        Formula = "=LAMBDA(x, x + 10)",
                        SourceWorkbook = "Pack.xlsx"
                    },
                    new CustomDefinedNameEntry
                    {
                        Name = "OKO_User_Derived",
                        Category = "Imported",
                        Description = "Calls base helper",
                        Formula = "=LAMBDA(x, OKO_User_Base(x) * 2)",
                        Dependencies = new[] { "OKO_User_Base" },
                        SourceWorkbook = "Pack.xlsx"
                    }
                });

                Assert.AreEqual(2, saved, "Core name shadow must be skipped, saving only 2 custom names.");
                var loadedSpecs = store.LoadAsDefinedNameSpecs();
                Assert.AreEqual(2, loadedSpecs.Count);
                Assert.IsTrue(loadedSpecs.All(s => s.IsImportedCustom));

                // Effective picker merges core + custom specs without shadowing
                var pickerNames = DefinedNameCatalog.GetEffectivePickerNames(store);
                Assert.AreEqual(DefinedNameCatalog.PickerNames.Count + 2, pickerNames.Count);
                Assert.IsTrue(DefinedNameCatalog.IsCustomLibraryName("OKO_User_Derived", store));
                Assert.IsFalse(DefinedNameCatalog.IsCustomLibraryName("OKO_SafeDivide", store));

                // Dependency resolution & locking work across custom specs
                var installOrder = DefinedNameCatalog.ResolveInstallOrder(new[] { "OKO_User_Derived" }, loadedSpecs);
                Assert.AreEqual(2, installOrder.Count);
                Assert.AreEqual("OKO_User_Base", installOrder[0].Name);
                Assert.AreEqual("OKO_User_Derived", installOrder[1].Name);

                var lockedBy = DefinedNameCatalog.FindSelectedDependents("OKO_User_Base", new[] { "OKO_User_Base", "OKO_User_Derived" }, loadedSpecs);
                Assert.AreEqual(1, lockedBy.Count);
                Assert.AreEqual("OKO_User_Derived", lockedBy[0]);

                // Remove one custom name
                int removed = store.RemoveNames(new[] { "OKO_User_Derived" });
                Assert.AreEqual(1, removed);
                Assert.AreEqual(1, store.LoadAll().Count);
            }
            finally
            {
                try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
            }
        }
    }
}
