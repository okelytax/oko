using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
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

        [Test]
        public static void LambdaParameterSignatureExtractionAndCallBuilderPreserveOptionality()
        {
            var sigs = DefinedNameCatalog.ExtractLambdaParameterSignatures(
                "=_xlfn.LAMBDA(_xlpm.description,_xlop.invoice_date,_xlop.acquired_date,_xlop.output_mode,_xlop.compiled_rules_col,1)");
            Assert.AreEqual(5, sigs.Count);
            Assert.AreEqual("description", sigs[0].Name);
            Assert.IsFalse(sigs[0].IsOptional);
            Assert.AreEqual("invoice_date", sigs[1].Name);
            Assert.IsTrue(sigs[1].IsOptional);
            Assert.AreEqual("[output_mode]", sigs[3].DisplayName);

            // Trims trailing empty optional args while keeping middle omitted slots
            string call = DefinedNameCatalog.BuildFunctionCallFormula(
                "OKO_TR97_23_Triage",
                new[] { "A2", "", "", "\"STATUS\"", "" },
                isConstant: false);
            Assert.AreEqual("=OKO_TR97_23_Triage(A2, , , \"STATUS\")", call);

            string constCall = DefinedNameCatalog.BuildFunctionCallFormula("_THOUSANDS", new string[0], isConstant: true);
            Assert.AreEqual("=_THOUSANDS", constCall);

            var checkSpec = DefinedNameCatalog.FindByName("OKO_Check");
            Assert.AreEqual("=OKO_Check(first_amount, second_amount, [precision])", DefinedNameCatalog.FormatSignature(checkSpec));
        }

        [Test]
        public static void LambdaPackStoreVerifiesZipManifestHashesBlocksTamperingAndBuildsValidRibbonMenus()
        {
            string tempRoot = Path.Combine(Path.GetTempPath(), "oko-lambda-pack-" + Guid.NewGuid().ToString("N"));
            string dataDir = Path.Combine(tempRoot, "data");
            string stageDir = Path.Combine(tempRoot, "stage");
            Directory.CreateDirectory(dataDir);
            Directory.CreateDirectory(stageDir);

            try
            {
                string tplPath = Path.Combine(stageDir, "OKO_TR97_23_Repairs_Triage.xlsx");
                using (var fs = File.Create(tplPath))
                using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    AddXmlEntry(zip, "xl/workbook.xml", @"<?xml version=""1.0"" encoding=""UTF-8""?>
<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""
          xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">
  <sheets>
    <sheet name=""OKO_TR97_23"" sheetId=""1"" r:id=""rId1""/>
  </sheets>
  <definedNames>
    <definedName name=""OKO_TR97_23_DefaultPatterns"" comment=""Built-in regex rules"">_xlfn.LAMBDA(_xlpm.rule_index,CHOOSE(_xlpm.rule_index,&quot;repair&quot;))</definedName>
    <definedName name=""OKO_TR97_23_Triage"" comment=""TR 97/23 triage"">_xlfn.LAMBDA(_xlpm.description,_xlop.output_mode,OKO_TR97_23_DefaultPatterns(1))</definedName>
  </definedNames>
</workbook>");
                    AddXmlEntry(zip, "xl/_rels/workbook.xml.rels", @"<?xml version=""1.0"" encoding=""UTF-8""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet1.xml""/>
</Relationships>");
                    AddXmlEntry(zip, "xl/worksheets/sheet1.xml", @"<?xml version=""1.0"" encoding=""UTF-8""?><worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""><sheetData/></worksheet>");
                }

                string shaHex;
                using (var sha = SHA256.Create())
                using (var s = File.OpenRead(tplPath))
                {
                    shaHex = BitConverter.ToString(sha.ComputeHash(s)).Replace("-", string.Empty).ToLowerInvariant();
                }

                string manifestJson = @"{
  ""ProductName"": ""Okely Tax Review"",
  ""Version"": ""2027-01-02"",
  ""Model"": ""Zero-Install Single-Sheet Excel 365 Workbooks"",
  ""Files"": [
    { ""FileName"": ""OKO_TR97_23_Repairs_Triage.xlsx"", ""SizeBytes"": " + new FileInfo(tplPath).Length + @", ""Sha256"": """ + shaHex + @""" }
  ],
  ""Modules"": [
    {
      ""Id"": ""tr97-23-repairs"",
      ""Title"": ""TR 97/23 Repairs & Capital"",
      ""Category"": ""TR 97/23 Repairs"",
      ""TemplateFile"": ""OKO_TR97_23_Repairs_Triage.xlsx"",
      ""CompanionSheet"": ""OKO_TR97_23"",
      ""SupportsStandaloneMode"": true,
      ""Functions"": [
        {
          ""Name"": ""OKO_TR97_23_Triage"",
          ""Category"": ""TR 97/23 Repairs"",
          ""Description"": ""TR 97/23 repairs vs capital triage"",
          ""StandaloneCapable"": true,
          ""ExampleFormula"": ""=OKO_TR97_23_Triage(A2, \""SUMMARY\"")""
        }
      ]
    }
  ]
}";
                File.WriteAllText(Path.Combine(stageDir, "manifest.json"), manifestJson, new UTF8Encoding(false));

                string validZip = Path.Combine(tempRoot, "OkelyTaxReview-2027-01-02-templates.zip");
                ZipFile.CreateFromDirectory(stageDir, validZip);

                var packStore = new LambdaPackStore(dataDir);
                LambdaPackInstallResult ok = packStore.InstallPackFromZip(validZip);
                Assert.IsTrue(ok.Success, ok.Message);
                Assert.IsTrue(ok.Pack.Record.HashVerified);
                Assert.AreEqual(1, ok.Pack.Templates.Count);
                Assert.AreEqual(2, ok.Pack.TotalNameCount);

                var merged = DefinedNameCatalog.GetEffectivePickerNames(new CustomNameStore(dataDir), packStore);
                Assert.AreEqual(DefinedNameCatalog.PickerNames.Count + 2, merged.Count);
                var triage = merged.First(s => s.Name == "OKO_TR97_23_Triage");
                Assert.IsTrue(triage.IsFromPack);
                Assert.IsTrue(triage.HasOptionalCompanionSheet);
                Assert.AreEqual("Okely Tax Review: TR 97/23 Repairs", triage.Category);

                // Dynamic Ribbon menu XML must parse cleanly as Office 2009/07 CustomUI with unique IDs and doubled &
                string installXml = LambdaRibbonMenuBuilder.BuildInstallCatalogMenuXml(
                    merged,
                    new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "OKO_Check" });
                XDocument installDoc = XDocument.Parse(installXml);
                XNamespace cui = LambdaRibbonMenuBuilder.CustomUiNamespace;
                Assert.AreEqual(cui + "menu", installDoc.Root.Name);
                var installIds = installDoc.Descendants().Attributes("id").Select(a => a.Value).ToList();
                Assert.AreEqual(installIds.Count, installIds.Distinct(StringComparer.OrdinalIgnoreCase).Count());
                Assert.IsTrue(installDoc.Descendants(cui + "button").Any(b => (string)b.Attribute("tag") == "OKO_Check" && ((string)b.Attribute("label")).Contains("[Installed]")));
                Assert.IsTrue(installDoc.Descendants(cui + "button").Any(b => (string)b.Attribute("tag") == "OKO_TR97_23_Triage"));

                string packsXml = LambdaRibbonMenuBuilder.BuildExtensionPacksMenuXml(packStore.LoadAllPacks());
                XDocument packsDoc = XDocument.Parse(packsXml);
                Assert.IsTrue(packsXml.Contains("TR 97/23 Repairs &amp;&amp; Capital"), "Ribbon menu labels must escape & as &&.");
                Assert.IsTrue(packsDoc.Descendants(cui + "button").Any(b => ((string)b.Attribute("tag") ?? "").StartsWith("InstallTemplateWithSheet|")));
                Assert.IsTrue(packsDoc.Descendants(cui + "button").Any(b => ((string)b.Attribute("tag") ?? "").StartsWith("InstallTemplateStandalone|")));

                // Tampered SHA-256 must be rejected
                string badManifestJson = manifestJson.Replace(shaHex, new string('0', 64));
                string badStage = Path.Combine(tempRoot, "bad_stage");
                Directory.CreateDirectory(badStage);
                File.Copy(tplPath, Path.Combine(badStage, "OKO_TR97_23_Repairs_Triage.xlsx"));
                File.WriteAllText(Path.Combine(badStage, "manifest.json"), badManifestJson, new UTF8Encoding(false));
                string badZip = Path.Combine(tempRoot, "tampered.zip");
                ZipFile.CreateFromDirectory(badStage, badZip);
                LambdaPackInstallResult badRes = packStore.InstallPackFromZip(badZip);
                Assert.IsFalse(badRes.Success, "Tampered manifest SHA-256 must be rejected.");

                // Zip-slip path traversal must be rejected
                string slipZip = Path.Combine(tempRoot, "slip.zip");
                using (var fs = File.Create(slipZip))
                using (var z = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    AddXmlEntry(z, "../evil.xlsx", "payload");
                }
                LambdaPackInstallResult slipRes = packStore.InstallPackFromZip(slipZip);
                Assert.IsFalse(slipRes.Success, "Zip-slip entry must be blocked.");

                // Local folder linking works too
                var linked = packStore.LinkPackFolder(stageDir, "Linked Tax Pack");
                Assert.IsTrue(linked.Success, linked.Message);
                Assert.IsTrue(linked.Pack.Record.IsLinkedExternalFolder);
                Assert.IsTrue(packStore.RemovePack(linked.Pack.Record.PackId));
            }
            finally
            {
                try { if (Directory.Exists(tempRoot)) Directory.Delete(tempRoot, true); } catch { }
            }
        }
    }
}
