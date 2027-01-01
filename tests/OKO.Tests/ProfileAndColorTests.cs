using System;
using System.Drawing;
using OKO.Core;

namespace OKO.Tests
{
    public static class ProfileAndColorTests
    {
        [Test]
        public static void NeutralPaletteValidatesAndCoversAllNineSwatches()
        {
            var pal = ColorPalette.CreateNeutralDefault();
            Assert.AreEqual(0, pal.Validate().Count);
            foreach (SwatchKind kind in Enum.GetValues(typeof(SwatchKind)))
            {
                Color c = pal.GetColor(kind);
                int ole = ColorPalette.ToOleColor(c);
                Color roundTrip = ColorPalette.FromOleColor(ole);
                Assert.AreEqual(c.R, roundTrip.R);
                Assert.AreEqual(c.G, roundTrip.G);
                Assert.AreEqual(c.B, roundTrip.B);
            }
        }

        [Test]
        public static void PerceptualLuma145ContrastChoosesPaperOrPrimary()
        {
            var pal = ColorPalette.CreateNeutralDefault();
            // Dark fill (luma < 145) -> Paper (#FFFFFF)
            var darkResult = pal.ResolveApplication(SwatchKind.Primary, applyText: true, applyFill: true);
            Assert.IsTrue(darkResult.Applied);
            Assert.IsTrue(ColorPalette.PerceptualLuma(darkResult.FillColor.Value) < 145.0);
            Assert.AreEqual(Color.FromArgb(255, 255, 255), darkResult.TextColor.Value);

            // Light fill (luma >= 145) -> Primary
            var lightResult = pal.ResolveApplication(SwatchKind.Highlight, applyText: true, applyFill: true);
            Assert.IsTrue(lightResult.Applied);
            Assert.IsTrue(ColorPalette.PerceptualLuma(lightResult.FillColor.Value) >= 145.0);
            Assert.AreEqual(pal.GetColor(SwatchKind.Primary), lightResult.TextColor.Value);
        }

        [Test]
        public static void IndependentTextFillModesAndBothOffHandledCorrectly()
        {
            var pal = ColorPalette.CreateNeutralDefault();

            var neither = pal.ResolveApplication(SwatchKind.Accent, applyText: false, applyFill: false);
            Assert.IsFalse(neither.Applied);
            Assert.Contains("Text", neither.Message);

            var fillOnly = pal.ResolveApplication(SwatchKind.Accent, applyText: false, applyFill: true);
            Assert.IsTrue(fillOnly.Applied);
            Assert.IsTrue(fillOnly.FillColor.HasValue);
            Assert.IsFalse(fillOnly.TextColor.HasValue);

            var textOnly = pal.ResolveApplication(SwatchKind.Positive, applyText: true, applyFill: false);
            Assert.IsTrue(textOnly.Applied);
            Assert.IsTrue(textOnly.TextColor.HasValue);
            Assert.IsFalse(textOnly.FillColor.HasValue);
        }

        [Test]
        public static void ValidAndInvalidExternalProfileJsonHandledSafely()
        {
            string validJson = @"{
                ""label"": ""Neutral Team Profile"",
                ""defaultCurrencySymbol"": ""£"",
                ""preferredFontFamily"": ""Segoe UI"",
                ""preferredBodyFontSizePt"": 10,
                ""palette"": { ""primary"": ""#123456"", ""accent"": ""#234567"" },
                ""bulletPreset"": { ""marginToBulletCm"": 0.25, ""bulletToTextCm"": 0.35 }
            }";
            var valid = ProfileConfig.ParseJson(validJson);
            Assert.IsTrue(valid.IsExternalProfileLoaded);
            Assert.IsTrue(valid.HasValidBulletPreset);
            Assert.AreEqual("£", valid.DefaultCurrencySymbol);
            Assert.AreEqual("#123456", valid.Palette.Primary);
            Assert.AreNear(0.25, valid.BulletPreset.MarginToBulletCm);

            string invalidJson = @"{
                ""palette"": { ""primary"": ""not-a-color"" },
                ""bulletPreset"": { ""marginToBulletCm"": -0.5, ""bulletToTextCm"": 0.1 }
            }";
            var invalid = ProfileConfig.ParseJson(invalidJson);
            Assert.IsFalse(invalid.IsExternalProfileLoaded);
            Assert.IsFalse(invalid.HasBrandProfile);
            Assert.IsFalse(invalid.HasValidBulletPreset);
            Assert.IsTrue(invalid.ValidationErrors.Count >= 2);
            Assert.AreEqual("#1E3A5F", invalid.Palette.Primary);
            Assert.IsFalse(ProfileConfig.CreateDefault().HasBrandProfile);
        }

        [Test]
        public static void OfficeProfileIniRequiresSchema1ParsesAllKeysAndFallsBackPerKey()
        {
            string validIni = @"
Schema=1
ProfileLabel=Custom Theme
Label.primary=Navy
Label.accent=Steel
Colour.primary=112233
Colour.accent=#445566
Colour.positive=008000
Colour.negative=CC0000
Colour.paper=FAFAFA
Colour.inputfill=DDEEFF
Colour.modelinput=0033AA
Colour.referenceLink=225588
ModelBackupMarker=CustomBackupMarker
BulletFont=Symbol
BulletIndentCm=0.50
MailFont=Calibri
MailFontSize=10
TableHeader=112233
TableHeaderText=FFFFFF
TableGrid=CCCCCC
ApprovalGreeting=Hello team
";
            var parsed = ProfileConfig.ParseIni(validIni);
            Assert.IsTrue(parsed.HasBrandProfile);
            Assert.IsTrue(parsed.HasValidExcelQuickStyles);
            Assert.IsTrue(parsed.HasValidBulletPreset);
            Assert.AreEqual("Custom Theme", parsed.Label);
            Assert.AreEqual("Navy", parsed.GetSwatchLabel(SwatchKind.Primary));
            Assert.AreEqual("#112233", parsed.Palette.Primary);
            Assert.AreEqual("#445566", parsed.Palette.Accent);
            Assert.AreEqual("#FAFAFA", parsed.PaperHex);
            Assert.AreEqual("#DDEEFF", parsed.InputFillHex);
            Assert.AreEqual("#0033AA", parsed.ModelInputHex);
            Assert.AreEqual("#225588", parsed.ReferenceLinkHex);
            Assert.AreEqual("CustomBackupMarker", parsed.ModelBackupMarker);
            Assert.AreEqual("Symbol", parsed.BulletFont);
            Assert.AreNear(0.50, parsed.GetEffectiveBulletPreset(clampOutlookRange: true).BulletToTextCm);
            Assert.AreEqual(10, parsed.GetOutlookMailFontSizePt());
            Assert.AreEqual("Hello team", parsed.ApprovalGreeting);
            Assert.AreEqual("[OKO-DO-NOT-SEND-GUARD]", parsed.ApprovalBccPlaceholder);

            // Q3: Invalid optional keys fall back individually without disabling valid Schema=1 profile
            var partialFallback = ProfileConfig.ParseIni("Schema=1\r\nColour.primary=ZZZZZZ\r\nMailFontSize=10.5\r\nBulletIndentCm=9.5\r\n");
            Assert.IsTrue(partialFallback.HasBrandProfile);
            Assert.AreEqual("#1E3A5F", partialFallback.Palette.Primary); // default fallback
            Assert.AreEqual(11, partialFallback.GetOutlookMailFontSizePt()); // non-integer falls back to 11
            Assert.AreNear(0.0, partialFallback.GetEffectiveBulletPreset(clampOutlookRange: true).BulletToTextCm); // >5 cm falls back to 0 in Outlook

            // Missing or wrong Schema leaves profile empty
            Assert.IsFalse(ProfileConfig.ParseIni("ProfileLabel=NoSchema\r\nColour.primary=112233\r\n").HasBrandProfile);
            Assert.IsFalse(ProfileConfig.ParseIni("Schema=99\r\nProfileLabel=Bad\r\n").HasBrandProfile);

            // Q6: Default settings check
            var defaults = new OkoSettings();
            Assert.IsTrue(defaults.ExcelWrapText);
            Assert.IsFalse(defaults.ExcelZuluUtc);
            Assert.IsFalse(defaults.ExcelReplaceMatchingFormats);
            Assert.IsFalse(defaults.ExcelReplaceAllSheets);
            Assert.IsFalse(defaults.OutlookZuluUtc);
        }

        [Test]
        public static void ProfileJsonSupportsModelColoursCaseInsensitiveKeysAliasesAndRejectsInvalidHex()
        {
            string richJson = @"{
                ""Label"": ""Executive Theme"",
                ""PreferredFontFamily"": ""Aptos"",
                ""preferredBodyFontSizePt"": 10,
                ""Palette"": {
                    ""Primary"": ""102030"",
                    ""Accent"": ""#204060"",
                    ""AccentDark"": ""#0A1520"",
                    ""AccentLight"": ""#E8F0F8"",
                    ""Bright"": ""#008080"",
                    ""Paper"": ""#FFFFFF""
                },
                ""swatchLabels"": {
                    ""primary"": ""Deep Navy"",
                    ""bright"": ""Teal""
                },
                ""tableHeaderHex"": ""#102030"",
                ""tableHeaderTextHex"": ""#FFFFFF"",
                ""tableGridHex"": ""#D0D7DE"",
                ""approvalGreeting"": ""Hello"",
                ""approvalColorHex"": ""#204060"",
                ""approvalBccPlaceholder"": """",
                ""bulletIndentCm"": 0.45,
                ""modelColours"": {
                    ""modelMuted"": ""#556677"",
                    ""inputFill"": ""#EEF4FF"",
                    ""positiveFill"": ""#E6F9EE"",
                    ""importFill"": ""#ECFEFF"",
                    ""exportFill"": ""#D1FAE5"",
                    ""calcFill"": ""#F9FAFB"",
                    ""neutralFill"": ""#FEFCE8"",
                    ""negativeFill"": ""#FEF2F2"",
                    ""negativeInk"": ""#B91C1C"",
                    ""modelNeutral"": ""#92400E"",
                    ""modelLink"": ""#166534"",
                    ""modelInput"": ""#1E40AF"",
                    ""referenceLink"": ""#1D4ED8""
                }
            }";

            var parsed = ProfileConfig.ParseJson(richJson);
            Assert.IsTrue(parsed.HasBrandProfile);
            Assert.IsTrue(parsed.HasValidExcelQuickStyles);
            Assert.IsTrue(parsed.HasValidBulletPreset);
            Assert.AreEqual("Executive Theme", parsed.Label);
            Assert.AreEqual("Aptos", parsed.PreferredFontFamily);
            Assert.AreEqual(10, parsed.GetOutlookMailFontSizePt());
            Assert.AreEqual("#102030", parsed.Palette.Primary);
            Assert.AreEqual("#0A1520", parsed.Palette.DarkAccent);
            Assert.AreEqual("#E8F0F8", parsed.Palette.LightAccent);
            Assert.AreEqual("#008080", parsed.Palette.BrightAccent);
            Assert.AreEqual("Deep Navy", parsed.GetSwatchLabel(SwatchKind.Primary));
            Assert.AreEqual("Teal", parsed.GetSwatchLabel(SwatchKind.BrightAccent));
            Assert.AreEqual("#204060", parsed.ApprovalColourHex);
            Assert.AreEqual("[OKO-DO-NOT-SEND-GUARD]", parsed.ApprovalBccPlaceholder);
            Assert.AreNear(0.45, parsed.GetEffectiveBulletPreset(clampOutlookRange: true).BulletToTextCm);
            Assert.AreEqual("#556677", parsed.ModelMutedHex);
            Assert.AreEqual("#EEF4FF", parsed.InputFillHex);
            Assert.AreEqual("#1E40AF", parsed.ModelInputHex);
            Assert.AreEqual("#1D4ED8", parsed.ReferenceLinkHex);

            // US spelling modelColors + invalid hex fails closed
            var badModel = ProfileConfig.ParseJson(@"{ ""modelColors"": { ""inputFill"": ""not-hex"" } }");
            Assert.IsFalse(badModel.HasBrandProfile);
            Assert.IsTrue(badModel.ValidationErrors.Count >= 1);
            Assert.AreEqual("#EFF6FF", badModel.InputFillHex);

            // Whole-number font size (6..72), 0..5 cm bullet geometry, and nested bulletPreset.marginToBulletCm + bulletFont
            var badFont = ProfileConfig.ParseJson(@"{ ""preferredBodyFontSizePt"": 10.5 }");
            Assert.IsFalse(badFont.HasBrandProfile);
            var badBullet = ProfileConfig.ParseJson(@"{ ""bulletPreset"": { ""marginToBulletCm"": 0.0, ""bulletToTextCm"": 6.5 } }");
            Assert.IsFalse(badBullet.HasBrandProfile);
            var nestedBullet = ProfileConfig.ParseJson(@"{ ""bulletFont"": ""Calibri"", ""bulletPreset"": { ""marginToBulletCm"": 0.25, ""bulletToTextCm"": 0.40, ""bulletFont"": ""Wingdings"" } }");
            Assert.IsTrue(nestedBullet.HasBrandProfile);
            var effPreset = nestedBullet.GetEffectiveBulletPreset(clampOutlookRange: true);
            Assert.AreNear(0.25, effPreset.MarginToBulletCm);
            Assert.AreNear(0.40, effPreset.BulletToTextCm);
            Assert.AreEqual("Wingdings", effPreset.BulletFont);
        }

        [Test]
        public static void BrightBrandColoursAreDarkenedToMeetWcagAccessibilityOnAllModelStyles()
        {
            var brightProfile = ProfileConfig.ParseJson(@"{
                ""label"": ""Bright Green Brand"",
                ""palette"": {
                    ""primary"": ""#0F2942"",
                    ""accent"": ""#00FF41"",
                    ""highlight"": ""#FFFF66"",
                    ""positive"": ""#39FF14"",
                    ""negative"": ""#FF5555"",
                    ""ink"": ""#111827"",
                    ""paper"": ""#FFFFFF""
                },
                ""modelColours"": {
                    ""importFill"": ""#F0FDFA"",
                    ""positiveFill"": ""#DCFCE7"",
                    ""modelLink"": ""#00EE55""
                }
            }");
            Assert.IsTrue(brightProfile.HasBrandProfile);

            Color paper = Color.White;
            foreach (var def in OKO.Core.Excel.ModelStyleCatalog.All)
            {
                Color bg = def.ResolveFillColor(brightProfile) ?? paper;
                Color fg = def.ResolveFontColor(brightProfile);
                double textRatio = ColorPalette.ContrastRatio(fg, bg);
                Assert.IsTrue(textRatio >= 4.5, $"{def.CompactName} font contrast {textRatio:F2} < 4.5");

                if (def.LeftBorder != OKO.Core.Excel.BorderEdgeStyle.None ||
                    def.TopBorder != OKO.Core.Excel.BorderEdgeStyle.None ||
                    def.BottomBorder != OKO.Core.Excel.BorderEdgeStyle.None ||
                    def.RightBorder != OKO.Core.Excel.BorderEdgeStyle.None)
                {
                    Color border = def.ResolveBorderColor(brightProfile);
                    double borderFillRatio = ColorPalette.ContrastRatio(border, bg);
                    double borderPaperRatio = ColorPalette.ContrastRatio(border, paper);
                    Assert.IsTrue(borderFillRatio >= 3.0 && borderPaperRatio >= 3.0,
                        $"{def.CompactName} border contrast ({borderFillRatio:F2}/{borderPaperRatio:F2}) < 3.0");
                }
            }

            // _Check Cell and _Import must preserve green hue while darkening bright neon green
            var checkCell = OKO.Core.Excel.ModelStyleCatalog.FindByRoleKey("CheckCell");
            Color checkFg = checkCell.ResolveFontColor(brightProfile);
            Assert.IsTrue(checkFg.G > checkFg.R && checkFg.G > checkFg.B && checkFg.G < 200);

            // Already-accessible neutral default accent (#2B6CB0 on #F0FDFA) stays unchanged
            var neutral = ProfileConfig.CreateDefault();
            Color neutralCheckFg = checkCell.ResolveFontColor(neutral);
            Assert.AreEqual("#2B6CB0", ColorPalette.ToHex(neutralCheckFg));
        }

        [Test]
        public static void DocsExampleProfileUsesValidOfficeThemeColoursWithFullWcagContrast()
        {
            string dir = AppDomain.CurrentDomain.BaseDirectory;
            string examplePath = null;
            for (int depth = 0; depth < 6 && dir != null; depth++)
            {
                string candidate = System.IO.Path.Combine(dir, "docs", "profile.example.json");
                if (System.IO.File.Exists(candidate))
                {
                    examplePath = candidate;
                    break;
                }
                var parent = System.IO.Directory.GetParent(dir);
                dir = parent != null ? parent.FullName : null;
            }
            Assert.IsTrue(examplePath != null, "Could not locate docs/profile.example.json from test runner directory.");

            var parsed = ProfileConfig.LoadFromFile(examplePath);
            Assert.IsTrue(parsed.HasBrandProfile);
            Assert.AreEqual(0, parsed.ValidationErrors.Count);
            Assert.AreEqual("#0E2841", parsed.Palette.Primary);
            Assert.AreEqual("#156082", parsed.Palette.Accent);

            Color paper = OKO.Core.Excel.ModelStyleCatalog.ResolveRoleColor(parsed, OKO.Core.Excel.ModelColorRole.Paper) ?? Color.White;
            foreach (var def in OKO.Core.Excel.ModelStyleCatalog.All)
            {
                Color bg = def.ResolveFillColor(parsed) ?? paper;
                Color fg = def.ResolveFontColor(parsed);
                Assert.IsTrue(ColorPalette.ContrastRatio(fg, bg) >= 4.5, $"{def.CompactName} fails WCAG AA 4.5:1");
            }
        }

        [Test]
        public static void SettingsStoreImportsValidJsonAndIniProtectsExistingProfileOnErrorAndResets()
        {
            string tempDir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "OKO_ProfStore_" + Guid.NewGuid().ToString("N"));
            string srcDir = System.IO.Path.Combine(tempDir, "src");
            string dataDir = System.IO.Path.Combine(tempDir, "data");
            string prevProfEnv = Environment.GetEnvironmentVariable("OKO_PROFILE_PATH");
            System.IO.Directory.CreateDirectory(srcDir);
            System.IO.Directory.CreateDirectory(dataDir);
            try
            {
                Environment.SetEnvironmentVariable("OKO_PROFILE_PATH", System.IO.Path.Combine(tempDir, "missing.ini"));
                var store = new SettingsStore(dataDir);

                // 1. Valid JSON import
                string validJsonPath = System.IO.Path.Combine(srcDir, "team.json");
                System.IO.File.WriteAllText(validJsonPath, @"{ ""label"": ""Sample Team"", ""palette"": { ""primary"": ""#123456"", ""accent"": ""#234567"" } }");
                ProfileImportResult okJson = store.ImportProfileFile(validJsonPath);
                Assert.IsTrue(okJson.Success, okJson.Message);
                Assert.IsTrue(okJson.Profile.HasBrandProfile);
                Assert.AreEqual("Sample Team", okJson.Profile.Label);
                Assert.IsTrue(System.IO.File.Exists(System.IO.Path.Combine(dataDir, "profile.json")));

                // 2. Invalid JSON fails safely and preserves the previously imported profile
                string badJsonPath = System.IO.Path.Combine(srcDir, "bad.json");
                System.IO.File.WriteAllText(badJsonPath, @"{ ""palette"": { ""primary"": ""not-a-hex"" } }");
                ProfileImportResult badJson = store.ImportProfileFile(badJsonPath);
                Assert.IsFalse(badJson.Success);
                ProfileConfig stillValid = store.LoadActiveProfile();
                Assert.IsTrue(stillValid.HasBrandProfile);
                Assert.AreEqual("Sample Team", stillValid.Label);

                // 3. UNC network path rejected before read
                ProfileImportResult uncRes = store.ImportProfileFile(@"\\untrusted-server\share\profile.json");
                Assert.IsFalse(uncRes.Success);

                // 4. Valid Schema=1 INI import supersedes profile.json cleanly
                string validIniPath = System.IO.Path.Combine(srcDir, "OfficeProfile.ini");
                System.IO.File.WriteAllText(validIniPath, "Schema=1\r\nProfileLabel=Ini Team\r\nColour.primary=#224466\r\n");
                ProfileImportResult okIni = store.ImportProfileFile(validIniPath);
                Assert.IsTrue(okIni.Success, okIni.Message);
                Assert.IsTrue(okIni.Profile.HasBrandProfile);
                Assert.AreEqual("Ini Team", okIni.Profile.Label);
                Assert.IsFalse(System.IO.File.Exists(System.IO.Path.Combine(dataDir, "profile.json")));
                Assert.IsTrue(System.IO.File.Exists(System.IO.Path.Combine(dataDir, "OfficeProfile.ini")));

                // 5. Reset removes stored files and reverts to neutral default
                ProfileImportResult reset = store.ResetProfileToNeutral();
                Assert.IsTrue(reset.Success);
                Assert.IsFalse(reset.Profile.HasBrandProfile);
                Assert.IsFalse(System.IO.File.Exists(System.IO.Path.Combine(dataDir, "profile.json")));
                Assert.IsFalse(System.IO.File.Exists(System.IO.Path.Combine(dataDir, "OfficeProfile.ini")));
                Assert.IsFalse(store.LoadActiveProfile().HasBrandProfile);
            }
            finally
            {
                Environment.SetEnvironmentVariable("OKO_PROFILE_PATH", prevProfEnv);
                try { System.IO.Directory.Delete(tempDir, true); } catch { }
            }
        }

        [Test]
        public static void SettingsStoreSavesAutoPinnedAndSanitizedTimeZonePreferences()
        {
            string dataDir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "OKO_TzStore_" + Guid.NewGuid().ToString("N"));
            System.IO.Directory.CreateDirectory(dataDir);
            try
            {
                var store = new SettingsStore(dataDir);
                OkoSettings initial = store.Load();
                initial.ExcelShowOkoXlTab = true;
                store.Save(initial);

                // Pinned Windows time zone + label preserves unrelated settings
                OkoSettings pinned = store.SaveTimeZonePreference("GMT Standard Time", "London");
                Assert.AreEqual("GMT Standard Time", pinned.TimeZoneId);
                Assert.AreEqual("London", pinned.TimeZoneLabel);
                Assert.IsTrue(pinned.ExcelShowOkoXlTab, "Unrelated ExcelShowOkoXlTab must be preserved.");

                // Control characters stripped and label capped at 24 characters
                OkoSettings sanitized = store.SaveTimeZonePreference("GMT Standard Time", "  Lon\tdon\r\nVeryLongTimeZoneLabelExceedingLimit  ");
                Assert.IsTrue(sanitized.TimeZoneLabel.Length <= 24);
                Assert.DoesNotContain("\t", sanitized.TimeZoneLabel);
                Assert.DoesNotContain("\r", sanitized.TimeZoneLabel);
                Assert.DoesNotContain("\n", sanitized.TimeZoneLabel);

                // SYSTEM resets to automatic Windows time zone
                OkoSettings auto = store.SaveTimeZonePreference("SYSTEM", "");
                Assert.AreEqual(string.Empty, auto.TimeZoneId);
                Assert.AreEqual(string.Empty, auto.TimeZoneLabel);

                // Unknown time zone ID throws without corrupting persisted settings
                bool threw = false;
                try
                {
                    store.SaveTimeZonePreference("Not/A_Valid_Windows_Zone", "Fake");
                }
                catch (TimeZoneNotFoundException)
                {
                    threw = true;
                }
                Assert.IsTrue(threw, "Invalid Windows time zone ID must throw TimeZoneNotFoundException.");
                Assert.AreEqual(string.Empty, store.Load().TimeZoneId);
            }
            finally
            {
                try { System.IO.Directory.Delete(dataDir, true); } catch { }
            }
        }
    }
}
