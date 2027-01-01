using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Web.Script.Serialization;
using OKO.Core.Outlook;

namespace OKO.Core
{
    public sealed class BulletProfilePreset
    {
        public double MarginToBulletCm { get; set; }
        public double BulletToTextCm { get; set; }
        public string BulletFont { get; set; }
    }

    /// <summary>
    /// Optional external profile definition supporting roaming OfficeProfile.ini (Schema=1, per-key fallback)
    /// and local profile.json. Absent or invalid profiles never impair the core application; Brand/Profile
    /// Ribbon controls stay hidden until a valid external profile is loaded.
    /// </summary>
    public sealed class ProfileConfig
    {
        public const string DefaultModelBackupMarker = "OKOProfileQuickStylesBackup";
        public const string LegacyModelBackupMarker = "OkelyProfileQuickStylesBackup";

        public string Label { get; set; } = "Profile Colours";
        public string SourcePath { get; private set; }
        public string DefaultCurrencySymbol { get; set; } = "$";
        public string PreferredFontFamily { get; set; }
        public double? PreferredBodyFontSizePt { get; set; }
        public ColorPalette Palette { get; set; } = ColorPalette.CreateNeutralDefault();
        public Dictionary<SwatchKind, string> SwatchLabels { get; set; } = CreateDefaultSwatchLabels();
        public BulletProfilePreset BulletPreset { get; set; }
        public string BulletFont { get; set; }
        public double? BulletIndentCm { get; set; }

        // Optional Excel model style & link colours (neutral defaults when absent)
        public string ModelMutedHex { get; set; } = "#64748B";
        public string InputFillHex { get; set; } = "#EFF6FF";
        public string PositiveFillHex { get; set; } = "#DCFCE7";
        public string ImportFillHex { get; set; } = "#F0FDFA";
        public string ExportFillHex { get; set; } = "#CCFBF1";
        public string CalcFillHex { get; set; } = "#F8FAFC";
        public string NeutralFillHex { get; set; } = "#FEF9C3";
        public string NegativeFillHex { get; set; } = "#FEE2E2";
        public string NegativeInkHex { get; set; } = "#991B1B";
        public string ModelNeutralHex { get; set; } = "#854D0E";
        public string ModelLinkHex { get; set; } = "#15803D";
        public string ModelInputHex { get; set; } = "#1D4ED8";
        public string ReferenceLinkHex { get; set; } = "#2B6CB0";
        public string ModelBackupMarker { get; set; } = DefaultModelBackupMarker;

        // Optional Outlook draft & approval styling keys (safe neutral defaults when absent)
        public string TableHeaderHex { get; set; } = "#1E3A5F";
        public string TableHeaderTextHex { get; set; } = "#FFFFFF";
        public string TableGridHex { get; set; } = "#CBD5E1";
        public string PaperHex
        {
            get => Palette != null ? Palette.Paper : "#FFFFFF";
            set
            {
                if (Palette == null) Palette = ColorPalette.CreateNeutralDefault();
                Palette.Paper = value;
            }
        }
        public string ApprovalGreeting { get; set; } = "Hi";
        public string ApprovalColourHex { get; set; } = "#1E3A5F";
        public string ApprovalBccPlaceholder { get; set; } = PromptTemplates.DefaultBccGuardValue;

        public bool IsExternalProfileLoaded { get; private set; }
        public IList<string> ValidationErrors { get; private set; } = new List<string>();

        /// <summary>
        /// True only when a valid external profile (.ini with Schema=1 or valid .json) was loaded.
        /// Controls visibility of Brand Mode, swatch groups, Profile Quick Styles in Excel, and Profile default bullets in Word/Outlook.
        /// </summary>
        public bool HasBrandProfile => IsExternalProfileLoaded && ValidationErrors.Count == 0;

        /// <summary>
        /// Profile default bullet button is shown whenever a valid external profile is loaded.
        /// </summary>
        public bool HasValidBulletPreset => HasBrandProfile;

        /// <summary>
        /// Excel Profile Quick Styles is available whenever a valid external profile is loaded
        /// (targets the 19 built-in Excel Quick Styles using profile colours + workbook Normal font/size).
        /// </summary>
        public bool HasValidExcelQuickStyles => HasBrandProfile;

        /// <summary>
        /// Outlook mail font size accepts whole points 6..72, otherwise defaults to 11.
        /// </summary>
        public int GetOutlookMailFontSizePt()
        {
            if (PreferredBodyFontSizePt.HasValue)
            {
                double val = PreferredBodyFontSizePt.Value;
                if (Math.Abs(val - Math.Round(val)) < 1e-6 && val >= 6.0 && val <= 72.0)
                {
                    return (int)Math.Round(val);
                }
            }
            return 11;
        }

        /// <summary>
        /// Bullet geometry preset accepts 0..5 cm (out-of-range values fall back to 0 cm when clamped).
        /// </summary>
        public BulletProfilePreset GetEffectiveBulletPreset(bool clampOutlookRange = false)
        {
            double marker = 0.0;
            double gap = 0.0;
            if (BulletPreset != null)
            {
                marker = Math.Max(0.0, BulletPreset.MarginToBulletCm);
                gap = Math.Max(0.0, BulletPreset.BulletToTextCm);
            }
            else if (BulletIndentCm.HasValue)
            {
                gap = Math.Max(0.0, BulletIndentCm.Value);
            }

            if (marker > 5.0)
            {
                marker = clampOutlookRange ? 0.0 : 5.0;
            }
            if (gap > 5.0)
            {
                gap = clampOutlookRange ? 0.0 : 5.0;
            }

            string effectiveFont = (BulletPreset != null && !string.IsNullOrWhiteSpace(BulletPreset.BulletFont))
                ? BulletPreset.BulletFont
                : BulletFont;

            return new BulletProfilePreset
            {
                MarginToBulletCm = marker,
                BulletToTextCm = gap,
                BulletFont = effectiveFont
            };
        }

        public string GetSwatchLabel(SwatchKind kind)
        {
            if (SwatchLabels != null && SwatchLabels.TryGetValue(kind, out string label) && !string.IsNullOrWhiteSpace(label))
            {
                return label;
            }
            return DefaultSwatchLabel(kind);
        }

        public Color ResolveColorOrDefault(string hex, string fallbackHex)
        {
            if (ColorPalette.TryParseHex(hex, out Color c)) return c;
            if (ColorPalette.TryParseHex(fallbackHex, out Color fb)) return fb;
            return Color.Black;
        }

        public static Dictionary<SwatchKind, string> CreateDefaultSwatchLabels()
        {
            return new Dictionary<SwatchKind, string>
            {
                { SwatchKind.Primary, "Primary" },
                { SwatchKind.Accent, "Accent" },
                { SwatchKind.Highlight, "Highlight" },
                { SwatchKind.DarkAccent, "Dark accent" },
                { SwatchKind.LightAccent, "Light accent" },
                { SwatchKind.BrightAccent, "Bright accent" },
                { SwatchKind.Positive, "Positive" },
                { SwatchKind.Negative, "Negative" },
                { SwatchKind.Ink, "Ink" }
            };
        }

        private static string DefaultSwatchLabel(SwatchKind kind)
        {
            switch (kind)
            {
                case SwatchKind.Primary: return "Primary";
                case SwatchKind.Accent: return "Accent";
                case SwatchKind.Highlight: return "Highlight";
                case SwatchKind.DarkAccent: return "Dark accent";
                case SwatchKind.LightAccent: return "Light accent";
                case SwatchKind.BrightAccent: return "Bright accent";
                case SwatchKind.Positive: return "Positive";
                case SwatchKind.Negative: return "Negative";
                case SwatchKind.Ink: return "Ink";
                default: return kind.ToString();
            }
        }

        public static ProfileConfig CreateDefault()
        {
            return new ProfileConfig
            {
                Label = "Neutral Default",
                DefaultCurrencySymbol = "$",
                Palette = ColorPalette.CreateNeutralDefault(),
                SwatchLabels = CreateDefaultSwatchLabels(),
                ApprovalBccPlaceholder = PromptTemplates.DefaultBccGuardValue,
                ModelBackupMarker = DefaultModelBackupMarker,
                IsExternalProfileLoaded = false,
                ValidationErrors = new List<string>()
            };
        }

        private const long MaxProfileFileBytes = 512 * 1024;

        public static bool IsSafeCurrencySymbol(string value)
        {
            return OKO.Shared.LocalPathGuard.IsSafeCurrencySymbol(value);
        }

        public static bool IsSafeNonSendBccGuard(string value)
        {
            return OKO.Shared.LocalPathGuard.IsSafeNonSendBccGuard(value);
        }

        public static bool IsSafeLocalProfilePath(string path)
        {
            if (!OKO.Shared.LocalPathGuard.TryValidateLocalPath(
                    path,
                    rejectDriveRoot: true,
                    checkAncestorsForReparsePoints: true,
                    out string safePath,
                    out _))
            {
                return false;
            }
            string ext = Path.GetExtension(safePath) ?? string.Empty;
            return string.Equals(ext, ".json", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(ext, ".ini", StringComparison.OrdinalIgnoreCase);
        }

        public static ProfileConfig LoadFromBytes(byte[] bytes, string sourcePath)
        {
            if (bytes == null || bytes.Length == 0 || bytes.Length > MaxProfileFileBytes)
            {
                return CreateDefault();
            }
            try
            {
                string content = new System.Text.UTF8Encoding(false, throwOnInvalidBytes: false).GetString(bytes);
                if (content.Length > 0 && content[0] == '\uFEFF') content = content.Substring(1);
                string ext = Path.GetExtension(sourcePath ?? string.Empty) ?? string.Empty;
                ProfileConfig parsed;
                if (string.Equals(ext, ".ini", StringComparison.OrdinalIgnoreCase) ||
                    (!content.TrimStart().StartsWith("{", StringComparison.Ordinal) && content.Contains("=")))
                {
                    parsed = ParseIni(content);
                }
                else
                {
                    parsed = ParseJson(content);
                }
                if (parsed.IsExternalProfileLoaded)
                {
                    parsed.SourcePath = sourcePath;
                }
                return parsed;
            }
            catch (Exception ex)
            {
                ProfileConfig fallback = CreateDefault();
                fallback.ValidationErrors.Add("Failed to parse profile file: " + ex.Message);
                return fallback;
            }
        }

        public static ProfileConfig LoadFromFile(string path)
        {
            if (!IsSafeLocalProfilePath(path))
            {
                return CreateDefault();
            }

            try
            {
                if (!File.Exists(path))
                {
                    return CreateDefault();
                }
                byte[] bytes = OKO.Shared.LocalPathGuard.ReadBoundedBytes(path, (int)MaxProfileFileBytes);
                return LoadFromBytes(bytes, path);
            }
            catch (Exception ex)
            {
                OkoDiagnostics.LogException("ProfileConfig.LoadFromFile", ex);
                ProfileConfig fallback = CreateDefault();
                fallback.ValidationErrors.Add("Failed to read profile file: " + ex.Message);
                return fallback;
            }
        }

        /// <summary>
        /// Parses OfficeProfile.ini (Schema=1 required). Splits at first '=', trims both sides, compares keys
        /// case-insensitively, lets last duplicate win, and falls back per-key on invalid optional values without
        /// invalidating the whole profile.
        /// </summary>
        public static ProfileConfig ParseIni(string iniText)
        {
            ProfileConfig fallback = CreateDefault();
            if (string.IsNullOrWhiteSpace(iniText))
            {
                fallback.ValidationErrors.Add("Profile INI is empty.");
                return fallback;
            }

            var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            using (var reader = new StringReader(iniText))
            {
                string line;
                while ((line = reader.ReadLine()) != null)
                {
                    string trimmed = line.Trim();
                    if (trimmed.Length == 0 || trimmed.StartsWith(";", StringComparison.Ordinal) ||
                        trimmed.StartsWith("#", StringComparison.Ordinal) ||
                        (trimmed.StartsWith("[", StringComparison.Ordinal) && trimmed.EndsWith("]", StringComparison.Ordinal)))
                    {
                        continue;
                    }
                    int eq = trimmed.IndexOf('=');
                    if (eq <= 0) continue;
                    string key = trimmed.Substring(0, eq).Trim();
                    string val = trimmed.Substring(eq + 1).Trim();
                    if (key.Length > 0)
                    {
                        values[key] = val;
                    }
                }
            }

            // Schema is the single required key and must trim to "1"
            if (!values.TryGetValue("Schema", out string schemaVal) || !string.Equals(schemaVal.Trim(), "1", StringComparison.Ordinal))
            {
                fallback.ValidationErrors.Add($"OfficeProfile.ini requires Schema=1 (found '{schemaVal ?? "(missing)"}').");
                return fallback;
            }

            string rawIniCurr = GetIni(values, "DefaultCurrencySymbol");
            string rawIniBcc = GetIni(values, "ApprovalBccPlaceholder");
            var candidate = new ProfileConfig
            {
                Label = GetIni(values, "ProfileLabel") ?? GetIni(values, "Label") ?? "Profile Colours",
                DefaultCurrencySymbol = IsSafeCurrencySymbol(rawIniCurr) ? rawIniCurr : "$",
                PreferredFontFamily = GetIni(values, "MailFont") ?? GetIni(values, "PreferredFontFamily"),
                Palette = ColorPalette.CreateNeutralDefault(),
                SwatchLabels = CreateDefaultSwatchLabels(),
                ModelBackupMarker = GetIni(values, "ModelBackupMarker") ?? DefaultModelBackupMarker,
                BulletFont = GetIni(values, "BulletFont"),
                ApprovalBccPlaceholder = IsSafeNonSendBccGuard(rawIniBcc) ? rawIniBcc.Trim() : PromptTemplates.DefaultBccGuardValue
            };

            // MailFontSize: whole points 6..72, otherwise caller default (11)
            string rawMailSize = GetIni(values, "MailFontSize") ?? GetIni(values, "PreferredBodyFontSizePt");
            if (!string.IsNullOrEmpty(rawMailSize) &&
                int.TryParse(rawMailSize, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedPt) &&
                parsedPt >= 6 && parsedPt <= 72)
            {
                candidate.PreferredBodyFontSizePt = parsedPt;
            }

            // Swatch & contrast colours (each falls back individually on invalid hex)
            ApplyIniValidHex(values, "Colour.primary", v => candidate.Palette.Primary = v);
            ApplyIniValidHex(values, "Colour.accent", v => candidate.Palette.Accent = v);
            ApplyIniValidHex(values, "Colour.highlight", v => candidate.Palette.Highlight = v);
            ApplyIniValidHex(values, "Colour.accentdark", v => candidate.Palette.DarkAccent = v);
            ApplyIniValidHex(values, "Colour.darkaccent", v => candidate.Palette.DarkAccent = v);
            ApplyIniValidHex(values, "Colour.accentlight", v => candidate.Palette.LightAccent = v);
            ApplyIniValidHex(values, "Colour.lightaccent", v => candidate.Palette.LightAccent = v);
            ApplyIniValidHex(values, "Colour.bright", v => candidate.Palette.BrightAccent = v);
            ApplyIniValidHex(values, "Colour.brightaccent", v => candidate.Palette.BrightAccent = v);
            ApplyIniValidHex(values, "Colour.positive", v => candidate.Palette.Positive = v);
            ApplyIniValidHex(values, "Colour.negative", v => candidate.Palette.Negative = v);
            ApplyIniValidHex(values, "Colour.ink", v => candidate.Palette.Ink = v);
            ApplyIniValidHex(values, "Colour.paper", v => candidate.Palette.Paper = v);

            // 13 Excel model style & link colours
            ApplyIniValidHex(values, "Colour.modelmuted", v => candidate.ModelMutedHex = v);
            ApplyIniValidHex(values, "Colour.inputfill", v => candidate.InputFillHex = v);
            ApplyIniValidHex(values, "Colour.positivefill", v => candidate.PositiveFillHex = v);
            ApplyIniValidHex(values, "Colour.importfill", v => candidate.ImportFillHex = v);
            ApplyIniValidHex(values, "Colour.exportfill", v => candidate.ExportFillHex = v);
            ApplyIniValidHex(values, "Colour.calcfill", v => candidate.CalcFillHex = v);
            ApplyIniValidHex(values, "Colour.neutralfill", v => candidate.NeutralFillHex = v);
            ApplyIniValidHex(values, "Colour.negativefill", v => candidate.NegativeFillHex = v);
            ApplyIniValidHex(values, "Colour.negativeink", v => candidate.NegativeInkHex = v);
            ApplyIniValidHex(values, "Colour.modelneutral", v => candidate.ModelNeutralHex = v);
            ApplyIniValidHex(values, "Colour.modellink", v => candidate.ModelLinkHex = v);
            ApplyIniValidHex(values, "Colour.modelinput", v => candidate.ModelInputHex = v);
            ApplyIniValidHex(values, "Colour.referenceLink", v => candidate.ReferenceLinkHex = v);

            // Outlook draft table & approval colours
            ApplyIniValidHex(values, "TableHeader", v => candidate.TableHeaderHex = v);
            ApplyIniValidHex(values, "Colour.tableheader", v => candidate.TableHeaderHex = v);
            ApplyIniValidHex(values, "TableHeaderText", v => candidate.TableHeaderTextHex = v);
            ApplyIniValidHex(values, "Colour.tableheadertext", v => candidate.TableHeaderTextHex = v);
            ApplyIniValidHex(values, "TableGrid", v => candidate.TableGridHex = v);
            ApplyIniValidHex(values, "Colour.tablegrid", v => candidate.TableGridHex = v);
            ApplyIniValidHex(values, "ApprovalColour", v => candidate.ApprovalColourHex = v);
            ApplyIniValidHex(values, "Colour.approval", v => candidate.ApprovalColourHex = v);

            // Custom swatch labels
            ApplyIniLabel(values, "Label.primary", SwatchKind.Primary, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.accent", SwatchKind.Accent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.highlight", SwatchKind.Highlight, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.accentdark", SwatchKind.DarkAccent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.darkaccent", SwatchKind.DarkAccent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.accentlight", SwatchKind.LightAccent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.lightaccent", SwatchKind.LightAccent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.bright", SwatchKind.BrightAccent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.brightaccent", SwatchKind.BrightAccent, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.positive", SwatchKind.Positive, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.negative", SwatchKind.Negative, candidate.SwatchLabels);
            ApplyIniLabel(values, "Label.ink", SwatchKind.Ink, candidate.SwatchLabels);

            // Approval greeting
            string greeting = GetIni(values, "ApprovalGreeting");
            if (!string.IsNullOrWhiteSpace(greeting)) candidate.ApprovalGreeting = greeting;

            // Bullet indent (Word uses non-negative value; Outlook clamps 0..5 -> 0 in GetEffectiveBulletPreset)
            double? markerCm = ParseNullableDouble(GetIni(values, "BulletMarkerCm"));
            double? indentCm = ParseNullableDouble(GetIni(values, "BulletGapCm") ?? GetIni(values, "BulletIndentCm"));
            if (indentCm.HasValue && indentCm.Value >= 0.0)
            {
                candidate.BulletIndentCm = indentCm.Value;
            }
            if (markerCm.HasValue || candidate.BulletIndentCm.HasValue)
            {
                candidate.BulletPreset = new BulletProfilePreset
                {
                    MarginToBulletCm = markerCm.HasValue && markerCm.Value >= 0.0 ? markerCm.Value : 0.0,
                    BulletToTextCm = candidate.BulletIndentCm ?? 0.0,
                    BulletFont = candidate.BulletFont
                };
            }

            candidate.IsExternalProfileLoaded = true;
            candidate.ValidationErrors = new List<string>();
            return candidate;
        }

        public static ProfileConfig ParseJson(string json)
        {
            ProfileConfig fallback = CreateDefault();
            if (string.IsNullOrWhiteSpace(json))
            {
                fallback.ValidationErrors.Add("Profile JSON is empty.");
                return fallback;
            }

            try
            {
                var serializer = new JavaScriptSerializer();
                var parsedRaw = serializer.Deserialize<Dictionary<string, object>>(json);
                if (parsedRaw == null)
                {
                    fallback.ValidationErrors.Add("Profile JSON root must be an object.");
                    return fallback;
                }

                var raw = ToCaseInsensitive(parsedRaw);
                string rawBcc = GetString(raw, "approvalBccPlaceholder");
                var candidate = new ProfileConfig
                {
                    Label = GetNonEmptyString(raw, "label") ?? GetNonEmptyString(raw, "profileLabel") ?? "Profile Colours",
                    DefaultCurrencySymbol = GetNonEmptyString(raw, "defaultCurrencySymbol") ?? "$",
                    PreferredFontFamily = GetNonEmptyString(raw, "preferredFontFamily") ?? GetNonEmptyString(raw, "mailFont"),
                    PreferredBodyFontSizePt = GetNullableDouble(raw, "preferredBodyFontSizePt") ?? GetNullableDouble(raw, "mailFontSize"),
                    Palette = ColorPalette.CreateNeutralDefault(),
                    SwatchLabels = CreateDefaultSwatchLabels(),
                    BulletFont = GetNonEmptyString(raw, "bulletFont"),
                    ModelBackupMarker = GetNonEmptyString(raw, "modelBackupMarker") ?? DefaultModelBackupMarker,
                    ApprovalBccPlaceholder = string.IsNullOrWhiteSpace(rawBcc)
                        ? PromptTemplates.DefaultBccGuardValue : rawBcc
                };

                var errors = new List<string>();

                if (!IsSafeCurrencySymbol(candidate.DefaultCurrencySymbol))
                {
                    errors.Add("defaultCurrencySymbol must be 1 to 5 characters without quotes, semicolons, backslashes, or control characters.");
                }
                if (!IsSafeNonSendBccGuard(candidate.ApprovalBccPlaceholder))
                {
                    errors.Add("approvalBccPlaceholder must be a non-resolvable token (no '@', ';', ',', or control characters).");
                }

                if (HasNonNullKey(raw, "preferredBodyFontSizePt") || HasNonNullKey(raw, "mailFontSize"))
                {
                    if (!candidate.PreferredBodyFontSizePt.HasValue ||
                        candidate.PreferredBodyFontSizePt.Value < 6.0 ||
                        candidate.PreferredBodyFontSizePt.Value > 72.0 ||
                        Math.Abs(candidate.PreferredBodyFontSizePt.Value - Math.Round(candidate.PreferredBodyFontSizePt.Value)) >= 1e-6)
                    {
                        errors.Add("preferredBodyFontSizePt must be a whole number between 6 and 72.");
                    }
                }

                if (TryGetChildObject(raw, "palette", out Dictionary<string, object> palDict))
                {
                    ApplyPaletteField(palDict, "primary", v => candidate.Palette.Primary = v);
                    ApplyPaletteField(palDict, "accent", v => candidate.Palette.Accent = v);
                    ApplyPaletteField(palDict, "highlight", v => candidate.Palette.Highlight = v);
                    ApplyPaletteField(palDict, "accentDark", v => candidate.Palette.DarkAccent = v);
                    ApplyPaletteField(palDict, "darkAccent", v => candidate.Palette.DarkAccent = v);
                    ApplyPaletteField(palDict, "accentLight", v => candidate.Palette.LightAccent = v);
                    ApplyPaletteField(palDict, "lightAccent", v => candidate.Palette.LightAccent = v);
                    ApplyPaletteField(palDict, "bright", v => candidate.Palette.BrightAccent = v);
                    ApplyPaletteField(palDict, "brightAccent", v => candidate.Palette.BrightAccent = v);
                    ApplyPaletteField(palDict, "positive", v => candidate.Palette.Positive = v);
                    ApplyPaletteField(palDict, "negative", v => candidate.Palette.Negative = v);
                    ApplyPaletteField(palDict, "ink", v => candidate.Palette.Ink = v);
                    ApplyPaletteField(palDict, "paper", v => candidate.Palette.Paper = v);
                }

                if (TryGetChildObject(raw, "swatchLabels", out Dictionary<string, object> lblDict))
                {
                    ApplyLabelField(lblDict, "primary", SwatchKind.Primary, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "accent", SwatchKind.Accent, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "highlight", SwatchKind.Highlight, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "accentDark", SwatchKind.DarkAccent, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "darkAccent", SwatchKind.DarkAccent, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "accentLight", SwatchKind.LightAccent, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "lightAccent", SwatchKind.LightAccent, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "bright", SwatchKind.BrightAccent, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "brightAccent", SwatchKind.BrightAccent, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "positive", SwatchKind.Positive, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "negative", SwatchKind.Negative, candidate.SwatchLabels);
                    ApplyLabelField(lblDict, "ink", SwatchKind.Ink, candidate.SwatchLabels);
                }

                // 13 optional Excel model style & link colours (nested modelColours/modelColors or flat top-level keys)
                Dictionary<string, object> modelDict = null;
                if (!TryGetChildObject(raw, "modelColours", out modelDict))
                {
                    TryGetChildObject(raw, "modelColors", out modelDict);
                }
                ApplyJsonOptionalHex(raw, modelDict, "modelMuted", "modelMutedHex", v => candidate.ModelMutedHex = v, errors);
                ApplyJsonOptionalHex(raw, modelDict, "inputFill", "inputFillHex", v => candidate.InputFillHex = v, errors);
                ApplyJsonOptionalHex(raw, modelDict, "positiveFill", "positiveFillHex", v => candidate.PositiveFillHex = v, errors);
                ApplyJsonOptionalHex(raw, modelDict, "importFill", "importFillHex", v => candidate.ImportFillHex = v, errors);
                ApplyJsonOptionalHex(raw, modelDict, "exportFill", "exportFillHex", v => candidate.ExportFillHex = v, errors);
                ApplyJsonOptionalHex(raw, modelDict, "calcFill", "calcFillHex", v => candidate.CalcFillHex = v, errors);
                ApplyJsonOptionalHex(raw, modelDict, "neutralFill", "neutralFillHex", v => candidate.NeutralFillHex = v, errors);
                ApplyJsonOptionalHex(raw, modelDict, "negativeFill", "negativeFillHex", v => candidate.NegativeFillHex = v, errors);
                ApplyJsonOptionalHex(raw, modelDict, "negativeInk", "negativeInkHex", v => candidate.NegativeInkHex = v, errors);
                ApplyJsonOptionalHex(raw, modelDict, "modelNeutral", "modelNeutralHex", v => candidate.ModelNeutralHex = v, errors);
                ApplyJsonOptionalHex(raw, modelDict, "modelLink", "modelLinkHex", v => candidate.ModelLinkHex = v, errors);
                ApplyJsonOptionalHex(raw, modelDict, "modelInput", "modelInputHex", v => candidate.ModelInputHex = v, errors);
                ApplyJsonOptionalHex(raw, modelDict, "referenceLink", "referenceLinkHex", v => candidate.ReferenceLinkHex = v, errors);

                string thHex = GetNonEmptyString(raw, "tableHeaderHex") ?? GetNonEmptyString(raw, "tableHeader");
                if (!string.IsNullOrEmpty(thHex)) candidate.TableHeaderHex = NormalizeHex(thHex);
                string thtHex = GetNonEmptyString(raw, "tableHeaderTextHex") ?? GetNonEmptyString(raw, "tableHeaderText");
                if (!string.IsNullOrEmpty(thtHex)) candidate.TableHeaderTextHex = NormalizeHex(thtHex);
                string tgHex = GetNonEmptyString(raw, "tableGridHex") ?? GetNonEmptyString(raw, "tableGrid");
                if (!string.IsNullOrEmpty(tgHex)) candidate.TableGridHex = NormalizeHex(tgHex);
                string appGreeting = GetNonEmptyString(raw, "approvalGreeting");
                if (!string.IsNullOrEmpty(appGreeting)) candidate.ApprovalGreeting = appGreeting;
                string appColour = GetNonEmptyString(raw, "approvalColourHex") ?? GetNonEmptyString(raw, "approvalColorHex") ?? GetNonEmptyString(raw, "approvalColour");
                if (!string.IsNullOrEmpty(appColour)) candidate.ApprovalColourHex = NormalizeHex(appColour);

                foreach (string palErr in candidate.Palette.Validate())
                {
                    errors.Add(palErr);
                }
                ValidateOptionalHex(candidate.TableHeaderHex, "tableHeaderHex", errors);
                ValidateOptionalHex(candidate.TableHeaderTextHex, "tableHeaderTextHex", errors);
                ValidateOptionalHex(candidate.TableGridHex, "tableGridHex", errors);
                ValidateOptionalHex(candidate.ApprovalColourHex, "approvalColourHex", errors);

                if (TryGetChildObject(raw, "bulletPreset", out Dictionary<string, object> bpDict))
                {
                    double? m = GetNullableDouble(bpDict, "marginToBulletCm");
                    double? g = GetNullableDouble(bpDict, "bulletToTextCm");
                    if (!m.HasValue || !g.HasValue || m.Value < 0 || g.Value < 0 || m.Value > 5.0 || g.Value > 5.0)
                    {
                        errors.Add("bulletPreset requires marginToBulletCm and bulletToTextCm between 0 and 5 cm.");
                    }
                    else
                    {
                        candidate.BulletIndentCm = g.Value;
                        candidate.BulletPreset = new BulletProfilePreset
                        {
                            MarginToBulletCm = m.Value,
                            BulletToTextCm = g.Value,
                            BulletFont = GetNonEmptyString(bpDict, "bulletFont") ?? candidate.BulletFont
                        };
                    }
                }
                else if (HasNonNullKey(raw, "bulletIndentCm"))
                {
                    double? indentCm = GetNullableDouble(raw, "bulletIndentCm");
                    if (!indentCm.HasValue || indentCm.Value < 0 || indentCm.Value > 5.0)
                    {
                        errors.Add("bulletIndentCm must be between 0 and 5 cm.");
                    }
                    else
                    {
                        candidate.BulletIndentCm = indentCm.Value;
                        candidate.BulletPreset = new BulletProfilePreset
                        {
                            MarginToBulletCm = 0.0,
                            BulletToTextCm = indentCm.Value,
                            BulletFont = candidate.BulletFont
                        };
                    }
                }

                if (errors.Count > 0)
                {
                    fallback.ValidationErrors = errors;
                    return fallback;
                }

                candidate.IsExternalProfileLoaded = true;
                candidate.ValidationErrors = errors;
                return candidate;
            }
            catch (Exception ex)
            {
                fallback.ValidationErrors.Add("Invalid profile JSON: " + ex.Message);
                return fallback;
            }
        }

        private static string NormalizeHex(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return raw;
            string t = raw.Trim();
            return t.StartsWith("#", StringComparison.Ordinal) ? t : "#" + t;
        }

        private static void ValidateOptionalHex(string hex, string keyName, List<string> errors)
        {
            if (!string.IsNullOrWhiteSpace(hex) && !ColorPalette.TryParseHex(hex, out _))
            {
                errors.Add($"Invalid hex colour for {keyName}: '{hex}'. Expected #RRGGBB or RRGGBB.");
            }
        }

        private static string GetIni(Dictionary<string, string> values, string key)
        {
            return values.TryGetValue(key, out string v) && !string.IsNullOrWhiteSpace(v) ? v.Trim() : null;
        }

        /// <summary>
        /// Applies an INI hex colour only when it is a valid 6-hex-digit colour; invalid optional values fall back to default.
        /// </summary>
        private static void ApplyIniValidHex(Dictionary<string, string> values, string key, Action<string> setter)
        {
            string val = GetIni(values, key);
            if (!string.IsNullOrEmpty(val))
            {
                string norm = NormalizeHex(val);
                if (ColorPalette.TryParseHex(norm, out _))
                {
                    setter(norm);
                }
            }
        }

        private static void ApplyIniLabel(Dictionary<string, string> values, string key, SwatchKind kind, Dictionary<SwatchKind, string> target)
        {
            string val = GetIni(values, key);
            if (!string.IsNullOrEmpty(val))
            {
                target[kind] = val;
            }
        }

        private static void ApplyLabelField(Dictionary<string, object> dict, string key, SwatchKind kind, Dictionary<SwatchKind, string> target)
        {
            string val = GetString(dict, key);
            if (!string.IsNullOrEmpty(val))
            {
                target[kind] = val;
            }
        }

        private static void ApplyPaletteField(Dictionary<string, object> dict, string key, Action<string> setter)
        {
            string val = GetNonEmptyString(dict, key);
            if (val != null)
            {
                setter(NormalizeHex(val));
            }
        }

        private static Dictionary<string, object> ToCaseInsensitive(Dictionary<string, object> source)
        {
            var dict = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            if (source == null) return dict;
            foreach (var kv in source)
            {
                dict[kv.Key] = kv.Value;
            }
            return dict;
        }

        private static bool TryGetChildObject(Dictionary<string, object> dict, string key, out Dictionary<string, object> child)
        {
            child = null;
            if (dict != null && dict.TryGetValue(key, out object obj) && obj is Dictionary<string, object> rawChild)
            {
                child = ToCaseInsensitive(rawChild);
                return true;
            }
            return false;
        }

        private static void ApplyJsonOptionalHex(
            Dictionary<string, object> root,
            Dictionary<string, object> nested,
            string nestedKey,
            string flatKey,
            Action<string> setter,
            List<string> errors)
        {
            string raw = (nested != null ? (GetNonEmptyString(nested, nestedKey) ?? GetNonEmptyString(nested, flatKey)) : null)
                ?? GetNonEmptyString(root, flatKey)
                ?? GetNonEmptyString(root, nestedKey);
            if (string.IsNullOrEmpty(raw)) return;
            string norm = NormalizeHex(raw);
            if (ColorPalette.TryParseHex(norm, out _))
            {
                setter(norm);
            }
            else
            {
                errors.Add($"Invalid hex colour for modelColours.{nestedKey}: '{raw}'. Expected #RRGGBB or RRGGBB.");
            }
        }

        private static string GetNonEmptyString(Dictionary<string, object> dict, string key)
        {
            string val = GetString(dict, key);
            return string.IsNullOrWhiteSpace(val) ? null : val;
        }

        private static string GetString(Dictionary<string, object> dict, string key)
        {
            if (dict != null && dict.TryGetValue(key, out object value) && value != null)
            {
                return value.ToString().Trim();
            }
            return null;
        }

        private static double? ParseNullableDouble(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            if (double.TryParse(raw.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double d) &&
                !double.IsNaN(d) && !double.IsInfinity(d))
            {
                return d;
            }
            return null;
        }

        private static bool HasNonNullKey(Dictionary<string, object> dict, string key)
        {
            return dict != null && dict.TryGetValue(key, out object value) && value != null;
        }

        private static double? GetNullableDouble(Dictionary<string, object> dict, string key)
        {
            if (!dict.TryGetValue(key, out object value) || value == null)
            {
                return null;
            }
            return ParseNullableDouble(value.ToString());
        }

        private static bool? GetNullableBool(Dictionary<string, object> dict, string key)
        {
            if (!dict.TryGetValue(key, out object value) || value == null)
            {
                return null;
            }
            if (value is bool b)
            {
                return b;
            }
            if (bool.TryParse(value.ToString(), out bool parsed))
            {
                return parsed;
            }
            return null;
        }
    }
}
