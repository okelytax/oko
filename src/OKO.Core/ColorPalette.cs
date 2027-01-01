using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Text.RegularExpressions;

namespace OKO.Core
{
    public enum SwatchKind
    {
        Primary,
        Accent,
        Highlight,
        DarkAccent,
        LightAccent,
        BrightAccent,
        Positive,
        Negative,
        Ink
    }

    public sealed class ColorApplicationResult
    {
        public bool Applied { get; set; }
        public string Message { get; set; }
        public Color? TextColor { get; set; }
        public Color? FillColor { get; set; }
        public int? TextOleColor => TextColor.HasValue ? ColorPalette.ToOleColor(TextColor.Value) : (int?)null;
        public int? FillOleColor => FillColor.HasValue ? ColorPalette.ToOleColor(FillColor.Value) : (int?)null;
    }

    /// <summary>
    /// Neutral default colour palette and perceptual luminance contrast helper (0.299*R + 0.587*G + 0.114*B)
    /// for the Brand Mode / Profile Colours controls across Excel, Word, PowerPoint, and Classic Outlook.
    /// </summary>
    public sealed class ColorPalette
    {
        public const double ContrastLumaThreshold = 145.0;

        private static readonly Regex HexRegex = new Regex("^#?[0-9A-Fa-f]{6}$", RegexOptions.Compiled);

        public string Primary { get; set; } = "#1E3A5F";
        public string Accent { get; set; } = "#2B6CB0";
        public string Highlight { get; set; } = "#FEF3C7";
        public string DarkAccent { get; set; } = "#1A202C";
        public string LightAccent { get; set; } = "#EDF2F7";
        public string BrightAccent { get; set; } = "#0D9488";
        public string Positive { get; set; } = "#166534";
        public string Negative { get; set; } = "#991B1B";
        public string Ink { get; set; } = "#111827";
        public string Paper { get; set; } = "#FFFFFF";

        public static ColorPalette CreateNeutralDefault()
        {
            return new ColorPalette();
        }

        public string GetHex(SwatchKind kind)
        {
            switch (kind)
            {
                case SwatchKind.Primary: return Primary;
                case SwatchKind.Accent: return Accent;
                case SwatchKind.Highlight: return Highlight;
                case SwatchKind.DarkAccent: return DarkAccent;
                case SwatchKind.LightAccent: return LightAccent;
                case SwatchKind.BrightAccent: return BrightAccent;
                case SwatchKind.Positive: return Positive;
                case SwatchKind.Negative: return Negative;
                case SwatchKind.Ink: return Ink;
                default: throw new ArgumentOutOfRangeException(nameof(kind));
            }
        }

        public Color GetColor(SwatchKind kind)
        {
            if (TryParseHex(GetHex(kind), out Color color))
            {
                return color;
            }
            ColorPalette fallback = CreateNeutralDefault();
            TryParseHex(fallback.GetHex(kind), out color);
            return color;
        }

        public static bool TryParseHex(string hex, out Color color)
        {
            color = Color.Empty;
            if (string.IsNullOrEmpty(hex))
            {
                return false;
            }
            int start = 0;
            int end = hex.Length - 1;
            while (start <= end && char.IsWhiteSpace(hex[start])) start++;
            while (end >= start && char.IsWhiteSpace(hex[end])) end--;
            if (start <= end && hex[start] == '#') start++;
            if (end - start + 1 != 6) return false;

            int rHi = HexNibble(hex[start]);
            int rLo = HexNibble(hex[start + 1]);
            int gHi = HexNibble(hex[start + 2]);
            int gLo = HexNibble(hex[start + 3]);
            int bHi = HexNibble(hex[start + 4]);
            int bLo = HexNibble(hex[start + 5]);
            if ((rHi | rLo | gHi | gLo | bHi | bLo) < 0) return false;

            color = Color.FromArgb((rHi << 4) | rLo, (gHi << 4) | gLo, (bHi << 4) | bLo);
            return true;
        }

        private static int HexNibble(char c)
        {
            if (c >= '0' && c <= '9') return c - '0';
            if (c >= 'A' && c <= 'F') return c - 'A' + 10;
            if (c >= 'a' && c <= 'f') return c - 'a' + 10;
            return -1;
        }

        public static string ToHex(Color color)
        {
            return $"#{color.R:X2}{color.G:X2}{color.B:X2}";
        }

        /// <summary>
        /// Office COM APIs (Excel, Word, PowerPoint, Outlook WordEditor) use OLE BGR 0x00BBGGRR integers.
        /// </summary>
        public static int ToOleColor(Color color)
        {
            return color.R | (color.G << 8) | (color.B << 16);
        }

        public static Color FromOleColor(int oleColor)
        {
            int r = oleColor & 0xFF;
            int g = (oleColor >> 8) & 0xFF;
            int b = (oleColor >> 16) & 0xFF;
            return Color.FromArgb(r, g, b);
        }

        /// <summary>
        /// Perceptual RGB luma score (0..255) used consistently across all four Office hosts.
        /// </summary>
        public static double PerceptualLuma(Color color)
        {
            return 0.299 * color.R + 0.587 * color.G + 0.114 * color.B;
        }

        public static double RelativeLuminance(Color color)
        {
            double r = LinearizeChannel(color.R / 255.0);
            double g = LinearizeChannel(color.G / 255.0);
            double b = LinearizeChannel(color.B / 255.0);
            return 0.2126 * r + 0.7152 * g + 0.0722 * b;
        }

        public static double ContrastRatio(Color a, Color b)
        {
            double l1 = RelativeLuminance(a);
            double l2 = RelativeLuminance(b);
            double lighter = Math.Max(l1, l2);
            double darker = Math.Min(l1, l2);
            return (lighter + 0.05) / (darker + 0.05);
        }

        /// <summary>
        /// Ensures a foreground colour meets at least <paramref name="minContrastRatio"/> (WCAG 2.1 AA:
        /// 4.5:1 for normal text, 3.0:1 for borders/non-text UI) against <paramref name="background"/>.
        /// Already-readable colours are returned unchanged; overly bright/low-contrast brand colours are
        /// smoothly darkened (on light backgrounds) or lightened (on dark backgrounds) while preserving hue.
        /// </summary>
        private static double ContrastFromLuminance(double l1, double l2)
        {
            double lighter = l1 >= l2 ? l1 : l2;
            double darker = l1 >= l2 ? l2 : l1;
            return (lighter + 0.05) / (darker + 0.05);
        }

        public static Color EnsureReadableOnBackground(Color foreground, Color background, double minContrastRatio = 4.5)
        {
            double bgLum = RelativeLuminance(background);
            if (ContrastFromLuminance(RelativeLuminance(foreground), bgLum) >= minContrastRatio)
            {
                return foreground;
            }

            bool lightBackground = bgLum >= 0.179;
            Color target = lightBackground ? Color.Black : Color.White;
            double targetLum = lightBackground ? 0.0 : 1.0;
            if (ContrastFromLuminance(targetLum, bgLum) < minContrastRatio)
            {
                return ContrastFromLuminance(0.0, bgLum) >= ContrastFromLuminance(1.0, bgLum)
                    ? Color.Black
                    : Color.White;
            }

            double lo = 0.0;
            double hi = 1.0;
            Color best = target;
            for (int i = 0; i < 16; i++)
            {
                double mid = (lo + hi) * 0.5;
                Color candidate = BlendColors(foreground, target, mid);
                if (ContrastFromLuminance(RelativeLuminance(candidate), bgLum) >= minContrastRatio)
                {
                    best = candidate;
                    hi = mid;
                }
                else
                {
                    lo = mid;
                }
            }
            return best;
        }

        /// <summary>
        /// Produces a light/medium scale endpoint fill derived from <paramref name="accentColor"/> that maintains
        /// at least <paramref name="minContrastRatio"/> against both <paramref name="inkColor"/> and black text
        /// (since Excel ColorScale rules tint cell fills without changing font colour), while preserving hue.
        /// </summary>
        public static Color EnsureReadableScaleFill(Color accentColor, Color inkColor, double minContrastRatio = 7.0)
        {
            double inkLum = RelativeLuminance(inkColor);
            Color darkRef = inkLum <= 0.179 ? inkColor : Color.Black;
            double darkLum = inkLum <= 0.179 ? inkLum : 0.0;
            double accentLum = RelativeLuminance(accentColor);
            if (ContrastFromLuminance(accentLum, darkLum) >= minContrastRatio &&
                ContrastFromLuminance(accentLum, 0.0) >= minContrastRatio)
            {
                return accentColor;
            }

            RgbToHsl(accentColor, out double h, out double s, out double l);
            double cappedS = Math.Min(s, 0.78);
            double lo = l;
            double hi = 0.96;
            Color best = EnsureReadableOnBackground(accentColor, darkRef, minContrastRatio);
            for (int i = 0; i < 18; i++)
            {
                double mid = (lo + hi) * 0.5;
                Color candidate = HslToRgb(h, cappedS, mid);
                double candLum = RelativeLuminance(candidate);
                if (ContrastFromLuminance(candLum, darkLum) >= minContrastRatio &&
                    ContrastFromLuminance(candLum, 0.0) >= minContrastRatio)
                {
                    best = candidate;
                    hi = mid;
                }
                else
                {
                    lo = mid;
                }
            }
            return best;
        }

        private static void RgbToHsl(Color c, out double h, out double s, out double l)
        {
            double r = c.R / 255.0;
            double g = c.G / 255.0;
            double b = c.B / 255.0;
            double max = Math.Max(r, Math.Max(g, b));
            double min = Math.Min(r, Math.Min(g, b));
            l = (max + min) * 0.5;
            double d = max - min;
            if (d < 1e-9)
            {
                h = 0.0;
                s = 0.0;
                return;
            }
            s = l > 0.5 ? d / (2.0 - max - min) : d / (max + min);
            if (max == r)
            {
                h = ((g - b) / d + (g < b ? 6.0 : 0.0)) / 6.0;
            }
            else if (max == g)
            {
                h = ((b - r) / d + 2.0) / 6.0;
            }
            else
            {
                h = ((r - g) / d + 4.0) / 6.0;
            }
        }

        private static Color HslToRgb(double h, double s, double l)
        {
            if (s < 1e-9)
            {
                int gray = Math.Max(0, Math.Min(255, (int)Math.Round(l * 255.0)));
                return Color.FromArgb(gray, gray, gray);
            }
            double q = l < 0.5 ? l * (1.0 + s) : l + s - l * s;
            double p = 2.0 * l - q;
            int r = Math.Max(0, Math.Min(255, (int)Math.Round(HueToRgb(p, q, h + 1.0 / 3.0) * 255.0)));
            int g = Math.Max(0, Math.Min(255, (int)Math.Round(HueToRgb(p, q, h) * 255.0)));
            int b = Math.Max(0, Math.Min(255, (int)Math.Round(HueToRgb(p, q, h - 1.0 / 3.0) * 255.0)));
            return Color.FromArgb(r, g, b);
        }

        private static double HueToRgb(double p, double q, double t)
        {
            if (t < 0.0) t += 1.0;
            if (t > 1.0) t -= 1.0;
            if (t < 1.0 / 6.0) return p + (q - p) * 6.0 * t;
            if (t < 1.0 / 2.0) return q;
            if (t < 2.0 / 3.0) return p + (q - p) * (2.0 / 3.0 - t) * 6.0;
            return p;
        }

        private static Color BlendColors(Color from, Color to, double t)
        {
            int r = Math.Max(0, Math.Min(255, (int)Math.Round(from.R + (to.R - from.R) * t)));
            int g = Math.Max(0, Math.Min(255, (int)Math.Round(from.G + (to.G - from.G) * t)));
            int b = Math.Max(0, Math.Min(255, (int)Math.Round(from.B + (to.B - from.B) * t)));
            return Color.FromArgb(r, g, b);
        }

        /// <summary>
        /// Picks contrasting foreground text colour for a chosen fill colour:
        /// luma &lt; 145 selects Colour.paper (fallback white / caller lightFallback);
        /// luma &gt;= 145 selects Colour.primary (fallback black / caller darkFallback).
        /// </summary>
        public Color ChooseContrastingTextColor(Color fill, Color? lightFallback = null, Color? darkFallback = null)
        {
            double luma = PerceptualLuma(fill);
            if (luma < ContrastLumaThreshold)
            {
                Color fallbackLight = lightFallback ?? Color.FromArgb(255, 255, 255);
                if (TryParseHex(Paper, out Color paperCol) && ContrastRatio(paperCol, fill) >= 4.5)
                {
                    return paperCol;
                }
                return fallbackLight;
            }

            Color fallbackDark = darkFallback ?? Color.FromArgb(0, 0, 0);
            if (TryParseHex(Primary, out Color primaryCol) && ContrastRatio(primaryCol, fill) >= 4.5)
            {
                return primaryCol;
            }
            return fallbackDark;
        }

        /// <summary>
        /// Computes the exact Text and/or Fill colour to apply for a swatch given the independent Text/Fill toggles.
        /// </summary>
        public ColorApplicationResult ResolveApplication(
            SwatchKind kind,
            bool applyText,
            bool applyFill,
            Color? lightFallback = null,
            Color? darkFallback = null)
        {
            if (!applyText && !applyFill)
            {
                return new ColorApplicationResult
                {
                    Applied = false,
                    Message = "Select Text, Fill, or both before applying a colour swatch."
                };
            }

            Color swatch = GetColor(kind);
            if (applyText && applyFill)
            {
                return new ColorApplicationResult
                {
                    Applied = true,
                    FillColor = swatch,
                    TextColor = ChooseContrastingTextColor(swatch, lightFallback, darkFallback),
                    Message = $"Applied {kind} fill with contrasting text."
                };
            }
            if (applyFill)
            {
                return new ColorApplicationResult
                {
                    Applied = true,
                    FillColor = swatch,
                    TextColor = null,
                    Message = $"Applied {kind} fill."
                };
            }
            return new ColorApplicationResult
            {
                Applied = true,
                FillColor = null,
                TextColor = swatch,
                Message = $"Applied {kind} text colour."
            };
        }

        public IList<string> Validate()
        {
            var errors = new List<string>();
            foreach (SwatchKind kind in Enum.GetValues(typeof(SwatchKind)))
            {
                string hex = GetHex(kind);
                if (!TryParseHex(hex, out _))
                {
                    errors.Add($"Invalid hex colour for {kind}: '{hex ?? "(null)"}'. Expected #RRGGBB.");
                }
            }
            if (!TryParseHex(Paper, out _))
            {
                errors.Add($"Invalid hex colour for Paper: '{Paper ?? "(null)"}'. Expected #RRGGBB.");
            }
            return errors;
        }

        private static double LinearizeChannel(double c)
        {
            return c <= 0.03928 ? c / 12.92 : Math.Pow((c + 0.055) / 1.055, 2.4);
        }
    }
}
