using System;
using System.Collections.Generic;
using System.Globalization;

namespace OKO.Shared
{
    /// <summary>
    /// Single source of truth for Windows time-zone short display labels shared by OKO.Core and OKO.Setup.
    /// </summary>
    internal static class TimeZoneLabelCatalog
    {
        private static readonly Dictionary<string, string> KnownShortLabels =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "W. Australia Standard Time", "Perth" },
                { "AUS Eastern Standard Time", "Sydney" },
                { "E. Australia Standard Time", "Brisbane" },
                { "Cen. Australia Standard Time", "Adelaide" },
                { "AUS Central Standard Time", "Darwin" },
                { "Tasmania Standard Time", "Hobart" },
                { "New Zealand Standard Time", "Auckland" },
                { "Singapore Standard Time", "Singapore" },
                { "Tokyo Standard Time", "Tokyo" },
                { "China Standard Time", "Beijing" },
                { "Korea Standard Time", "Seoul" },
                { "India Standard Time", "India" },
                { "Arabian Standard Time", "Dubai" },
                { "GMT Standard Time", "London" },
                { "UTC", "UTC" },
                { "Greenwich Standard Time", "GMT" },
                { "Romance Standard Time", "Paris" },
                { "W. Europe Standard Time", "Berlin" },
                { "Central Europe Standard Time", "Prague" },
                { "Central European Standard Time", "Warsaw" },
                { "South Africa Standard Time", "Johannesburg" },
                { "Eastern Standard Time", "New York" },
                { "Central Standard Time", "Chicago" },
                { "Mountain Standard Time", "Denver" },
                { "Pacific Standard Time", "Los Angeles" },
                { "US Mountain Standard Time", "Phoenix" },
                { "Alaskan Standard Time", "Anchorage" },
                { "Hawaiian Standard Time", "Honolulu" },
                { "Atlantic Standard Time", "Halifax" },
                { "E. South America Standard Time", "Sao Paulo" }
            };

        public static string ResolveAutoLabel(string timeZoneId)
        {
            TimeZoneInfo tz = TimeZoneInfo.Local;
            if (!string.IsNullOrWhiteSpace(timeZoneId) &&
                !string.Equals(timeZoneId.Trim(), "SYSTEM", StringComparison.OrdinalIgnoreCase))
            {
                try { tz = TimeZoneInfo.FindSystemTimeZoneById(timeZoneId.Trim()); }
                catch { tz = TimeZoneInfo.Local; }
            }
            return ResolveAutoLabel(tz);
        }

        public static string ResolveAutoLabel(TimeZoneInfo tz)
        {
            if (tz == null) tz = TimeZoneInfo.Local;
            if (!string.IsNullOrWhiteSpace(tz.Id) && KnownShortLabels.TryGetValue(tz.Id, out string mapped))
            {
                return mapped;
            }

            string display = tz.DisplayName ?? string.Empty;
            int closeParen = display.IndexOf(')');
            string remainder = closeParen >= 0 && closeParen + 1 < display.Length
                ? display.Substring(closeParen + 1).Trim()
                : display.Trim();

            if (!string.IsNullOrWhiteSpace(remainder))
            {
                if (remainder.StartsWith("Coordinated Universal Time", StringComparison.OrdinalIgnoreCase))
                {
                    return "UTC";
                }
                int sep = remainder.IndexOfAny(new[] { ',', ';', '/' });
                string firstToken = (sep > 0 ? remainder.Substring(0, sep) : remainder).Trim();
                if (!string.IsNullOrWhiteSpace(firstToken) &&
                    firstToken.Length <= LocalPathGuard.MaxTimeZoneLabelLength &&
                    !firstToken.StartsWith("UTC", StringComparison.OrdinalIgnoreCase))
                {
                    return firstToken;
                }
            }

            TimeSpan offset = tz.GetUtcOffset(DateTimeOffset.UtcNow);
            if (offset == TimeSpan.Zero) return "UTC";
            string sign = offset < TimeSpan.Zero ? "-" : "+";
            TimeSpan abs = offset.Duration();
            return string.Format(CultureInfo.InvariantCulture, "UTC{0}{1:00}:{2:00}", sign, (int)abs.TotalHours, abs.Minutes);
        }
    }
}
