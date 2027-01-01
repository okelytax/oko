using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Text;

namespace OKO.Core
{
    /// <summary>
    /// Lightweight, 100%-offline, in-memory diagnostic ring buffer for OKO add-ins.
    /// Zero disk writes, zero network calls, zero telemetry; captures the most recent 200
    /// lifecycle or COM warnings/exceptions so users and contributors can copy diagnostics
    /// from "Build info" or error dialogs when troubleshooting.
    /// </summary>
    public static class OkoDiagnostics
    {
        private const int MaxEntries = 200;
        private static readonly object Sync = new object();
        private static readonly string[] Buffer = new string[MaxEntries];
        private static int _head;
        private static int _count;

        public static void LogInfo(string area, string message)
        {
            Record("INFO", area, message, null);
        }

        public static void LogWarning(string area, string message)
        {
            Record("WARN", area, message, null);
        }

        public static void LogException(string area, Exception ex, string context = null)
        {
            if (ex == null) return;
            Record("ERR", area, context, ex);
        }

        public static string FormatReport(string hostName = null)
        {
            var sb = new StringBuilder();
            sb.AppendLine($"OKO Diagnostics ({(string.IsNullOrWhiteSpace(hostName) ? "Office" : hostName)}, v{BuildMetadata.Version}, built {BuildMetadata.BuildDate})");
            sb.AppendLine("Mode: 100% offline in-memory ring buffer (zero disk writes, zero telemetry)");
            sb.AppendLine("------------------------------------------------------------------------");

            string[] snapshot = GetSnapshot();
            if (snapshot.Length == 0)
            {
                sb.AppendLine("(No warnings or errors recorded in this session.)");
                return sb.ToString();
            }

            foreach (string line in snapshot)
            {
                sb.AppendLine(line);
            }
            return sb.ToString();
        }

        public static string[] GetSnapshot()
        {
            lock (Sync)
            {
                var result = new string[_count];
                int start = (_head - _count + MaxEntries) % MaxEntries;
                for (int i = 0; i < _count; i++)
                {
                    result[i] = Buffer[(start + i) % MaxEntries];
                }
                return result;
            }
        }

        public static void Clear()
        {
            lock (Sync)
            {
                Array.Clear(Buffer, 0, Buffer.Length);
                _head = 0;
                _count = 0;
            }
        }

        private static void Record(string level, string area, string message, Exception ex)
        {
            string ts = DateTimeOffset.UtcNow.ToString("HH:mm:ss.fff", CultureInfo.InvariantCulture);
            string safeArea = string.IsNullOrWhiteSpace(area) ? "OKO" : area.Trim();
            var sb = new StringBuilder();
            sb.Append('[').Append(ts).Append("Z] [").Append(level).Append("] [").Append(safeArea).Append("] ");
            if (!string.IsNullOrWhiteSpace(message))
            {
                sb.Append(message.Trim());
            }
            if (ex != null)
            {
                if (!string.IsNullOrWhiteSpace(message)) sb.Append(" | ");
                sb.Append(ex.GetType().Name);
                sb.Append(" (0x").Append(ex.HResult.ToString("X8", CultureInfo.InvariantCulture)).Append("): ");
                sb.Append(SanitizeOneLine(ex.Message));
                if (ex.InnerException != null)
                {
                    sb.Append(" -> ").Append(ex.InnerException.GetType().Name).Append(": ")
                      .Append(SanitizeOneLine(ex.InnerException.Message));
                }
            }

            string entry = sb.ToString();
            lock (Sync)
            {
                Buffer[_head] = entry;
                _head = (_head + 1) % MaxEntries;
                if (_count < MaxEntries) _count++;
            }

#if DEBUG
            try { Debug.WriteLine("[OKO] " + entry); } catch { }
#endif
        }

        private static string SanitizeOneLine(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            string cleaned = text.Replace("\r", " ").Replace("\n", " ").Trim();
            return cleaned.Length > 240 ? cleaned.Substring(0, 240) + "..." : cleaned;
        }
    }
}
