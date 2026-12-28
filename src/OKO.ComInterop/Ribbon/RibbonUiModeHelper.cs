using System;
using System.Collections.Generic;
using System.IO;
using System.Xml;
using System.Xml.Linq;

namespace OKO.ComInterop.Ribbon
{
    /// <summary>
    /// Single-source RibbonX XML transformer switching cleanly between Classic Office <c>imageMso</c>
    /// icons and OKO Modern UI <c>getImage="GetRibbonImage"</c> custom Fluent vector icons without
    /// duplicating XML files or modifying built-in Office <c>idMso</c> controls.
    /// </summary>
    public static class RibbonUiModeHelper
    {
        public const string ModernImageCallbackName = "GetRibbonImage";

        private static readonly HashSet<string> ImageCapableElements = new HashSet<string>(StringComparer.Ordinal)
        {
            "button",
            "toggleButton",
            "menu",
            "dynamicMenu",
            "splitButton"
        };

        private static readonly HashSet<string> KnownLargeControlIds = new HashSet<string>(StringComparer.Ordinal)
        {
            // Excel
            "mnuMoreFormats",
            "tglExcelPaintCellFill",
            "tglExcelPaintCellFillText",
            "btnXlScanWorkbook",
            "btnXlFormulaMap",
            "btnXlDepGraph",
            "btnXlTracePrec",
            "btnXlTraceDep",
            "btnXlCompare",
            "btnXlPasteRefComment",
            // Word
            "btnWordApplyDefaultTable",
            // PowerPoint
            "btnPptApplyDefaultTable",
            // Classic Outlook
            "btnComposeHomePasteFmt",
            "btnComposeHomeManagePrompts",
            "btnOlPasteFormat",
            "btnOlPasteFormatOverwrite",
            "btnOlFormatSel",
            "btnOlApplyDefaultTable",
            "btnOlManagePrompts",
            "btnExpPasteFmt",
            "btnExpPasteFmtOverwrite",
            "btnExpFormatSel",
            "btnExpManagePrompts",
            "btnExpClearTaskbarBadge",
            "btnReadHomeRespond",
            "btnReadRespond",
            "btnReadManagePrompts"
        };

        public static bool IsKnownLargeControlId(string controlId)
        {
            return !string.IsNullOrEmpty(controlId) && KnownLargeControlIds.Contains(controlId);
        }

        /// <summary>
        /// Rewrites custom controls carrying <c>imageMso</c> (and not <c>idMso</c>) to use
        /// <c>getImage="GetRibbonImage"</c> when <paramref name="useModernUi"/> is true.
        /// Returns <paramref name="ribbonXml"/> unchanged when <paramref name="useModernUi"/> is false.
        /// </summary>
        public static string ApplyUiMode(string ribbonXml, bool useModernUi)
        {
            if (!useModernUi || string.IsNullOrWhiteSpace(ribbonXml))
            {
                return ribbonXml;
            }

            try
            {
                var settings = new XmlReaderSettings
                {
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null
                };

                XDocument doc;
                using (var sr = new StringReader(ribbonXml))
                using (var xr = XmlReader.Create(sr, settings))
                {
                    doc = XDocument.Load(xr, LoadOptions.PreserveWhitespace);
                }

                bool modified = false;
                foreach (XElement el in doc.Descendants())
                {
                    if (!ImageCapableElements.Contains(el.Name.LocalName)) continue;
                    if (el.Attribute("idMso") != null) continue; // Never alter built-in Office controls

                    XAttribute imgMso = el.Attribute("imageMso");
                    bool isModelRoleMenuBtn =
                        imgMso == null &&
                        el.Name.LocalName == "button" &&
                        string.Equals((string)el.Attribute("onAction"), "OnModelRoleAction", StringComparison.Ordinal);

                    if (imgMso == null && !isModelRoleMenuBtn) continue;

                    if (imgMso != null) imgMso.Remove();
                    if (el.Attribute("getImage") == null && el.Attribute("image") == null)
                    {
                        el.SetAttributeValue("getImage", ModernImageCallbackName);
                    }
                    modified = true;
                }

                if (!modified) return ribbonXml;
                return doc.Declaration != null
                    ? doc.Declaration + Environment.NewLine + doc.Root
                    : doc.ToString(SaveOptions.DisableFormatting);
            }
            catch
            {
                // Fail-safe: fall back to the verified Classic XML if anything unexpected occurs
                return ribbonXml;
            }
        }
    }
}
