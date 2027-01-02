using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml.Linq;

namespace OKO.Core.Excel
{
    /// <summary>
    /// Builds Office 2009/07 CustomUI dynamicMenu XML payloads for the OKO LAMBDA tab:
    /// 1) Install Name dropdown listing every installable name grouped by category with live installation markers.
    /// 2) Extension Packs dropdown listing local packs (such as Okely Tax Review) and one-click template actions.
    /// </summary>
    public static class LambdaRibbonMenuBuilder
    {
        public const string CustomUiNamespace = "http://schemas.microsoft.com/office/2009/07/customui";

        public static string BuildInstallCatalogMenuXml(
            IReadOnlyList<DefinedNameSpec> catalog,
            ISet<string> installedWorkbookNames)
        {
            XNamespace ns = CustomUiNamespace;
            var installed = installedWorkbookNames ?? new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var menu = new XElement(ns + "menu");

            // Top bulk actions
            menu.Add(new XElement(ns + "button",
                new XAttribute("id", "dynLamMultiPicker"),
                new XAttribute("label", EscapeRibbonLabel("Select Multiple Names...")),
                new XAttribute("imageMso", "NameDefine"),
                new XAttribute("onAction", "OnLambdaAction"),
                new XAttribute("tag", "AddNames"),
                new XAttribute("screentip", "Multi-select name picker"),
                new XAttribute("supertip", "Open the full checkbox picker to install multiple OKO, imported, or extension pack names at once with dependency checks.")));

            menu.Add(new XElement(ns + "button",
                new XAttribute("id", "dynLamInstallAllBuiltIn"),
                new XAttribute("label", EscapeRibbonLabel($"Install All Built-in Names ({DefinedNameCatalog.PickerNames.Count})")),
                new XAttribute("imageMso", "AcceptInvitation"),
                new XAttribute("onAction", "OnLambdaAction"),
                new XAttribute("tag", "InstallAllBuiltIn"),
                new XAttribute("screentip", "Install all 29 built-in names"),
                new XAttribute("supertip", "Install all 29 built-in OKO constants and LAMBDA functions into the active workbook in dependency order.")));

            if (catalog != null && catalog.Count > 0)
            {
                var usedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
                {
                    "dynLamMultiPicker",
                    "dynLamInstallAllBuiltIn"
                };

                var groups = catalog
                    .GroupBy(s => string.IsNullOrWhiteSpace(s.Category) ? "Other" : s.Category.Trim(), StringComparer.OrdinalIgnoreCase);

                int sepIdx = 0;
                int btnIdx = 0;
                foreach (var group in groups)
                {
                    sepIdx++;
                    menu.Add(new XElement(ns + "menuSeparator",
                        new XAttribute("id", "dynLamSep" + sepIdx),
                        new XAttribute("title", EscapeRibbonLabel(group.Key))));

                    foreach (DefinedNameSpec spec in group)
                    {
                        btnIdx++;
                        bool isInstalled = installed.Contains(spec.Name);
                        string suffix = string.Empty;
                        if (isInstalled)
                        {
                            suffix = " [Installed]";
                        }
                        else if (spec.RequiresCompanionSheet)
                        {
                            suffix = " [With Sheet]";
                        }
                        else if (spec.HasOptionalCompanionSheet)
                        {
                            suffix = " [Standalone / Sheet]";
                        }

                        string labelText = (isInstalled ? "[OK] " : string.Empty) + spec.Name + suffix;
                        string id = MakeUniqueId("dynLamItem_" + btnIdx + "_" + spec.Name, usedIds);

                        var tip = new StringBuilder();
                        tip.Append(DefinedNameCatalog.FormatSignature(spec));
                        if (!string.IsNullOrWhiteSpace(spec.Description))
                        {
                            tip.Append("\n").Append(spec.Description.Trim());
                        }
                        if (spec.Dependencies != null && spec.Dependencies.Length > 0)
                        {
                            tip.Append("\nRequires: ").Append(string.Join(", ", spec.Dependencies));
                        }
                        if (spec.RequiresCompanionSheet)
                        {
                            tip.Append("\nCopies companion sheet(s): ").Append(string.Join(", ", spec.RequiredCompanionSheets));
                        }
                        else if (spec.HasOptionalCompanionSheet)
                        {
                            tip.Append("\nWorks standalone (zero-sheet) or with optional sheet: ").Append(string.Join(", ", spec.RequiredCompanionSheets));
                        }

                        menu.Add(new XElement(ns + "button",
                            new XAttribute("id", id),
                            new XAttribute("label", EscapeRibbonLabel(labelText)),
                            new XAttribute("imageMso", isInstalled ? "AcceptInvitation" : (spec.IsLambda ? "FunctionWizard" : "NameDefine")),
                            new XAttribute("onAction", "OnLambdaQuickInstall"),
                            new XAttribute("tag", spec.Name),
                            new XAttribute("screentip", spec.Name),
                            new XAttribute("supertip", tip.ToString())));
                    }
                }
            }

            return menu.ToString(SaveOptions.DisableFormatting);
        }

        public static string BuildExtensionPacksMenuXml(IReadOnlyList<LoadedLambdaPack> packs)
        {
            XNamespace ns = CustomUiNamespace;
            var menu = new XElement(ns + "menu");
            var usedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (packs == null || packs.Count == 0)
            {
                menu.Add(new XElement(ns + "button",
                    new XAttribute("id", "dynPackEmptyHint"),
                    new XAttribute("label", EscapeRibbonLabel("No extension packs installed (e.g. Okely Tax Review)")),
                    new XAttribute("enabled", "false")));
            }
            else
            {
                int packIdx = 0;
                foreach (LoadedLambdaPack pack in packs)
                {
                    packIdx++;
                    string headerTitle = pack.IsAvailableOnDisk
                        ? pack.DisplayLabel
                        : pack.DisplayLabel + " [Folder Missing]";
                    menu.Add(new XElement(ns + "menuSeparator",
                        new XAttribute("id", "dynPackSep" + packIdx),
                        new XAttribute("title", EscapeRibbonLabel(headerTitle))));

                    if (!pack.IsAvailableOnDisk)
                    {
                        menu.Add(new XElement(ns + "button",
                            new XAttribute("id", MakeUniqueId("dynPackMissing_" + packIdx, usedIds)),
                            new XAttribute("label", EscapeRibbonLabel("Folder unavailable: open Manage Packs to relink or remove")),
                            new XAttribute("enabled", "false")));
                        continue;
                    }

                    int tplIdx = 0;
                    foreach (LoadedLambdaPackTemplate tpl in pack.Templates)
                    {
                        tplIdx++;
                        var subMenu = new XElement(ns + "menu",
                            new XAttribute("id", MakeUniqueId($"dynPackTpl_{packIdx}_{tplIdx}", usedIds)),
                            new XAttribute("label", EscapeRibbonLabel($"{tpl.Title} ({tpl.Specs.Count})")),
                            new XAttribute("imageMso", "ImportExcel"),
                            new XAttribute("screentip", tpl.FileName),
                            new XAttribute("supertip", string.IsNullOrWhiteSpace(tpl.Description)
                                ? $"Install LAMBDAs and optional companion sheet from {tpl.FileName}."
                                : tpl.Description));

                        string tplPayload = pack.Record.PackId + "|" + tpl.FileName;

                        if (tpl.HasSheetBackedNames)
                        {
                            string sheetSummary = tpl.CompanionSheets.Count > 0
                                ? " (" + string.Join(", ", tpl.CompanionSheets) + ")"
                                : string.Empty;
                            subMenu.Add(new XElement(ns + "button",
                                new XAttribute("id", MakeUniqueId($"dynPackFull_{packIdx}_{tplIdx}", usedIds)),
                                new XAttribute("label", EscapeRibbonLabel("Install All Names + Explanatory Sheet" + sheetSummary)),
                                new XAttribute("imageMso", "SheetInsert"),
                                new XAttribute("onAction", "OnLambdaPackAction"),
                                new XAttribute("tag", "InstallTemplateWithSheet|" + tplPayload),
                                new XAttribute("supertip", $"Install all {tpl.Specs.Count} defined name(s) from {tpl.FileName} and copy its companion sheet(s) if missing.")));
                        }

                        if (tpl.HasStandaloneNames)
                        {
                            subMenu.Add(new XElement(ns + "button",
                                new XAttribute("id", MakeUniqueId($"dynPackStand_{packIdx}_{tplIdx}", usedIds)),
                                new XAttribute("label", EscapeRibbonLabel("Install Standalone LAMBDAs Only (No Sheet)")),
                                new XAttribute("imageMso", "FunctionWizard"),
                                new XAttribute("onAction", "OnLambdaPackAction"),
                                new XAttribute("tag", "InstallTemplateStandalone|" + tplPayload),
                                new XAttribute("supertip", $"Install zero-sheet standalone LAMBDA function(s) from {tpl.FileName} without adding worksheets.")));
                        }

                        subMenu.Add(new XElement(ns + "menuSeparator",
                            new XAttribute("id", MakeUniqueId($"dynPackFnSep_{packIdx}_{tplIdx}", usedIds)),
                            new XAttribute("title", "Individual Functions")));

                        int fnIdx = 0;
                        foreach (DefinedNameSpec spec in tpl.Specs)
                        {
                            fnIdx++;
                            string modeNote = spec.RequiresCompanionSheet ? " [Needs Sheet]" : (spec.HasOptionalCompanionSheet ? " [Standalone]" : string.Empty);
                            subMenu.Add(new XElement(ns + "button",
                                new XAttribute("id", MakeUniqueId($"dynPackFn_{packIdx}_{tplIdx}_{fnIdx}", usedIds)),
                                new XAttribute("label", EscapeRibbonLabel(spec.Name + modeNote)),
                                new XAttribute("imageMso", spec.IsLambda ? "FunctionWizard" : "NameDefine"),
                                new XAttribute("onAction", "OnLambdaQuickInstall"),
                                new XAttribute("tag", spec.Name),
                                new XAttribute("screentip", spec.Name),
                                new XAttribute("supertip", DefinedNameCatalog.FormatSignature(spec) + "\n" + spec.Description)));
                        }

                        menu.Add(subMenu);
                    }
                }
            }

            menu.Add(new XElement(ns + "menuSeparator",
                new XAttribute("id", "dynPackActionsSep"),
                new XAttribute("title", "Manage Packs")));

            menu.Add(new XElement(ns + "button",
                new XAttribute("id", "dynPackInstallZip"),
                new XAttribute("label", EscapeRibbonLabel("Install Pack from ZIP (e.g. Okely Tax Review)...")),
                new XAttribute("imageMso", "FileOpen"),
                new XAttribute("onAction", "OnLambdaAction"),
                new XAttribute("tag", "InstallPackZip"),
                new XAttribute("supertip", "Install a local .zip release such as OkelyTaxReview-*-templates.zip (verifies manifest.json SHA-256 hashes offline).")));

            menu.Add(new XElement(ns + "button",
                new XAttribute("id", "dynPackLinkFolder"),
                new XAttribute("label", EscapeRibbonLabel("Link Local Pack Folder...")),
                new XAttribute("imageMso", "ImportExcel"),
                new XAttribute("onAction", "OnLambdaAction"),
                new XAttribute("tag", "LinkPackFolder"),
                new XAttribute("supertip", "Link a local folder containing Okely Tax Review or custom .xlsx/.xlsm LAMBDA templates for automatic discovery.")));

            menu.Add(new XElement(ns + "button",
                new XAttribute("id", "dynPackManage"),
                new XAttribute("label", EscapeRibbonLabel("Manage Installed Packs...")),
                new XAttribute("imageMso", "ControlsGallery"),
                new XAttribute("onAction", "OnLambdaAction"),
                new XAttribute("tag", "ManagePacks"),
                new XAttribute("supertip", "View installed extension packs, inspect SHA-256 status, refresh linked folders, or remove packs.")));

            return menu.ToString(SaveOptions.DisableFormatting);
        }

        public static string EscapeRibbonLabel(string label)
        {
            if (string.IsNullOrEmpty(label)) return string.Empty;
            return label.Replace("&", "&&");
        }

        private static string MakeUniqueId(string raw, HashSet<string> usedIds)
        {
            var sb = new StringBuilder(raw.Length);
            for (int i = 0; i < raw.Length; i++)
            {
                char ch = raw[i];
                if ((ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '_')
                {
                    sb.Append(ch);
                }
                else
                {
                    sb.Append('_');
                }
            }
            if (sb.Length == 0 || char.IsDigit(sb[0])) sb.Insert(0, 'x');
            string baseId = sb.ToString();
            if (baseId.Length > 64) baseId = baseId.Substring(0, 64);

            string candidate = baseId;
            int suffix = 2;
            while (!usedIds.Add(candidate))
            {
                candidate = baseId + "_" + suffix++;
            }
            return candidate;
        }
    }
}
