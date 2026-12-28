using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;

namespace OKO.Setup
{
    public static class Program
    {
        [STAThread]
        public static int Main(string[] args)
        {
            if (args.Length == 0)
            {
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                using (var form = new SetupForm())
                {
                    Application.Run(form);
                }
                return 0;
            }

            bool validate = false;
            bool install = false;
            bool uninstall = false;
            bool status = false;
            bool removeProfile = false;
            bool purgeSettings = false;
            bool quiet = false;
            bool hasTimeZoneArg = false;
            bool hasExcelAuditArg = false;
            bool enableExcelAudit = false;
            bool hasModernUiArg = false;
            bool useModernUi = true;
            string installDir = null;
            string importProfilePath = null;
            string dataDir = null;
            string timeZoneId = null;
            string timeZoneLabel = null;
            HashSet<string> hosts = null;

            for (int i = 0; i < args.Length; i++)
            {
                string a = args[i];
                if (a.Equals("--validate", StringComparison.OrdinalIgnoreCase) || a.Equals("/validate", StringComparison.OrdinalIgnoreCase)) validate = true;
                else if (a.Equals("--install", StringComparison.OrdinalIgnoreCase) || a.Equals("/install", StringComparison.OrdinalIgnoreCase)) install = true;
                else if (a.Equals("--uninstall", StringComparison.OrdinalIgnoreCase) || a.Equals("/uninstall", StringComparison.OrdinalIgnoreCase)) uninstall = true;
                else if (a.Equals("--status", StringComparison.OrdinalIgnoreCase)) status = true;
                else if (a.Equals("--import-profile", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length) importProfilePath = args[++i];
                else if (a.Equals("--remove-profile", StringComparison.OrdinalIgnoreCase)) removeProfile = true;
                else if (a.Equals("--data-dir", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length) dataDir = args[++i];
                else if (a.Equals("--timezone", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length) { timeZoneId = args[++i]; hasTimeZoneArg = true; }
                else if (a.Equals("--timezone-label", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length) { timeZoneLabel = args[++i]; hasTimeZoneArg = true; }
                else if (a.Equals("--enable-excel-audit", StringComparison.OrdinalIgnoreCase)) { enableExcelAudit = true; hasExcelAuditArg = true; }
                else if (a.Equals("--disable-excel-audit", StringComparison.OrdinalIgnoreCase)) { enableExcelAudit = false; hasExcelAuditArg = true; }
                else if (a.Equals("--modern-ui", StringComparison.OrdinalIgnoreCase)) { useModernUi = true; hasModernUiArg = true; }
                else if (a.Equals("--classic-ui", StringComparison.OrdinalIgnoreCase)) { useModernUi = false; hasModernUiArg = true; }
                else if (a.Equals("--ui", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                {
                    string val = args[++i].Trim();
                    if (val.Equals("modern", StringComparison.OrdinalIgnoreCase) ||
                        val.Equals("fluent", StringComparison.OrdinalIgnoreCase) ||
                        val.Equals("on", StringComparison.OrdinalIgnoreCase) ||
                        val.Equals("true", StringComparison.OrdinalIgnoreCase) ||
                        val.Equals("1", StringComparison.OrdinalIgnoreCase))
                    {
                        useModernUi = true;
                        hasModernUiArg = true;
                    }
                    else if (val.Equals("classic", StringComparison.OrdinalIgnoreCase) ||
                             val.Equals("office", StringComparison.OrdinalIgnoreCase) ||
                             val.Equals("off", StringComparison.OrdinalIgnoreCase) ||
                             val.Equals("false", StringComparison.OrdinalIgnoreCase) ||
                             val.Equals("0", StringComparison.OrdinalIgnoreCase))
                    {
                        useModernUi = false;
                        hasModernUiArg = true;
                    }
                    else
                    {
                        Console.Error.WriteLine($"Invalid value for --ui: '{val}'. Expected 'modern' or 'classic'.");
                        return 2;
                    }
                }
                else if (a.Equals("--excel-audit", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                {
                    string val = args[++i].Trim();
                    if (val.Equals("on", StringComparison.OrdinalIgnoreCase) ||
                        val.Equals("true", StringComparison.OrdinalIgnoreCase) ||
                        val.Equals("1", StringComparison.OrdinalIgnoreCase))
                    {
                        enableExcelAudit = true;
                        hasExcelAuditArg = true;
                    }
                    else if (val.Equals("off", StringComparison.OrdinalIgnoreCase) ||
                             val.Equals("false", StringComparison.OrdinalIgnoreCase) ||
                             val.Equals("0", StringComparison.OrdinalIgnoreCase))
                    {
                        enableExcelAudit = false;
                        hasExcelAuditArg = true;
                    }
                    else
                    {
                        Console.Error.WriteLine($"Invalid value for --excel-audit: '{val}'. Expected 'on' or 'off'.");
                        return 2;
                    }
                }
                else if (a.Equals("--purge-settings", StringComparison.OrdinalIgnoreCase)) purgeSettings = true;
                else if (a.Equals("--quiet", StringComparison.OrdinalIgnoreCase) || a.Equals("-q", StringComparison.OrdinalIgnoreCase)) quiet = true;
                else if (a.Equals("--install-dir", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length) installDir = args[++i];
                else if (a.Equals("--hosts", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                {
                    hosts = new HashSet<string>(
                        args[++i].Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries).Select(x => x.Trim()),
                        StringComparer.OrdinalIgnoreCase);
                }
                else if (a.Equals("--help", StringComparison.OrdinalIgnoreCase) || a.Equals("-h", StringComparison.OrdinalIgnoreCase) || a.Equals("/?", StringComparison.OrdinalIgnoreCase))
                {
                    PrintUsage();
                    return 0;
                }
            }

            SetupReport report;
            if (validate)
            {
                report = InstallerEngine.ValidateOnly(installDir);
            }
            else if (install)
            {
                report = InstallerEngine.Install(
                    installDir,
                    hosts,
                    timeZoneId,
                    timeZoneLabel,
                    applyTimeZone: hasTimeZoneArg,
                    dataDirOverride: dataDir,
                    enableExcelAudit: enableExcelAudit,
                    applyExcelAudit: hasExcelAuditArg,
                    useModernUi: useModernUi,
                    applyModernUi: hasModernUiArg);
            }
            else if (uninstall)
            {
                report = InstallerEngine.Uninstall(installDir, purgeSettings);
            }
            else if (status)
            {
                report = InstallerEngine.GetStatus(installDir);
            }
            else if (!string.IsNullOrWhiteSpace(importProfilePath))
            {
                report = InstallerEngine.ImportProfile(importProfilePath, dataDir);
            }
            else if (removeProfile)
            {
                report = InstallerEngine.RemoveImportedProfile(dataDir);
            }
            else if (hasTimeZoneArg || hasExcelAuditArg || hasModernUiArg)
            {
                report = new SetupReport { Success = true };
                if (hasTimeZoneArg)
                {
                    SetupReport tzRep = InstallerEngine.SaveTimeZonePreference(timeZoneId, timeZoneLabel, dataDir);
                    foreach (string line in tzRep.Lines) report.Log(line);
                    if (!tzRep.Success)
                    {
                        foreach (string err in tzRep.Errors) report.Errors.Add(err);
                        report.Success = false;
                    }
                }
                if (hasExcelAuditArg)
                {
                    SetupReport audRep = InstallerEngine.SaveExcelAuditPreference(enableExcelAudit, dataDir);
                    foreach (string line in audRep.Lines) report.Log(line);
                    if (!audRep.Success)
                    {
                        foreach (string err in audRep.Errors) report.Errors.Add(err);
                        report.Success = false;
                    }
                }
                if (hasModernUiArg)
                {
                    SetupReport uiRep = InstallerEngine.SaveModernUiPreference(useModernUi, dataDir);
                    foreach (string line in uiRep.Lines) report.Log(line);
                    if (!uiRep.Success)
                    {
                        foreach (string err in uiRep.Errors) report.Errors.Add(err);
                        report.Success = false;
                    }
                }
            }
            else
            {
                PrintUsage();
                return 2;
            }

            if (!quiet || !report.Success)
            {
                Console.WriteLine(report.FormatText());
            }
            return report.Success ? 0 : 1;
        }

        private static void PrintUsage()
        {
            Console.WriteLine("OKO Windows Installer");
            Console.WriteLine("Usage:");
            Console.WriteLine("  OKOSetup.exe                        Launch interactive GUI installer");
            Console.WriteLine("  OKOSetup.exe --validate             Validation-only mode (read-only; zero system changes)");
            Console.WriteLine("  OKOSetup.exe --install [options]    Install per-user COM add-ins under HKCU");
            Console.WriteLine("  OKOSetup.exe --uninstall [options]  Remove OKO files and HKCU registry keys only");
            Console.WriteLine("  OKOSetup.exe --status               Show current per-user installation, profile, and time zone status");
            Console.WriteLine("  OKOSetup.exe --import-profile <f>   Validate and import a profile.json (or OfficeProfile.ini)");
            Console.WriteLine("  OKOSetup.exe --remove-profile       Remove local profile.json and return to Neutral Default");
            Console.WriteLine();
            Console.WriteLine("Options:");
            Console.WriteLine("  --install-dir <path>                        Override default %LOCALAPPDATA%\\OKO\\bin");
            Console.WriteLine("  --data-dir <path>                           Override default %LOCALAPPDATA%\\OKO for profile/settings");
            Console.WriteLine("  --hosts excel,word,powerpoint,outlook       Limit installation to selected desktop hosts");
            Console.WriteLine("  --timezone <id|system>                      Pin a Windows time zone ID or use 'system' (automatic)");
            Console.WriteLine("  --timezone-label <label>                    Optional short display label (blank = auto from time zone)");
            Console.WriteLine("  --enable-excel-audit                        Enable the optional OKO XL Excel audit & visualisation tab (off by default)");
            Console.WriteLine("  --disable-excel-audit                       Hide the optional OKO XL Excel audit & visualisation tab");
            Console.WriteLine("  --excel-audit <on|off>                      Explicitly enable or disable the OKO XL tab");
            Console.WriteLine("  --modern-ui                                 Enable Modern UI (custom Fluent Ribbon icons & themed dialogs; default)");
            Console.WriteLine("  --classic-ui                                Use Classic Office UI (native Office icons & standard dialogs)");
            Console.WriteLine("  --ui <modern|classic>                       Explicitly choose Modern UI or Classic Office UI");
            Console.WriteLine("  --purge-settings                            Also delete %LOCALAPPDATA%\\OKO\\settings.json on uninstall");
            Console.WriteLine("  --quiet                                     Suppress standard output on success");
        }
    }
}
