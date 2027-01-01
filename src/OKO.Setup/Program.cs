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
                else if (a.Equals("--import-profile", StringComparison.OrdinalIgnoreCase))
                {
                    if (!TryReadOptionValue(args, ref i, a, out importProfilePath)) return 2;
                }
                else if (a.Equals("--remove-profile", StringComparison.OrdinalIgnoreCase)) removeProfile = true;
                else if (a.Equals("--data-dir", StringComparison.OrdinalIgnoreCase))
                {
                    if (!TryReadOptionValue(args, ref i, a, out dataDir)) return 2;
                }
                else if (a.Equals("--timezone", StringComparison.OrdinalIgnoreCase))
                {
                    if (!TryReadOptionValue(args, ref i, a, out timeZoneId)) return 2;
                    hasTimeZoneArg = true;
                }
                else if (a.Equals("--timezone-label", StringComparison.OrdinalIgnoreCase))
                {
                    if (!TryReadOptionValue(args, ref i, a, out timeZoneLabel, allowEmpty: true)) return 2;
                    hasTimeZoneArg = true;
                }
                else if (a.Equals("--enable-excel-audit", StringComparison.OrdinalIgnoreCase)) { enableExcelAudit = true; hasExcelAuditArg = true; }
                else if (a.Equals("--disable-excel-audit", StringComparison.OrdinalIgnoreCase)) { enableExcelAudit = false; hasExcelAuditArg = true; }
                else if (a.Equals("--excel-audit", StringComparison.OrdinalIgnoreCase))
                {
                    if (!TryReadOptionValue(args, ref i, a, out string rawVal)) return 2;
                    string val = rawVal.Trim();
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
                else if (a.Equals("--install-dir", StringComparison.OrdinalIgnoreCase))
                {
                    if (!TryReadOptionValue(args, ref i, a, out installDir)) return 2;
                }
                else if (a.Equals("--hosts", StringComparison.OrdinalIgnoreCase))
                {
                    if (!TryReadOptionValue(args, ref i, a, out string rawHosts)) return 2;
                    hosts = new HashSet<string>(
                        rawHosts.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries).Select(x => x.Trim()),
                        StringComparer.OrdinalIgnoreCase);
                }
                else if (a.Equals("--help", StringComparison.OrdinalIgnoreCase) || a.Equals("-h", StringComparison.OrdinalIgnoreCase) || a.Equals("/?", StringComparison.OrdinalIgnoreCase))
                {
                    PrintUsage();
                    return 0;
                }
                else
                {
                    Console.Error.WriteLine($"Unknown option: '{a}'. Run OKOSetup.exe --help for usage.");
                    return 2;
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
                    applyExcelAudit: hasExcelAuditArg);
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
            else if (hasTimeZoneArg || hasExcelAuditArg)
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

        private static bool TryReadOptionValue(string[] args, ref int index, string flagName, out string value, bool allowEmpty = false)
        {
            value = null;
            if (index + 1 >= args.Length)
            {
                Console.Error.WriteLine($"Missing required value for {flagName}.");
                return false;
            }
            string candidate = args[index + 1];
            if (!allowEmpty && (string.IsNullOrWhiteSpace(candidate) || candidate.StartsWith("--", StringComparison.Ordinal)))
            {
                Console.Error.WriteLine($"Missing or invalid value for {flagName}: '{candidate}'.");
                return false;
            }
            if (allowEmpty && candidate.StartsWith("--", StringComparison.Ordinal))
            {
                Console.Error.WriteLine($"Missing value for {flagName} before '{candidate}'.");
                return false;
            }
            index++;
            value = candidate;
            return true;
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
            Console.WriteLine("  --purge-settings                            Also delete %LOCALAPPDATA%\\OKO\\settings.json on uninstall");
            Console.WriteLine("  --quiet                                     Suppress standard output on success");
        }
    }
}
