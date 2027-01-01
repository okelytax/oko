using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using Microsoft.Win32;

namespace OKO.IntegrationTests
{
    internal sealed class IntegrationContext
    {
        public string WorkDir { get; set; }
        public string DisposableInstallDir { get; set; }
        public string DisposableDataDir { get; set; }
        public string SetupExePath { get; set; }
        public string OutlookProfileName { get; set; }
        public List<string> Results { get; } = new List<string>();
        public int Passed { get; set; }
        public int Failed { get; set; }
        public int Skipped { get; set; }
        public bool DirectOffice { get; set; }
        private readonly List<object> _directAddIns = new List<object>();

        public object CreateDirectAddIn(string host, object app)
        {
            var assembly = System.Reflection.Assembly.Load(File.ReadAllBytes(Path.Combine(DisposableInstallDir, "OKO." + host + ".dll")));
            object instance = Activator.CreateInstance(assembly.GetType("OKO." + host + "." + host + "AddIn", true));
            object[] args = { app, OKO.ComInterop.ext_ConnectMode.ext_cm_External, new object(), new object[0] };
            instance.GetType().GetMethod("OnConnection").Invoke(instance, args);
            _directAddIns.Add(instance);
            Pass(host, "Unregistered add-in attached to disposable host instance (startup loading not tested)");
            return instance;
        }

        public void DisconnectDirectAddIns()
        {
            foreach (object instance in _directAddIns)
            {
                try { instance.GetType().GetMethod("OnDisconnection").Invoke(instance, new object[] { OKO.ComInterop.ext_DisconnectMode.ext_dm_UserClosed, new object[0] }); } catch { }
            }
            _directAddIns.Clear();
        }

        public void Pass(string host, string name, string detail = "")
        {
            Passed++;
            string line = $"[PASS] [{host}] {name}" + (string.IsNullOrEmpty(detail) ? "" : " — " + detail);
            Results.Add(line);
            Console.WriteLine(line);
        }

        public void Fail(string host, string name, string detail)
        {
            Failed++;
            string line = $"[FAIL] [{host}] {name} — {detail}";
            Results.Add(line);
            Console.WriteLine(line);
        }

        public void Skip(string host, string name, string reason)
        {
            Skipped++;
            string line = $"[SKIP] [{host}] {name} — {reason}";
            Results.Add(line);
            Console.WriteLine(line);
        }

        public void Check(string host, string name, bool condition, string detailOnFail, string detailOnPass = "")
        {
            if (condition) Pass(host, name, detailOnPass);
            else Fail(host, name, detailOnFail);
        }

        public static void ValidateRibbonXml(string xml)
        {
            if (string.IsNullOrWhiteSpace(xml)) throw new Exception("Ribbon XML is empty.");
            XDocument doc = XDocument.Parse(xml);
            if (doc.Root == null || doc.Root.Name.LocalName != "customUI")
            {
                throw new Exception("Ribbon XML root element is not <customUI>.");
            }
        }
    }

    public static class Program
    {
        [STAThread]
        public static int Main(string[] args)
        {
            string setupExe = null;
            string hostsFilter = "all";
            string outlookProfile = null;
            string testFilter = null;
            string repoRoot = null;
            string configuration = "Release";
            bool liveOffice = false;
            bool directOffice = false;
            bool listOnly = false;

            for (int i = 0; i < args.Length; i++)
            {
                if (args[i] == "--setup-exe" && i + 1 < args.Length) setupExe = args[++i];
                else if (args[i] == "--hosts" && i + 1 < args.Length) hostsFilter = args[++i].ToLowerInvariant();
                else if (args[i] == "--outlook-profile" && i + 1 < args.Length) outlookProfile = args[++i];
                else if (args[i] == "--filter" && i + 1 < args.Length) testFilter = args[++i];
                else if (args[i] == "--repo-root" && i + 1 < args.Length) repoRoot = args[++i];
                else if (args[i] == "--configuration" && i + 1 < args.Length) configuration = args[++i];
                else if (args[i] == "--list") listOnly = true;
                else if (args[i] == "--live-office") liveOffice = true;
                else if (args[i] == "--direct-office") directOffice = true;
                else
                {
                    Console.Error.WriteLine($"ERROR: Unknown or incomplete argument: {args[i]}");
                    return 2;
                }
            }

            bool hasSetupExe = !string.IsNullOrWhiteSpace(setupExe) && File.Exists(setupExe);
            bool useBuildOutputs = !string.IsNullOrWhiteSpace(repoRoot) && Directory.Exists(repoRoot);

            if (!listOnly && !hasSetupExe && !useBuildOutputs)
            {
                Console.WriteLine("ERROR: Provide --setup-exe <path-to-OKOSetup.exe> (or --repo-root <path> for fast build-output mode).");
                return 2;
            }

            // Safe adapter/package regressions never register add-ins or start Office.
            if (liveOffice && directOffice) { Console.WriteLine("Choose one Office test mode."); return 2; }
            if (directOffice && Process.GetProcesses().Any(p => RequiredDirectHosts(hostsFilter).Contains(p.ProcessName, StringComparer.OrdinalIgnoreCase)))
            { Console.WriteLine("BLOCKED: Close the target Office host before testing disposable instances. No Office process was started."); return 2; }
            if (!liveOffice)
            {
                return SafeRegressionTests.Run(
                    hasSetupExe ? Path.GetFullPath(setupExe) : null,
                    directOffice,
                    hostsFilter,
                    testFilter,
                    listOnly,
                    useBuildOutputs ? Path.GetFullPath(repoRoot) : null,
                    configuration);
            }
            if (!hasSetupExe)
            {
                Console.WriteLine("ERROR: --live-office requires --setup-exe <path-to-OKOSetup.exe>");
                return 2;
            }
            string unsafeReason = GetUnsafeDesktopReason();
            if (unsafeReason != null)
            {
                Console.WriteLine("BLOCKED: " + unsafeReason + " Use a separate disposable Windows account or VM. No installation was attempted.");
                return 2;
            }

            string workDir = Path.Combine(Path.GetTempPath(), "OKO_IntTest_" + Guid.NewGuid().ToString("N"));
            string installDir = Path.Combine(workDir, "install");
            string dataDir = Path.Combine(workDir, "data");
            Directory.CreateDirectory(workDir);
            Directory.CreateDirectory(dataDir);

            // Isolate settings strictly to disposable data folder and disable modal MessageBox waits during automated tests
            Environment.SetEnvironmentVariable("OKO_DATA_DIR", dataDir);
            Environment.SetEnvironmentVariable("OKO_HEADLESS", "1");

            var ctx = new IntegrationContext
            {
                WorkDir = workDir,
                DisposableInstallDir = installDir,
                DisposableDataDir = dataDir,
                SetupExePath = Path.GetFullPath(setupExe),
                OutlookProfileName = outlookProfile
            };

            // Snapshot pre-existing non-OKO HKCU Office Addins keys to prove install/uninstall leaves them untouched!
            var beforeAddIns = SnapshotNonOkoAddIns();

            try
            {
                // 1. Validate-only mode check
                int valCode = RunProcess(ctx.SetupExePath, $"--validate --install-dir \"{installDir}\"", out string valOut);
                ctx.Check("Setup", "Validation-only mode succeeds with zero side effects",
                    valCode == 0 && !Directory.Exists(installDir),
                    $"Exit={valCode}, DirCreated={Directory.Exists(installDir)}, Out={valOut}");

                // 1b. Direct MutationJournal file + HKCU registry rollback verification (isolated temp dir + disposable HKCU test key)
                RunMutationJournalRollbackTest(ctx);

                // 2. Install into disposable folder (verifies MutationJournal committed cleanly)
                int instCode = RunProcess(ctx.SetupExePath, $"--install --install-dir \"{installDir}\"", out string instOut);
                ctx.Check("Setup", "Per-user install into disposable folder with committed MutationJournal",
                    instCode == 0 && Directory.Exists(installDir) && instOut.Contains("Mutation journal committed cleanly"),
                    $"Exit={instCode}, Out={instOut}");

                if (instCode == 0)
                {
                    if (hostsFilter == "all" || hostsFilter.Contains("excel")) ExcelIntegrationTests.Run(ctx);
                    if (hostsFilter == "all" || hostsFilter.Contains("word")) WordIntegrationTests.Run(ctx);
                    if (hostsFilter == "all" || hostsFilter.Contains("powerpoint")) PowerPointIntegrationTests.Run(ctx);
                    if (hostsFilter == "all" || hostsFilter.Contains("outlook")) OutlookIntegrationTests.Run(ctx);
                }
            }
            finally
            {
                // 3. Uninstall and assert complete cleanup & untouched pre-existing add-ins!
                int uninstCode = RunProcess(ctx.SetupExePath, $"--uninstall --install-dir \"{installDir}\"", out string uninstOut);
                ctx.Check("Setup", "Clean uninstall removes OKO files and HKCU keys",
                    uninstCode == 0 && !Directory.Exists(installDir),
                    $"Exit={uninstCode}, DirStillExists={Directory.Exists(installDir)}, Out={uninstOut}");

                var afterAddIns = SnapshotNonOkoAddIns();
                bool unchanged = beforeAddIns.SetEquals(afterAddIns);
                ctx.Check("Setup", "Pre-existing Office add-in registrations preserved identically", unchanged,
                    "Non-OKO HKCU Office add-in set differed after install/uninstall!");

                try { Directory.Delete(workDir, true); } catch { }
            }

            Console.WriteLine("-------------------------------------------------------------------------");
            Console.WriteLine($"Desktop Office Integration Tests: {ctx.Passed} passed, {ctx.Failed} failed, {ctx.Skipped} skipped.");
            return ctx.Failed == 0 ? 0 : 1;
        }

        private static void RunMutationJournalRollbackTest(IntegrationContext ctx)
        {
            string rbDir = Path.Combine(ctx.WorkDir, "rb_target");
            string rbJournalDir = Path.Combine(ctx.WorkDir, "rb_journals");
            string testSubKey = @"Software\OKO_RollbackTest_" + Guid.NewGuid().ToString("N");
            Directory.CreateDirectory(rbDir);
            string existingFile = Path.Combine(rbDir, "existing.txt");
            string newFile = Path.Combine(rbDir, "newfile.txt");
            File.WriteAllText(existingFile, "ORIGINAL_CONTENT");

            try
            {
                using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
                using (RegistryKey k = hkcu.CreateSubKey(testSubKey, writable: true))
                {
                    k.SetValue("OriginalVal", "KeepMe", RegistryValueKind.String);
                }

                var asm = System.Reflection.Assembly.Load(File.ReadAllBytes(ctx.SetupExePath));
                Type journalType = asm.GetType("OKO.Setup.MutationJournal");
                object journal = Activator.CreateInstance(journalType, new object[] { rbDir, rbJournalDir });

                var writeMethod = journalType.GetMethod("WriteFileWithJournal");
                var regMethod = journalType.GetMethod("RecordHkcuKeyIntent");
                var rollbackMethod = journalType.GetMethod("Rollback");

                writeMethod.Invoke(journal, new object[] { existingFile, System.Text.Encoding.UTF8.GetBytes("OVERWRITTEN"), "" });
                writeMethod.Invoke(journal, new object[] { newFile, System.Text.Encoding.UTF8.GetBytes("BRAND_NEW"), "" });
                regMethod.Invoke(journal, new object[] { RegistryView.Registry64, testSubKey });

                using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
                using (RegistryKey k = hkcu.OpenSubKey(testSubKey, writable: true))
                {
                    k.SetValue("OriginalVal", "Mutated", RegistryValueKind.String);
                    k.SetValue("ExtraVal", 42, RegistryValueKind.DWord);
                }

                var rbErrors = (List<string>)rollbackMethod.Invoke(journal, null);
                string restoredContent = File.ReadAllText(existingFile);
                bool newFileDeleted = !File.Exists(newFile);
                string restoredReg = null;
                bool extraGone = false;
                using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
                using (RegistryKey k = hkcu.OpenSubKey(testSubKey, writable: false))
                {
                    if (k != null)
                    {
                        restoredReg = Convert.ToString(k.GetValue("OriginalVal"));
                        extraGone = k.GetValue("ExtraVal") == null;
                    }
                }

                ctx.Check("Setup", "MutationJournal rolls back overwritten files, deletes new files, and restores HKCU registry snapshot",
                    rbErrors.Count == 0 && restoredContent == "ORIGINAL_CONTENT" && newFileDeleted && restoredReg == "KeepMe" && extraGone,
                    $"Errors={rbErrors.Count}, Content='{restoredContent}', NewDel={newFileDeleted}, Reg='{restoredReg}', ExtraGone={extraGone}");
            }
            catch (Exception ex)
            {
                ctx.Fail("Setup", "MutationJournal rollback test", (ex.InnerException ?? ex).Message);
            }
            finally
            {
                try
                {
                    using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
                    {
                        hkcu.DeleteSubKeyTree(testSubKey, throwOnMissingSubKey: false);
                    }
                }
                catch { }
            }
        }

        private static int RunProcess(string exe, string arguments, out string output)
        {
            var psi = new ProcessStartInfo(exe, arguments)
            {
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                CreateNoWindow = true
            };
            using (var p = Process.Start(psi))
            {
                string stdout = p.StandardOutput.ReadToEnd();
                string stderr = p.StandardError.ReadToEnd();
                p.WaitForExit(30000);
                output = stdout + stderr;
                return p.ExitCode;
            }
        }

        internal static string GetUnsafeDesktopReason()
        {
            if (Process.GetProcesses().Any(p => IsOfficeProcessName(p.ProcessName))) return "An Office process is already running.";
            foreach (string host in new[] { "Excel", "Word", "PowerPoint", "Outlook" })
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey($@"Software\Microsoft\Office\{host}\Addins", false))
                {
                    if (key != null && key.GetSubKeyNames().Any(n =>
                        n.StartsWith("OKO.", StringComparison.OrdinalIgnoreCase) ||
                        n.StartsWith("Okely", StringComparison.OrdinalIgnoreCase)))
                        return "An existing suite registration was found.";
                }
            }
            string roaming = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            if (File.Exists(Path.Combine(roaming, "Microsoft", "Excel", "XLSTART", "OKO_Office_Formater_Excel.xlam")) ||
                File.Exists(Path.Combine(roaming, "Microsoft", "Word", "STARTUP", "OKO_Office_Formater_Word.dotm")) ||
                File.Exists(Path.Combine(roaming, "Microsoft", "AddIns", "OKO_Office_Formater_PowerPoint.ppam")))
                return "An existing suite template was found.";
            return null;
        }

        internal static bool IsOfficeProcessName(string name) =>
            new[] { "EXCEL", "WINWORD", "POWERPNT", "OUTLOOK" }.Contains(name, StringComparer.OrdinalIgnoreCase);

        private static IEnumerable<string> RequiredDirectHosts(string hosts)
        {
            if (hosts == "all" || hosts.Contains("excel")) yield return "EXCEL";
            if (hosts == "all" || hosts.Contains("word") || hosts.Contains("outlook")) yield return "WINWORD";
            if (hosts == "all" || hosts.Contains("powerpoint")) yield return "POWERPNT";
        }

        private static HashSet<string> SnapshotNonOkoAddIns()
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string host in new[] { "Excel", "Word", "PowerPoint", "Outlook" })
            {
                using (RegistryKey k = Registry.CurrentUser.OpenSubKey($@"Software\Microsoft\Office\{host}\Addins", false))
                {
                    if (k == null) continue;
                    foreach (string sub in k.GetSubKeyNames())
                    {
                        if (!sub.StartsWith("OKO.", StringComparison.OrdinalIgnoreCase))
                        {
                            set.Add(host + "\\" + sub);
                            using (RegistryKey entry = k.OpenSubKey(sub, false))
                            {
                                foreach (string valueName in entry.GetValueNames().OrderBy(n => n, StringComparer.Ordinal))
                                {
                                    object value = entry.GetValue(valueName, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
                                    string text = value is byte[] bytes ? Convert.ToBase64String(bytes)
                                        : value is string[] strings ? string.Join("\0", strings) : Convert.ToString(value);
                                    set.Add(host + "\\" + sub + "|" + valueName + "|" + entry.GetValueKind(valueName) + "|" + text);
                                }
                            }
                        }
                    }
                }
            }
            return set;
        }
    }
}
