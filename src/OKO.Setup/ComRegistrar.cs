using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.Win32;

namespace OKO.Setup
{
    public sealed class LegacyAddInKeySpec
    {
        public string HostKey { get; set; }
        public string ProgId { get; set; }
        public string Clsid { get; set; }
        public string OfficeSubKey { get; set; }
    }

    /// <summary>
    /// Strictly per-user HKCU COM + Office Add-in registrar.
    /// Registers ONLY OKO CLSIDs, ProgIds, Office Addin keys, and HKCU Uninstall metadata,
    /// and cleanly removes prior-generation OkelyOffice HKCU keys during upgrades to prevent duplicate Ribbons.
    /// Never modifies HKLM, existing Office settings, other add-ins, mail profiles, or security policies.
    /// </summary>
    public static class ComRegistrar
    {
        private const string UninstallSubKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\OKO";
        private static readonly string LegacyProductToken = "Okely" + "Office";
        public static readonly string LegacyUninstallSubKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\" + LegacyProductToken;
        private const string DotNetCategoryGuid = "{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}";
        private const string ActiveXControlCategoryGuid = "{40FC6ED4-2438-11CF-A3DB-080036F12502}";

        private static readonly Dictionary<string, string> NativeShimTypeLibIds = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "Excel", "{E220D4B2-8C3E-4D9F-8B22-100100000001}" },
            { "Word", "{E220D4B2-8C3E-4D9F-8B22-100200000002}" },
            { "PowerPoint", "{E220D4B2-8C3E-4D9F-8B22-100300000003}" },
            { "Outlook", "{E220D4B2-8C3E-4D9F-8B22-100400000004}" }
        };

        public static IReadOnlyList<LegacyAddInKeySpec> LegacyAddInEntries { get; } = new[]
        {
            new LegacyAddInKeySpec
            {
                HostKey = "Excel",
                ProgId = LegacyProductToken + ".ExcelAddIn",
                Clsid = "{E110C3A1-7B2D-4C8E-9A11-000100000001}",
                OfficeSubKey = @"Software\Microsoft\Office\Excel\Addins\" + LegacyProductToken + ".ExcelAddIn"
            },
            new LegacyAddInKeySpec
            {
                HostKey = "Word",
                ProgId = LegacyProductToken + ".WordAddIn",
                Clsid = "{E110C3A1-7B2D-4C8E-9A11-000200000002}",
                OfficeSubKey = @"Software\Microsoft\Office\Word\Addins\" + LegacyProductToken + ".WordAddIn"
            },
            new LegacyAddInKeySpec
            {
                HostKey = "PowerPoint",
                ProgId = LegacyProductToken + ".PowerPointAddIn",
                Clsid = "{E110C3A1-7B2D-4C8E-9A11-000300000003}",
                OfficeSubKey = @"Software\Microsoft\Office\PowerPoint\Addins\" + LegacyProductToken + ".PowerPointAddIn"
            },
            new LegacyAddInKeySpec
            {
                HostKey = "Outlook",
                ProgId = LegacyProductToken + ".OutlookAddIn",
                Clsid = "{E110C3A1-7B2D-4C8E-9A11-000400000004}",
                OfficeSubKey = @"Software\Microsoft\Office\Outlook\Addins\" + LegacyProductToken + ".OutlookAddIn"
            }
        };

        public static void RegisterAddIn(AddInRegistrationEntry entry, string installDir, string runtimeVersion)
        {
            string dllPath = Path.Combine(installDir, entry.DllFileName);
            string codeBase = new Uri(dllPath).AbsoluteUri;

            // Remove any prior native COM shim TypeLib or stale CLSID subkeys before writing clean mscoree registration
            CleanupNativeShimTypeLib(entry.HostKey);

            // Register in both 64-bit and 32-bit HKCU registry views so AnyCPU works for both x64 and x86 Office!
            RegisterComInView(RegistryView.Registry64, entry, codeBase, runtimeVersion);
            if (Environment.Is64BitOperatingSystem)
            {
                RegisterComInView(RegistryView.Registry32, entry, codeBase, runtimeVersion);
            }

            // Register any associated ActiveX / Custom Task Pane COM controls (strictly per-user HKCU)
            if (entry.ComControls != null)
            {
                foreach (ComControlRegistrationEntry ctrl in entry.ComControls)
                {
                    string ctrlDll = Path.Combine(installDir, ctrl.DllFileName);
                    string ctrlCodeBase = new Uri(ctrlDll).AbsoluteUri;
                    RegisterComControlInView(RegistryView.Registry64, ctrl, ctrlCodeBase, runtimeVersion);
                    if (Environment.Is64BitOperatingSystem)
                    {
                        RegisterComControlInView(RegistryView.Registry32, ctrl, ctrlCodeBase, runtimeVersion);
                    }
                }
            }

            // Register Office Add-in load entry under HKCU\Software\Microsoft\Office\<Host>\Addins\<ProgId>
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (RegistryKey addInKey = baseKey.CreateSubKey(entry.OfficeSubKey, writable: true))
            {
                addInKey.SetValue("FriendlyName", entry.FriendlyName, RegistryValueKind.String);
                addInKey.SetValue("Description", entry.Description, RegistryValueKind.String);
                addInKey.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                addInKey.SetValue("CommandLineSafe", 0, RegistryValueKind.DWord);
            }
        }

        public static void UnregisterAddIn(AddInRegistrationEntry entry)
        {
            CleanupNativeShimTypeLib(entry.HostKey);
            UnregisterComInView(RegistryView.Registry64, entry.ProgId, entry.Clsid);
            if (Environment.Is64BitOperatingSystem)
            {
                UnregisterComInView(RegistryView.Registry32, entry.ProgId, entry.Clsid);
            }

            if (entry.ComControls != null)
            {
                foreach (ComControlRegistrationEntry ctrl in entry.ComControls)
                {
                    UnregisterComInView(RegistryView.Registry64, ctrl.ProgId, ctrl.Clsid);
                    if (Environment.Is64BitOperatingSystem)
                    {
                        UnregisterComInView(RegistryView.Registry32, ctrl.ProgId, ctrl.Clsid);
                    }
                }
            }

            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            {
                baseKey.DeleteSubKeyTree(entry.OfficeSubKey, throwOnMissingSubKey: false);
            }
        }

        public static bool IsLegacyAddInPresent(LegacyAddInKeySpec legacy)
        {
            if (IsComOrOfficeKeyPresentInView(RegistryView.Registry64, legacy.OfficeSubKey, legacy.Clsid, legacy.ProgId))
            {
                return true;
            }
            if (Environment.Is64BitOperatingSystem &&
                IsComOrOfficeKeyPresentInView(RegistryView.Registry32, null, legacy.Clsid, legacy.ProgId))
            {
                return true;
            }
            return false;
        }

        private static bool IsComOrOfficeKeyPresentInView(RegistryView view, string officeSubKey, string clsid, string progId)
        {
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
            {
                if (!string.IsNullOrEmpty(officeSubKey))
                {
                    using (RegistryKey addInKey = baseKey.OpenSubKey(officeSubKey, writable: false))
                    {
                        if (addInKey != null) return true;
                    }
                }
                using (RegistryKey clsidKey = baseKey.OpenSubKey(@"Software\Classes\CLSID\" + clsid, writable: false))
                using (RegistryKey progKey = baseKey.OpenSubKey(@"Software\Classes\" + progId, writable: false))
                {
                    return clsidKey != null || progKey != null;
                }
            }
        }

        public static void UnregisterLegacyAddIn(LegacyAddInKeySpec legacy)
        {
            UnregisterComInView(RegistryView.Registry64, legacy.ProgId, legacy.Clsid);
            if (Environment.Is64BitOperatingSystem)
            {
                UnregisterComInView(RegistryView.Registry32, legacy.ProgId, legacy.Clsid);
            }

            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            {
                baseKey.DeleteSubKeyTree(legacy.OfficeSubKey, throwOnMissingSubKey: false);
            }
        }

        public static bool IsAddInRegistered(AddInRegistrationEntry entry)
        {
            bool hasOfficeKey;
            bool hasClsid64;
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (RegistryKey addInKey = baseKey.OpenSubKey(entry.OfficeSubKey, writable: false))
            using (RegistryKey clsidKey = baseKey.OpenSubKey(@"Software\Classes\CLSID\" + entry.Clsid, writable: false))
            {
                hasOfficeKey = addInKey != null;
                hasClsid64 = clsidKey != null;
            }
            if (!hasOfficeKey) return false;
            if (hasClsid64) return true;
            if (Environment.Is64BitOperatingSystem)
            {
                using (RegistryKey base32 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry32))
                using (RegistryKey clsid32 = base32.OpenSubKey(@"Software\Classes\CLSID\" + entry.Clsid, writable: false))
                {
                    return clsid32 != null;
                }
            }
            return false;
        }

        public static void WriteUninstallEntry(string version, string installDir, string setupExeDestPath)
        {
            string cleanInstallDir = NormalizeUninstallPath(installDir);
            string cleanSetupExe = NormalizeUninstallPath(setupExeDestPath);
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (RegistryKey key = baseKey.CreateSubKey(UninstallSubKey, writable: true))
            {
                key.SetValue("DisplayName", "OKO", RegistryValueKind.String);
                key.SetValue("DisplayVersion", version, RegistryValueKind.String);
                key.SetValue("Publisher", "OKO", RegistryValueKind.String);
                key.SetValue("InstallLocation", cleanInstallDir, RegistryValueKind.String);
                string installDirArg = string.IsNullOrWhiteSpace(cleanInstallDir) ? string.Empty : $" --install-dir \"{cleanInstallDir}\"";
                key.SetValue("UninstallString", $"\"{cleanSetupExe}\" --uninstall{installDirArg}", RegistryValueKind.String);
                key.SetValue("QuietUninstallString", $"\"{cleanSetupExe}\" --uninstall{installDirArg} --quiet", RegistryValueKind.String);
                key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
            }
        }

        private static string NormalizeUninstallPath(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return string.Empty;
            string cleaned = path.Trim().TrimEnd('\\');
            if (cleaned.IndexOf('"') >= 0 || cleaned.IndexOf('%') >= 0)
            {
                throw new InvalidOperationException("Uninstall path contains disallowed characters ('\"' or '%').");
            }
            return cleaned;
        }

        public static void RemoveUninstallEntry()
        {
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            {
                baseKey.DeleteSubKeyTree(UninstallSubKey, throwOnMissingSubKey: false);
            }
        }

        public static bool HasLegacyUninstallEntry()
        {
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (RegistryKey key = baseKey.OpenSubKey(LegacyUninstallSubKey, writable: false))
            {
                return key != null;
            }
        }

        public static void RemoveLegacyUninstallEntry()
        {
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            {
                baseKey.DeleteSubKeyTree(LegacyUninstallSubKey, throwOnMissingSubKey: false);
            }
        }

        private static void RegisterComInView(RegistryView view, AddInRegistrationEntry entry, string codeBase, string runtimeVersion)
        {
            using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
            {
                using (RegistryKey progKey = hkcu.CreateSubKey(@"Software\Classes\" + entry.ProgId, writable: true))
                {
                    progKey.SetValue(string.Empty, entry.ClassName, RegistryValueKind.String);
                    using (RegistryKey pClsid = progKey.CreateSubKey("CLSID", writable: true))
                    {
                        pClsid.SetValue(string.Empty, entry.Clsid, RegistryValueKind.String);
                    }
                }

                string clsidRoot = @"Software\Classes\CLSID\" + entry.Clsid;
                hkcu.DeleteSubKeyTree(clsidRoot, throwOnMissingSubKey: false);
                using (RegistryKey clsidKey = hkcu.CreateSubKey(clsidRoot, writable: true))
                {
                    clsidKey.SetValue(string.Empty, entry.ClassName, RegistryValueKind.String);
                    using (RegistryKey progSub = clsidKey.CreateSubKey("ProgId", writable: true))
                    {
                        progSub.SetValue(string.Empty, entry.ProgId, RegistryValueKind.String);
                    }
                    using (RegistryKey cat = clsidKey.CreateSubKey(@"Implemented Categories\" + DotNetCategoryGuid, writable: true))
                    {
                    }
                    using (RegistryKey inproc = clsidKey.CreateSubKey("InprocServer32", writable: true))
                    {
                        inproc.SetValue(string.Empty, @"%SystemRoot%\System32\mscoree.dll", RegistryValueKind.ExpandString);
                        inproc.SetValue("ThreadingModel", "Both", RegistryValueKind.String);
                        inproc.SetValue("Class", entry.ClassName, RegistryValueKind.String);
                        inproc.SetValue("Assembly", entry.AssemblyName, RegistryValueKind.String);
                        inproc.SetValue("RuntimeVersion", runtimeVersion, RegistryValueKind.String);
                        inproc.SetValue("CodeBase", codeBase, RegistryValueKind.String);
                    }
                }
            }
        }

        private static void RegisterComControlInView(RegistryView view, ComControlRegistrationEntry ctrl, string codeBase, string runtimeVersion)
        {
            using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
            {
                using (RegistryKey progKey = hkcu.CreateSubKey(@"Software\Classes\" + ctrl.ProgId, writable: true))
                {
                    progKey.SetValue(string.Empty, ctrl.ClassName, RegistryValueKind.String);
                    using (RegistryKey pClsid = progKey.CreateSubKey("CLSID", writable: true))
                    {
                        pClsid.SetValue(string.Empty, ctrl.Clsid, RegistryValueKind.String);
                    }
                }

                string clsidRoot = @"Software\Classes\CLSID\" + ctrl.Clsid;
                using (RegistryKey clsidKey = hkcu.CreateSubKey(clsidRoot, writable: true))
                {
                    clsidKey.SetValue(string.Empty, ctrl.ClassName, RegistryValueKind.String);
                    using (RegistryKey progSub = clsidKey.CreateSubKey("ProgId", writable: true))
                    {
                        progSub.SetValue(string.Empty, ctrl.ProgId, RegistryValueKind.String);
                    }
                    using (clsidKey.CreateSubKey("Control", writable: true)) { }
                    using (clsidKey.CreateSubKey("Programmable", writable: true)) { }
                    using (RegistryKey misc = clsidKey.CreateSubKey("MiscStatus", writable: true))
                    {
                        misc.SetValue(string.Empty, "0", RegistryValueKind.String);
                        using (RegistryKey misc1 = misc.CreateSubKey("1", writable: true))
                        {
                            misc1.SetValue(string.Empty, "131473", RegistryValueKind.String);
                        }
                    }
                    using (clsidKey.CreateSubKey(@"Implemented Categories\" + DotNetCategoryGuid, writable: true)) { }
                    using (clsidKey.CreateSubKey(@"Implemented Categories\" + ActiveXControlCategoryGuid, writable: true)) { }
                    using (RegistryKey inproc = clsidKey.CreateSubKey("InprocServer32", writable: true))
                    {
                        inproc.SetValue(string.Empty, @"%SystemRoot%\System32\mscoree.dll", RegistryValueKind.ExpandString);
                        inproc.SetValue("ThreadingModel", "Both", RegistryValueKind.String);
                        inproc.SetValue("Class", ctrl.ClassName, RegistryValueKind.String);
                        inproc.SetValue("Assembly", ctrl.AssemblyName, RegistryValueKind.String);
                        inproc.SetValue("RuntimeVersion", runtimeVersion, RegistryValueKind.String);
                        inproc.SetValue("CodeBase", codeBase, RegistryValueKind.String);
                    }
                }
            }
        }

        private static void CleanupNativeShimTypeLib(string hostKey)
        {
            if (string.IsNullOrEmpty(hostKey) || !NativeShimTypeLibIds.TryGetValue(hostKey, out string libId)) return;
            CleanupNativeShimTypeLibInView(RegistryView.Registry64, libId);
            if (Environment.Is64BitOperatingSystem)
            {
                CleanupNativeShimTypeLibInView(RegistryView.Registry32, libId);
            }
        }

        private static void CleanupNativeShimTypeLibInView(RegistryView view, string libId)
        {
            const string idtExt2InterfaceKey = @"Software\Classes\Interface\{B65AD801-ABAF-11D0-BB8B-00A0C90F2744}";
            using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
            {
                hkcu.DeleteSubKeyTree(@"Software\Classes\TypeLib\" + libId, throwOnMissingSubKey: false);

                // Also remove any stale HKCU Interface\{IDTExtensibility2} override left by earlier shims
                // strictly only when its TypeLib default value matches OKO's LIBID.
                bool matchesOkoLib = false;
                using (RegistryKey tlKey = hkcu.OpenSubKey(idtExt2InterfaceKey + @"\TypeLib", writable: false))
                {
                    if (tlKey != null)
                    {
                        string val = Convert.ToString(tlKey.GetValue(string.Empty));
                        if (string.Equals(val, libId, StringComparison.OrdinalIgnoreCase))
                        {
                            matchesOkoLib = true;
                        }
                    }
                }
                if (matchesOkoLib)
                {
                    hkcu.DeleteSubKeyTree(idtExt2InterfaceKey, throwOnMissingSubKey: false);
                }
            }
        }

        private static void UnregisterComInView(RegistryView view, string progId, string clsid)
        {
            using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
            {
                hkcu.DeleteSubKeyTree(@"Software\Classes\" + progId, throwOnMissingSubKey: false);
                hkcu.DeleteSubKeyTree(@"Software\Classes\CLSID\" + clsid, throwOnMissingSubKey: false);
            }
        }
    }
}
