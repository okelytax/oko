using System;
using System.Collections.Generic;
using System.Web.Script.Serialization;

namespace OKO.Setup
{
    public sealed class PayloadFileEntry
    {
        public string FileName { get; set; }
        public long SizeBytes { get; set; }
        public string Sha256 { get; set; }
    }

    public sealed class ComControlRegistrationEntry
    {
        public string ProgId { get; set; }
        public string Clsid { get; set; }
        public string ClassName { get; set; }
        public string AssemblyName { get; set; }
        public string DllFileName { get; set; }
    }

    public sealed class AddInRegistrationEntry
    {
        public string HostKey { get; set; }        // Excel | Word | PowerPoint | Outlook
        public string OfficeSubKey { get; set; }   // Software\Microsoft\Office\<Host>\Addins\<ProgId>
        public string ProgId { get; set; }
        public string Clsid { get; set; }
        public string ClassName { get; set; }
        public string AssemblyName { get; set; }
        public string DllFileName { get; set; }
        public string FriendlyName { get; set; }
        public string Description { get; set; }
        public List<ComControlRegistrationEntry> ComControls { get; set; } = new List<ComControlRegistrationEntry>();
    }

    public sealed class PackageManifest
    {
        public string ProductName { get; set; }
        public string Version { get; set; }
        public string BuildDate { get; set; }
        public string RuntimeVersion { get; set; } = "v4.0.30319";
        public List<PayloadFileEntry> Files { get; set; } = new List<PayloadFileEntry>();
        public List<PayloadFileEntry> PortableFiles { get; set; } = new List<PayloadFileEntry>();
        public List<AddInRegistrationEntry> AddIns { get; set; } = new List<AddInRegistrationEntry>();

        public static PackageManifest Deserialize(string json)
        {
            var ser = new JavaScriptSerializer();
            return ser.Deserialize<PackageManifest>(json);
        }

        public string Serialize()
        {
            var ser = new JavaScriptSerializer();
            return ser.Serialize(this);
        }
    }
}
