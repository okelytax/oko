// Clean-room native Win32 COM Add-in shim for OKO (Excel, Word, PowerPoint, Classic Outlook).
// Enables zero-.exe per-user installation directly via Office's "COM Add-ins -> Add..." dialog:
//   - Exports DllRegisterServer / DllUnregisterServer writing strictly to HKCU (zero admin rights).
//   - Exports DllGetClassObject / DllCanUnloadNow hosting CLR v4.0.30319 in-process and instantiating
//     the sibling managed OKO.<Host>.dll add-in directly in the default AppDomain.
//   - Shares exact ProgIDs and CLSIDs with OKOSetup.exe so switching install methods never duplicates Ribbons.
//   - Hardened against RequireAddinSig bypass: when this shim is Authenticode-signed, requires all
//     companion managed DLLs (OKO.<Host>.dll, OKO.Core.dll, OKO.ComInterop.dll) to pass WinVerifyTrust
//     on opened non-reparse handles and match this shim's exact SHA-256 signer certificate thumbprint.

#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <unknwn.h>
#include <olectl.h>
#include <oleauto.h>
#include <shlwapi.h>
#include <wintrust.h>
#include <softpub.h>
#include <wincrypt.h>
#include <string>
#include <vector>

#include "OkoHostVersion.h"

#pragma comment(lib, "advapi32.lib")
#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "oleaut32.lib")
#pragma comment(lib, "shlwapi.lib")
#pragma comment(lib, "wintrust.lib")
#pragma comment(lib, "crypt32.lib")

// Self-contained CLR v4 hosting COM interfaces (zero NETFXSDK metahost.h / mscoree.lib dependency).
// Loaded dynamically from System32\mscoree.dll via LoadLibraryExW(LOAD_LIBRARY_SEARCH_SYSTEM32).
namespace
{
    static const GUID CLSID_OkoCLRMetaHost    = { 0x9280188d, 0x0e8e, 0x4867, { 0xb3, 0x0c, 0x7f, 0xa8, 0x38, 0x84, 0xe8, 0xde } };
    static const GUID IID_OkoCLRMetaHost      = { 0xd332db9e, 0xb9b3, 0x4125, { 0x82, 0x07, 0xa1, 0x48, 0x84, 0xf5, 0x32, 0x16 } };
    static const GUID IID_OkoCLRRuntimeInfo   = { 0xbd39d1d2, 0xba2f, 0x486a, { 0x89, 0xb0, 0xb4, 0xb0, 0xcb, 0x46, 0x68, 0x91 } };
    static const GUID CLSID_OkoCorRuntimeHost = { 0xcb2f6723, 0xab3a, 0x11d2, { 0x9c, 0x40, 0x00, 0xc0, 0x4f, 0xa3, 0x0a, 0x3e } };
    static const GUID IID_OkoCorRuntimeHost   = { 0xcb2f6722, 0xab3a, 0x11d2, { 0x9c, 0x40, 0x00, 0xc0, 0x4f, 0xa3, 0x0a, 0x3e } };
    static const GUID IID_OkoAppDomain        = { 0x05f696dc, 0x2b29, 0x3663, { 0xad, 0x8b, 0xc4, 0x38, 0x9c, 0xf2, 0xa7, 0x13 } };
    static const GUID IID_OkoObjectHandle     = { 0xc460e2b4, 0xe199, 0x412a, { 0x84, 0x56, 0x84, 0xdc, 0x3e, 0x48, 0x38, 0xc3 } };

    struct IOkoCLRMetaHost : public IUnknown
    {
        virtual HRESULT STDMETHODCALLTYPE GetRuntime(LPCWSTR pwzVersion, REFIID riid, LPVOID* ppRuntime) = 0;
        virtual HRESULT STDMETHODCALLTYPE GetVersionFromFile(LPCWSTR pwzFilePath, LPWSTR pwzBuffer, DWORD* pcchBuffer) = 0;
        virtual HRESULT STDMETHODCALLTYPE EnumerateInstalledRuntimes(IUnknown** ppEnumerator) = 0;
        virtual HRESULT STDMETHODCALLTYPE EnumerateLoadedRuntimes(HANDLE hndProcess, IUnknown** ppEnumerator) = 0;
        virtual HRESULT STDMETHODCALLTYPE RequestRuntimeLoadedNotification(void* pCallbackFunction) = 0;
        virtual HRESULT STDMETHODCALLTYPE QueryLegacyV2RuntimeBinding(REFIID riid, LPVOID* ppUnk) = 0;
        virtual HRESULT STDMETHODCALLTYPE ExitProcess(INT32 iExitCode) = 0;
    };

    struct IOkoCLRRuntimeInfo : public IUnknown
    {
        virtual HRESULT STDMETHODCALLTYPE GetVersionString(LPWSTR pwzBuffer, DWORD* pcchBuffer) = 0;
        virtual HRESULT STDMETHODCALLTYPE GetRuntimeDirectory(LPWSTR pwzBuffer, DWORD* pcchBuffer) = 0;
        virtual HRESULT STDMETHODCALLTYPE IsLoaded(HANDLE hndProcess, BOOL* pbLoaded) = 0;
        virtual HRESULT STDMETHODCALLTYPE LoadErrorString(UINT iResourceID, LPWSTR pwzBuffer, DWORD* pcchBuffer, LONG iLocaleID) = 0;
        virtual HRESULT STDMETHODCALLTYPE LoadLibrary(LPCWSTR pwzDllName, HMODULE* phndModule) = 0;
        virtual HRESULT STDMETHODCALLTYPE GetProcAddress(LPCSTR pszProcName, LPVOID* ppProc) = 0;
        virtual HRESULT STDMETHODCALLTYPE GetInterface(REFCLSID rclsid, REFIID riid, LPVOID* ppUnk) = 0;
        virtual HRESULT STDMETHODCALLTYPE IsLoadable(BOOL* pbLoadable) = 0;
        virtual HRESULT STDMETHODCALLTYPE SetDefaultStartupFlags(DWORD dwStartupFlags, LPCWSTR pwzHostConfigFile) = 0;
        virtual HRESULT STDMETHODCALLTYPE GetDefaultStartupFlags(DWORD* pdwStartupFlags, LPWSTR pwzHostConfigFile, DWORD* pcchHostConfigFile) = 0;
        virtual HRESULT STDMETHODCALLTYPE BindAsLegacyV2Runtime() = 0;
        virtual HRESULT STDMETHODCALLTYPE IsStarted(BOOL* pbStarted, DWORD* pdwStartupFlags) = 0;
    };

    struct IOkoCorRuntimeHost : public IUnknown
    {
        virtual HRESULT STDMETHODCALLTYPE CreateLogicalThreadState() = 0;
        virtual HRESULT STDMETHODCALLTYPE DeleteLogicalThreadState() = 0;
        virtual HRESULT STDMETHODCALLTYPE SwitchInLogicalThreadState(DWORD* pFiberCookie) = 0;
        virtual HRESULT STDMETHODCALLTYPE SwitchOutLogicalThreadState(DWORD** pFiberCookie) = 0;
        virtual HRESULT STDMETHODCALLTYPE LocksHeldByLogicalThread(DWORD* pCount) = 0;
        virtual HRESULT STDMETHODCALLTYPE MapFile(HANDLE hFile, HMODULE* hMapAddress) = 0;
        virtual HRESULT STDMETHODCALLTYPE GetConfiguration(void** pConfiguration) = 0;
        virtual HRESULT STDMETHODCALLTYPE Start() = 0;
        virtual HRESULT STDMETHODCALLTYPE Stop() = 0;
        virtual HRESULT STDMETHODCALLTYPE CreateDomain(LPCWSTR pwzFriendlyName, IUnknown* pIdentityArray, IUnknown** pAppDomain) = 0;
        virtual HRESULT STDMETHODCALLTYPE GetDefaultDomain(IUnknown** pAppDomain) = 0;
    };

    struct IOkoObjectHandle : public IUnknown
    {
        virtual HRESULT STDMETHODCALLTYPE Unwrap(VARIANT* ppv) = 0;
    };

    // System._AppDomain ({05F696DC-2B29-3663-AD8B-C4389CF2A713}, ABI-frozen since .NET 1.0)
    // Slot 35 (after IUnknown) is CreateInstanceFrom(BSTR assemblyFile, BSTR typeName, IOkoObjectHandle**).
    struct IOkoAppDomain : public IUnknown
    {
        virtual HRESULT STDMETHODCALLTYPE Reserved00() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved01() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved02() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved03() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved04() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved05() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved06() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved07() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved08() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved09() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved10() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved11() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved12() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved13() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved14() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved15() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved16() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved17() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved18() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved19() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved20() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved21() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved22() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved23() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved24() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved25() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved26() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved27() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved28() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved29() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved30() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved31() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved32() = 0;
        virtual HRESULT STDMETHODCALLTYPE Reserved33() = 0;
        virtual HRESULT STDMETHODCALLTYPE CreateInstance(BSTR assemblyName, BSTR typeName, IUnknown** pRetVal) = 0;
        virtual HRESULT STDMETHODCALLTYPE CreateInstanceFrom(BSTR assemblyFile, BSTR typeName, IUnknown** pRetVal) = 0;
    };

    typedef HRESULT(STDAPICALLTYPE* FnCLRCreateInstance)(REFCLSID clsid, REFIID riid, LPVOID* ppInterface);
}

namespace
{
#if defined(OKO_HOST_EXCEL)
    static const GUID CLSID_OkoAddIn = { 0xe220d4b2, 0x8c3e, 0x4d9f, { 0x8b, 0x22, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01 } };
    static const wchar_t* const kClsidStr       = L"{E220D4B2-8C3E-4D9F-8B22-000100000001}";
    static const wchar_t* const kLibIdStr       = L"{E220D4B2-8C3E-4D9F-8B22-100100000001}";
    static const wchar_t* const kLibHelpStr     = L"OKO for Excel COM Add-in Shim";
    static const wchar_t* const kProgId         = L"OKO.ExcelAddIn";
    static const wchar_t* const kClassName      = L"OKO.Excel.ExcelAddIn";
    static const wchar_t* const kManagedDll     = L"OKO.Excel.dll";
    static const wchar_t* const kOfficeAddinKey = L"Software\\Microsoft\\Office\\Excel\\Addins\\OKO.ExcelAddIn";
    static const wchar_t* const kFriendlyName   = L"OKO for Excel";
    static const wchar_t* const kDescription    = L"Formatting, model styles, finance formats, OKO XL audit/visualisation, and Lambda library tools for desktop Excel.";
    static const bool kRegisterExcelTaskPane    = true;
#elif defined(OKO_HOST_WORD)
    static const GUID CLSID_OkoAddIn = { 0xe220d4b2, 0x8c3e, 0x4d9f, { 0x8b, 0x22, 0x00, 0x02, 0x00, 0x00, 0x00, 0x02 } };
    static const wchar_t* const kClsidStr       = L"{E220D4B2-8C3E-4D9F-8B22-000200000002}";
    static const wchar_t* const kLibIdStr       = L"{E220D4B2-8C3E-4D9F-8B22-100200000002}";
    static const wchar_t* const kLibHelpStr     = L"OKO for Word COM Add-in Shim";
    static const wchar_t* const kProgId         = L"OKO.WordAddIn";
    static const wchar_t* const kClassName      = L"OKO.Word.WordAddIn";
    static const wchar_t* const kManagedDll     = L"OKO.Word.dll";
    static const wchar_t* const kOfficeAddinKey = L"Software\\Microsoft\\Office\\Word\\Addins\\OKO.WordAddIn";
    static const wchar_t* const kFriendlyName   = L"OKO for Word";
    static const wchar_t* const kDescription    = L"Application-level formatting, bullet geometry, and table cleanup add-in for desktop Word.";
    static const bool kRegisterExcelTaskPane    = false;
#elif defined(OKO_HOST_POWERPOINT)
    static const GUID CLSID_OkoAddIn = { 0xe220d4b2, 0x8c3e, 0x4d9f, { 0x8b, 0x22, 0x00, 0x03, 0x00, 0x00, 0x00, 0x03 } };
    static const wchar_t* const kClsidStr       = L"{E220D4B2-8C3E-4D9F-8B22-000300000003}";
    static const wchar_t* const kLibIdStr       = L"{E220D4B2-8C3E-4D9F-8B22-100300000003}";
    static const wchar_t* const kLibHelpStr     = L"OKO for PowerPoint COM Add-in Shim";
    static const wchar_t* const kProgId         = L"OKO.PowerPointAddIn";
    static const wchar_t* const kClassName      = L"OKO.PowerPoint.PowerPointAddIn";
    static const wchar_t* const kManagedDll     = L"OKO.PowerPoint.dll";
    static const wchar_t* const kOfficeAddinKey = L"Software\\Microsoft\\Office\\PowerPoint\\Addins\\OKO.PowerPointAddIn";
    static const wchar_t* const kFriendlyName   = L"OKO for PowerPoint";
    static const wchar_t* const kDescription    = L"Margins, bullets, alignment, and table cleanup add-in for desktop PowerPoint.";
    static const bool kRegisterExcelTaskPane    = false;
#elif defined(OKO_HOST_OUTLOOK)
    static const GUID CLSID_OkoAddIn = { 0xe220d4b2, 0x8c3e, 0x4d9f, { 0x8b, 0x22, 0x00, 0x04, 0x00, 0x00, 0x00, 0x04 } };
    static const wchar_t* const kClsidStr       = L"{E220D4B2-8C3E-4D9F-8B22-000400000004}";
    static const wchar_t* const kLibIdStr       = L"{E220D4B2-8C3E-4D9F-8B22-100400000004}";
    static const wchar_t* const kLibHelpStr     = L"OKO for Classic Outlook COM Add-in Shim";
    static const wchar_t* const kProgId         = L"OKO.OutlookAddIn";
    static const wchar_t* const kClassName      = L"OKO.Outlook.OutlookAddIn";
    static const wchar_t* const kManagedDll     = L"OKO.Outlook.dll";
    static const wchar_t* const kOfficeAddinKey = L"Software\\Microsoft\\Office\\Outlook\\Addins\\OKO.OutlookAddIn";
    static const wchar_t* const kFriendlyName   = L"OKO for Classic Outlook";
    static const wchar_t* const kDescription    = L"Draft formatting, table styling, export, approval draft, and time copy tools for classic Outlook.";
    static const bool kRegisterExcelTaskPane    = false;
#else
#error Define one of OKO_HOST_EXCEL, OKO_HOST_WORD, OKO_HOST_POWERPOINT, or OKO_HOST_OUTLOOK.
#endif

    // Excel ActiveX Custom Task Pane control metadata (mirrors OKO.Setup/ComRegistrar.cs)
    static const wchar_t* const kTaskPaneClsid        = L"{E220D4B2-8C3E-4D9F-8B22-000100000011}";
    static const wchar_t* const kTaskPaneProgId       = L"OKO.ExcelTaskPaneHost";
    static const wchar_t* const kTaskPaneClass        = L"OKO.Excel.Audit.OkoXlSidePaneHost";
    static const wchar_t* const kLambdaPaneClsid      = L"{E220D4B2-8C3E-4D9F-8B22-000100000012}";
    static const wchar_t* const kLambdaPaneProgId     = L"OKO.ExcelLambdaPaneHost";
    static const wchar_t* const kLambdaPaneClass      = L"OKO.Excel.Lambda.OkoLambdaSidePaneHost";
    static const wchar_t* const kTaskPaneAssembly     = OKO_TASKPANE_ASM_WSTR;
    static const wchar_t* const kRuntimeVersion   = L"v4.0.30319";
    static const wchar_t* const kDotNetCategory   = L"{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}";
    static const wchar_t* const kActiveXCategory  = L"{40FC6ED4-2438-11CF-A3DB-080036F12502}";
    static const wchar_t* const kIdtExt2InterfaceKey = L"Software\\Classes\\Interface\\{B65AD801-ABAF-11D0-BB8B-00A0C90F2744}";

    HMODULE g_hModule = nullptr;
    LONG g_objectCount = 0;
    LONG g_serverLockCount = 0;
    CRITICAL_SECTION g_clrLock;
    bool g_clrLockReady = false;
    IOkoCorRuntimeHost* volatile g_corHost = nullptr;

    bool IsSafeLocalDrivePath(const std::wstring& path)
    {
        if (path.size() < 4) return false;
        // Reject UNC, device, and NT namespace paths (prevents SMB/Net-NTLMv2 leaks)
        if ((path[0] == L'\\' || path[0] == L'/') && (path[1] == L'\\' || path[1] == L'/' || path[1] == L'?'))
        {
            return false;
        }
        wchar_t drive = path[0];
        bool isAlpha = (drive >= L'A' && drive <= L'Z') || (drive >= L'a' && drive <= L'z');
        if (!isAlpha || path[1] != L':' || (path[2] != L'\\' && path[2] != L'/'))
        {
            return false;
        }
        if (path.find(L':', 2) != std::wstring::npos) return false;
        return true;
    }

    bool HasReparsePointInChain(const std::wstring& path)
    {
        if (!IsSafeLocalDrivePath(path)) return true;
        std::wstring norm = path;
        for (wchar_t& ch : norm) { if (ch == L'/') ch = L'\\'; }
        while (norm.size() > 3 && norm.back() == L'\\') norm.pop_back();

        size_t pos = 3; // after "C:\"
        while (pos < norm.size())
        {
            size_t nextSep = norm.find(L'\\', pos);
            std::wstring prefix = (nextSep == std::wstring::npos) ? norm : norm.substr(0, nextSep);
            DWORD attrs = GetFileAttributesW(prefix.c_str());
            if (attrs == INVALID_FILE_ATTRIBUTES) return true;
            if ((attrs & FILE_ATTRIBUTE_REPARSE_POINT) != 0) return true;
            if (nextSep == std::wstring::npos) break;
            pos = nextSep + 1;
        }
        return false;
    }

    bool IsRegularNonReparseFile(const std::wstring& path)
    {
        if (!IsSafeLocalDrivePath(path)) return false;
        DWORD attrs = GetFileAttributesW(path.c_str());
        if (attrs == INVALID_FILE_ATTRIBUTES) return false;
        if ((attrs & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0) return false;
        return !HasReparsePointInChain(path);
    }

    bool GetModulePaths(std::wstring& shimPath, std::wstring& managedDir)
    {
        wchar_t buf[MAX_PATH * 4] = {};
        DWORD len = GetModuleFileNameW(g_hModule, buf, static_cast<DWORD>(_countof(buf)));
        if (len == 0 || len >= _countof(buf)) return false;

        shimPath.assign(buf, len);
        if (!IsRegularNonReparseFile(shimPath)) return false;

        size_t sep = shimPath.find_last_of(L"\\/");
        if (sep == std::wstring::npos) return false;
        std::wstring shimDir = shimPath.substr(0, sep);
        if (HasReparsePointInChain(shimDir)) return false;

        // Primary layout: shim directly beside managed DLLs
        std::wstring directManaged = shimDir + L"\\" + kManagedDll;
        if (IsRegularNonReparseFile(directManaged))
        {
            managedDir = shimDir;
            return true;
        }

#if !defined(_WIN64)
        // Parent-directory fallback is restricted strictly to 32-bit shims inside an x86\ subfolder
        size_t parentSep = shimDir.find_last_of(L"\\/");
        if (parentSep != std::wstring::npos)
        {
            std::wstring leafDir = shimDir.substr(parentSep + 1);
            if (_wcsicmp(leafDir.c_str(), L"x86") == 0)
            {
                std::wstring parentDir = shimDir.substr(0, parentSep);
                std::wstring parentManaged = parentDir + L"\\" + kManagedDll;
                if (!HasReparsePointInChain(parentDir) && IsRegularNonReparseFile(parentManaged))
                {
                    managedDir = parentDir;
                    return true;
                }
            }
        }
#endif
        return false;
    }

    // Opens a regular, non-reparse file handle (read-only, shared read, denies concurrent write/delete).
    HANDLE OpenVerifiedReadHandle(const std::wstring& filePath)
    {
        if (!IsRegularNonReparseFile(filePath)) return INVALID_HANDLE_VALUE;
        HANDLE hFile = CreateFileW(
            filePath.c_str(),
            GENERIC_READ,
            FILE_SHARE_READ,
            nullptr,
            OPEN_EXISTING,
            FILE_ATTRIBUTE_NORMAL | FILE_FLAG_OPEN_REPARSE_POINT,
            nullptr);
        if (hFile == INVALID_HANDLE_VALUE) return INVALID_HANDLE_VALUE;

        BY_HANDLE_FILE_INFORMATION info = {};
        if (!GetFileInformationByHandle(hFile, &info) ||
            (info.dwFileAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT)) != 0)
        {
            CloseHandle(hFile);
            return INVALID_HANDLE_VALUE;
        }
        return hFile;
    }

    // Verifies Authenticode signature offline on an already-opened handle and extracts the signer's
    // SHA-256 certificate thumbprint.
    // Returns:
    //   1  -> Validly Authenticode-signed (outThumbprint populated with 32-byte SHA-256)
    //   0  -> Unsigned (TRUST_E_NOSIGNATURE)
    //  -1  -> Invalid, tampered, or untrusted signature
    int InspectAuthenticodeOnHandle(HANDLE hFile, const std::wstring& filePath, std::vector<BYTE>& outThumbprint)
    {
        outThumbprint.clear();

        WINTRUST_FILE_INFO fileInfo = {};
        fileInfo.cbStruct = sizeof(fileInfo);
        fileInfo.pcwszFilePath = filePath.c_str();
        fileInfo.hFile = hFile;
        fileInfo.pgKnownSubject = nullptr;

        WINTRUST_DATA wtData = {};
        wtData.cbStruct = sizeof(wtData);
        wtData.dwUIChoice = WTD_UI_NONE;
        wtData.fdwRevocationChecks = WTD_REVOKE_NONE; // Strictly offline (no outbound CRL/OCSP network calls)
        wtData.dwUnionChoice = WTD_CHOICE_FILE;
        wtData.pFile = &fileInfo;
        wtData.dwStateAction = WTD_STATEACTION_VERIFY;
        wtData.dwProvFlags = WTD_CACHE_ONLY_URL_RETRIEVAL | WTD_REVOCATION_CHECK_NONE;

        GUID policyGuid = WINTRUST_ACTION_GENERIC_VERIFY_V2;
        LONG status = WinVerifyTrust(static_cast<HWND>(INVALID_HANDLE_VALUE), &policyGuid, &wtData);

        int result = -1;
        if (status == ERROR_SUCCESS)
        {
            CRYPT_PROVIDER_DATA* provData = WTHelperProvDataFromStateData(wtData.hWVTStateData);
            CRYPT_PROVIDER_SGNR* signer = provData ? WTHelperGetProvSignerFromChain(provData, 0, FALSE, 0) : nullptr;
            CRYPT_PROVIDER_CERT* cert = signer ? WTHelperGetProvCertFromChain(signer, 0) : nullptr;
            if (cert && cert->pCert)
            {
                DWORD hashLen = 0;
                if (CertGetCertificateContextProperty(cert->pCert, CERT_SHA256_HASH_PROP_ID, nullptr, &hashLen) && hashLen == 32)
                {
                    outThumbprint.resize(hashLen);
                    if (CertGetCertificateContextProperty(cert->pCert, CERT_SHA256_HASH_PROP_ID, outThumbprint.data(), &hashLen) && hashLen == 32)
                    {
                        result = 1;
                    }
                }
            }
        }
        else if (status == TRUST_E_NOSIGNATURE)
        {
            DWORD lastErr = GetLastError();
            if (lastErr == TRUST_E_NOSIGNATURE || lastErr == TRUST_E_SUBJECT_FORM_UNKNOWN || lastErr == TRUST_E_PROVIDER_UNKNOWN)
            {
                result = 0;
            }
        }

        wtData.dwStateAction = WTD_STATEACTION_CLOSE;
        WinVerifyTrust(static_cast<HWND>(INVALID_HANDLE_VALUE), &policyGuid, &wtData);
        return result;
    }

    // Verifies required managed assemblies exist, are regular local non-reparse files, and — when this
    // native shim itself is Authenticode-signed — enforces same-signer Authenticode integrity on every
    // companion managed DLL (closing RequireAddinSig=1 proxy bypasses while keeping unsigned dev builds working).
    bool VerifyRequiredManagedFiles(const std::wstring& shimPath, const std::wstring& managedDir, std::vector<HANDLE>* heldHandles = nullptr)
    {
        HANDLE hShim = OpenVerifiedReadHandle(shimPath);
        if (hShim == INVALID_HANDLE_VALUE) return false;

        std::vector<BYTE> shimThumbprint;
        int shimSigState = InspectAuthenticodeOnHandle(hShim, shimPath, shimThumbprint);
        CloseHandle(hShim);

        // If the shim itself has a broken/tampered signature, fail closed.
        if (shimSigState < 0) return false;
        const bool requireSameSigner = (shimSigState == 1);

        const wchar_t* required[] = { kManagedDll, L"OKO.Core.dll", L"OKO.ComInterop.dll" };
        std::vector<HANDLE> opened;
        for (const wchar_t* file : required)
        {
            std::wstring full = managedDir + L"\\" + file;
            HANDLE hDll = OpenVerifiedReadHandle(full);
            if (hDll == INVALID_HANDLE_VALUE)
            {
                for (HANDLE h : opened) CloseHandle(h);
                return false;
            }

            if (requireSameSigner)
            {
                std::vector<BYTE> dllThumbprint;
                int dllSigState = InspectAuthenticodeOnHandle(hDll, full, dllThumbprint);
                if (dllSigState != 1 || dllThumbprint != shimThumbprint)
                {
                    CloseHandle(hDll);
                    for (HANDLE h : opened) CloseHandle(h);
                    return false;
                }
            }
            opened.push_back(hDll);
        }

        if (heldHandles)
        {
            *heldHandles = std::move(opened);
        }
        else
        {
            for (HANDLE h : opened) CloseHandle(h);
        }
        return true;
    }

    HRESULT RegSetString(HKEY root, const std::wstring& subKey, const wchar_t* valueName, const std::wstring& data, DWORD type = REG_SZ)
    {
        HKEY hKey = nullptr;
        LONG rc = RegCreateKeyExW(root, subKey.c_str(), 0, nullptr, REG_OPTION_NON_VOLATILE, KEY_WRITE, nullptr, &hKey, nullptr);
        if (rc != ERROR_SUCCESS) return HRESULT_FROM_WIN32(rc);
        DWORD bytes = static_cast<DWORD>((data.size() + 1) * sizeof(wchar_t));
        rc = RegSetValueExW(hKey, valueName, 0, type, reinterpret_cast<const BYTE*>(data.c_str()), bytes);
        RegCloseKey(hKey);
        return HRESULT_FROM_WIN32(rc);
    }

    HRESULT RegSetDword(HKEY root, const std::wstring& subKey, const wchar_t* valueName, DWORD data)
    {
        HKEY hKey = nullptr;
        LONG rc = RegCreateKeyExW(root, subKey.c_str(), 0, nullptr, REG_OPTION_NON_VOLATILE, KEY_WRITE, nullptr, &hKey, nullptr);
        if (rc != ERROR_SUCCESS) return HRESULT_FROM_WIN32(rc);
        rc = RegSetValueExW(hKey, valueName, 0, REG_DWORD, reinterpret_cast<const BYTE*>(&data), sizeof(DWORD));
        RegCloseKey(hKey);
        return HRESULT_FROM_WIN32(rc);
    }

    HRESULT RegCreateEmptyKey(HKEY root, const std::wstring& subKey)
    {
        HKEY hKey = nullptr;
        LONG rc = RegCreateKeyExW(root, subKey.c_str(), 0, nullptr, REG_OPTION_NON_VOLATILE, KEY_WRITE, nullptr, &hKey, nullptr);
        if (rc != ERROR_SUCCESS) return HRESULT_FROM_WIN32(rc);
        RegCloseKey(hKey);
        return S_OK;
    }

    // Cleans up any stale HKCU\Software\Classes\Interface\{IDTExtensibility2} override left by older builds,
    // strictly only when its TypeLib value points to this shim's LIBID (never touches other add-ins).
    void CleanupStaleIdtExt2InterfaceOverride()
    {
        std::wstring tlKey = std::wstring(kIdtExt2InterfaceKey) + L"\\TypeLib";
        wchar_t valBuf[128] = {};
        DWORD bytes = sizeof(valBuf);
        DWORD type = 0;
        if (RegGetValueW(HKEY_CURRENT_USER, tlKey.c_str(), nullptr, RRF_RT_REG_SZ, &type, valBuf, &bytes) == ERROR_SUCCESS)
        {
            if (_wcsicmp(valBuf, kLibIdStr) == 0)
            {
                RegDeleteTreeW(HKEY_CURRENT_USER, kIdtExt2InterfaceKey);
            }
        }
    }

    // Registers strictly OKO's own per-user TypeLib key without calling RegisterTypeLibForUser,
    // which would otherwise overwrite Microsoft's global IDTExtensibility2 HKCU Interface entry.
    HRESULT RegisterPerUserShimTypeLib(const std::wstring& shimPath)
    {
        size_t sep = shimPath.find_last_of(L"\\/");
        std::wstring helpDir = (sep != std::wstring::npos) ? shimPath.substr(0, sep) : L"";
        std::wstring tlRoot = std::wstring(L"Software\\Classes\\TypeLib\\") + kLibIdStr;
        std::wstring verKey = tlRoot + L"\\1.0";
#if defined(_WIN64)
        std::wstring archKey = verKey + L"\\0\\win64";
#else
        std::wstring archKey = verKey + L"\\0\\win32";
#endif
        HRESULT hr = RegSetString(HKEY_CURRENT_USER, verKey, nullptr, kLibHelpStr);
        if (FAILED(hr)) return hr;
        hr = RegSetString(HKEY_CURRENT_USER, archKey, nullptr, shimPath);
        if (FAILED(hr)) return hr;
        hr = RegSetString(HKEY_CURRENT_USER, verKey + L"\\FLAGS", nullptr, L"0");
        if (FAILED(hr)) return hr;
        return RegSetString(HKEY_CURRENT_USER, verKey + L"\\HELPDIR", nullptr, helpDir);
    }

    std::wstring PathToFileUri(const std::wstring& path)
    {
        if (!IsSafeLocalDrivePath(path)) return L"";
        wchar_t uriBuf[2048] = {};
        DWORD uriLen = static_cast<DWORD>(_countof(uriBuf));
        if (SUCCEEDED(UrlCreateFromPathW(path.c_str(), uriBuf, &uriLen, 0)))
        {
            return std::wstring(uriBuf);
        }
        return L"";
    }

    HRESULT EnsureClrStarted(IOkoCorRuntimeHost** ppHost)
    {
        if (!ppHost) return E_POINTER;
        *ppHost = nullptr;

        EnterCriticalSection(&g_clrLock);
        if (g_corHost != nullptr)
        {
            g_corHost->AddRef();
            *ppHost = g_corHost;
            LeaveCriticalSection(&g_clrLock);
            return S_OK;
        }

        HMODULE hMscoree = LoadLibraryExW(L"mscoree.dll", nullptr, LOAD_LIBRARY_SEARCH_SYSTEM32);
        if (!hMscoree)
        {
            LeaveCriticalSection(&g_clrLock);
            return HRESULT_FROM_WIN32(GetLastError());
        }

        FnCLRCreateInstance pClrCreateInstance = reinterpret_cast<FnCLRCreateInstance>(GetProcAddress(hMscoree, "CLRCreateInstance"));
        if (!pClrCreateInstance)
        {
            LeaveCriticalSection(&g_clrLock);
            return E_FAIL;
        }

        IOkoCLRMetaHost* pMetaHost = nullptr;
        IOkoCLRRuntimeInfo* pRuntimeInfo = nullptr;
        IOkoCorRuntimeHost* pCorHost = nullptr;

        HRESULT hr = pClrCreateInstance(CLSID_OkoCLRMetaHost, IID_OkoCLRMetaHost, reinterpret_cast<void**>(&pMetaHost));
        if (SUCCEEDED(hr) && pMetaHost)
        {
            hr = pMetaHost->GetRuntime(kRuntimeVersion, IID_OkoCLRRuntimeInfo, reinterpret_cast<void**>(&pRuntimeInfo));
        }
        if (SUCCEEDED(hr) && pRuntimeInfo)
        {
            BOOL loadable = FALSE;
            hr = pRuntimeInfo->IsLoadable(&loadable);
            if (SUCCEEDED(hr) && !loadable) hr = E_FAIL;
        }
        if (SUCCEEDED(hr) && pRuntimeInfo)
        {
            hr = pRuntimeInfo->GetInterface(CLSID_OkoCorRuntimeHost, IID_OkoCorRuntimeHost, reinterpret_cast<void**>(&pCorHost));
        }
        if (SUCCEEDED(hr) && pCorHost)
        {
            hr = pCorHost->Start();
            if (SUCCEEDED(hr))
            {
                pCorHost->AddRef(); // Keep one reference alive for DLL lifetime
                InterlockedExchangePointer(reinterpret_cast<PVOID volatile*>(&g_corHost), pCorHost);
                *ppHost = pCorHost;
                pCorHost = nullptr;
            }
        }

        if (pCorHost) pCorHost->Release();
        if (pRuntimeInfo) pRuntimeInfo->Release();
        if (pMetaHost) pMetaHost->Release();
        LeaveCriticalSection(&g_clrLock);
        return hr;
    }

    HRESULT CreateManagedAddInInstance(REFIID riid, void** ppvObject)
    {
        if (!ppvObject) return E_POINTER;
        *ppvObject = nullptr;

        std::wstring shimPath;
        std::wstring managedDir;
        std::vector<HANDLE> pinnedDllHandles;
        if (!GetModulePaths(shimPath, managedDir) ||
            !VerifyRequiredManagedFiles(shimPath, managedDir, &pinnedDllHandles))
        {
            return HRESULT_FROM_WIN32(ERROR_ACCESS_DENIED);
        }

        // Keep non-writable shared-read handles pinned across CLR assembly load to close TOCTOU swap windows
        struct HandleGuard
        {
            std::vector<HANDLE>& handles;
            ~HandleGuard() { for (HANDLE h : handles) CloseHandle(h); }
        } guard{ pinnedDllHandles };

        IOkoCorRuntimeHost* pHost = nullptr;
        HRESULT hr = EnsureClrStarted(&pHost);
        if (FAILED(hr) || !pHost) return hr;

        IUnknown* pDomainUnk = nullptr;
        IOkoAppDomain* pDomain = nullptr;
        IUnknown* pHandleUnk = nullptr;
        IOkoObjectHandle* pObjHandle = nullptr;
        VARIANT varUnwrapped;
        VariantInit(&varUnwrapped);

        hr = pHost->GetDefaultDomain(&pDomainUnk);
        if (SUCCEEDED(hr) && pDomainUnk)
        {
            hr = pDomainUnk->QueryInterface(IID_OkoAppDomain, reinterpret_cast<void**>(&pDomain));
        }

        if (SUCCEEDED(hr) && pDomain)
        {
            std::wstring fullManagedDll = managedDir + L"\\" + kManagedDll;
            BSTR bstrDll = SysAllocString(fullManagedDll.c_str());
            BSTR bstrClass = SysAllocString(kClassName);
            if (!bstrDll || !bstrClass)
            {
                hr = E_OUTOFMEMORY;
            }
            else
            {
                hr = pDomain->CreateInstanceFrom(bstrDll, bstrClass, &pHandleUnk);
            }
            if (bstrDll) SysFreeString(bstrDll);
            if (bstrClass) SysFreeString(bstrClass);
        }

        if (SUCCEEDED(hr) && pHandleUnk)
        {
            hr = pHandleUnk->QueryInterface(IID_OkoObjectHandle, reinterpret_cast<void**>(&pObjHandle));
        }

        if (SUCCEEDED(hr) && pObjHandle)
        {
            hr = pObjHandle->Unwrap(&varUnwrapped);
        }

        if (SUCCEEDED(hr))
        {
            IUnknown* pInstUnk = nullptr;
            if (varUnwrapped.vt == VT_UNKNOWN && varUnwrapped.punkVal) pInstUnk = varUnwrapped.punkVal;
            else if (varUnwrapped.vt == VT_DISPATCH && varUnwrapped.pdispVal) pInstUnk = varUnwrapped.pdispVal;
            else hr = E_UNEXPECTED;

            if (SUCCEEDED(hr) && pInstUnk)
            {
                hr = pInstUnk->QueryInterface(riid, ppvObject);
            }
        }

        VariantClear(&varUnwrapped);
        if (pObjHandle) pObjHandle->Release();
        if (pHandleUnk) pHandleUnk->Release();
        if (pDomain) pDomain->Release();
        if (pDomainUnk) pDomainUnk->Release();
        pHost->Release();
        return hr;
    }

    class OkoClassFactory final : public IClassFactory
    {
    public:
        OkoClassFactory() : _refCount(1) { InterlockedIncrement(&g_objectCount); }
        ~OkoClassFactory() { InterlockedDecrement(&g_objectCount); }

        STDMETHODIMP QueryInterface(REFIID riid, void** ppv) override
        {
            if (!ppv) return E_POINTER;
            if (riid == IID_IUnknown || riid == IID_IClassFactory)
            {
                *ppv = static_cast<IClassFactory*>(this);
                AddRef();
                return S_OK;
            }
            *ppv = nullptr;
            return E_NOINTERFACE;
        }

        STDMETHODIMP_(ULONG) AddRef() override
        {
            return static_cast<ULONG>(InterlockedIncrement(&_refCount));
        }

        STDMETHODIMP_(ULONG) Release() override
        {
            ULONG count = static_cast<ULONG>(InterlockedDecrement(&_refCount));
            if (count == 0) delete this;
            return count;
        }

        STDMETHODIMP CreateInstance(IUnknown* pUnkOuter, REFIID riid, void** ppvObject) override
        {
            if (pUnkOuter != nullptr) return CLASS_E_NOAGGREGATION;
            return CreateManagedAddInInstance(riid, ppvObject);
        }

        STDMETHODIMP LockServer(BOOL fLock) override
        {
            if (fLock)
            {
                InterlockedIncrement(&g_serverLockCount);
            }
            else
            {
                // Clamp at 0 via CAS loop so unmatched LockServer(FALSE) can never underflow.
                for (;;)
                {
                    LONG cur = InterlockedCompareExchange(&g_serverLockCount, 0, 0);
                    if (cur <= 0) break;
                    if (InterlockedCompareExchange(&g_serverLockCount, cur - 1, cur) == cur) break;
                }
            }
            return S_OK;
        }

    private:
        LONG _refCount;
    };

    HRESULT RegisterSingleExcelTaskPane(const std::wstring& codeBase, const wchar_t* progId, const wchar_t* clsid, const wchar_t* className)
    {
        std::wstring progRoot = std::wstring(L"Software\\Classes\\") + progId;
        std::wstring clsidRoot = std::wstring(L"Software\\Classes\\CLSID\\") + clsid;

        RegDeleteTreeW(HKEY_CURRENT_USER, clsidRoot.c_str());

        HRESULT hr = RegSetString(HKEY_CURRENT_USER, progRoot, nullptr, className);
        if (FAILED(hr)) return hr;
        hr = RegSetString(HKEY_CURRENT_USER, progRoot + L"\\CLSID", nullptr, clsid);
        if (FAILED(hr)) return hr;

        hr = RegSetString(HKEY_CURRENT_USER, clsidRoot, nullptr, className);
        if (FAILED(hr)) return hr;
        hr = RegSetString(HKEY_CURRENT_USER, clsidRoot + L"\\ProgId", nullptr, progId);
        if (FAILED(hr)) return hr;
        hr = RegCreateEmptyKey(HKEY_CURRENT_USER, clsidRoot + L"\\Control");
        if (FAILED(hr)) return hr;
        hr = RegCreateEmptyKey(HKEY_CURRENT_USER, clsidRoot + L"\\Programmable");
        if (FAILED(hr)) return hr;
        hr = RegSetString(HKEY_CURRENT_USER, clsidRoot + L"\\MiscStatus", nullptr, L"0");
        if (FAILED(hr)) return hr;
        hr = RegSetString(HKEY_CURRENT_USER, clsidRoot + L"\\MiscStatus\\1", nullptr, L"131473");
        if (FAILED(hr)) return hr;
        hr = RegCreateEmptyKey(HKEY_CURRENT_USER, clsidRoot + L"\\Implemented Categories\\" + kDotNetCategory);
        if (FAILED(hr)) return hr;
        hr = RegCreateEmptyKey(HKEY_CURRENT_USER, clsidRoot + L"\\Implemented Categories\\" + kActiveXCategory);
        if (FAILED(hr)) return hr;

        std::wstring inproc = clsidRoot + L"\\InprocServer32";
        hr = RegSetString(HKEY_CURRENT_USER, inproc, nullptr, L"%SystemRoot%\\System32\\mscoree.dll", REG_EXPAND_SZ);
        if (FAILED(hr)) return hr;
        hr = RegSetString(HKEY_CURRENT_USER, inproc, L"ThreadingModel", L"Both");
        if (FAILED(hr)) return hr;
        hr = RegSetString(HKEY_CURRENT_USER, inproc, L"Class", className);
        if (FAILED(hr)) return hr;
        hr = RegSetString(HKEY_CURRENT_USER, inproc, L"Assembly", kTaskPaneAssembly);
        if (FAILED(hr)) return hr;
        hr = RegSetString(HKEY_CURRENT_USER, inproc, L"RuntimeVersion", kRuntimeVersion);
        if (FAILED(hr)) return hr;
        return RegSetString(HKEY_CURRENT_USER, inproc, L"CodeBase", codeBase);
    }

    HRESULT RegisterExcelTaskPaneControl(const std::wstring& managedDir)
    {
        std::wstring codeBase = PathToFileUri(managedDir + L"\\OKO.Excel.dll");
        if (codeBase.empty()) return E_INVALIDARG;

        HRESULT hr = RegisterSingleExcelTaskPane(codeBase, kTaskPaneProgId, kTaskPaneClsid, kTaskPaneClass);
        if (FAILED(hr)) return hr;
        return RegisterSingleExcelTaskPane(codeBase, kLambdaPaneProgId, kLambdaPaneClsid, kLambdaPaneClass);
    }
}

BOOL APIENTRY DllMain(HMODULE hModule, DWORD ulReason, LPVOID lpvReserved)
{
    if (ulReason == DLL_PROCESS_ATTACH)
    {
        g_hModule = hModule;
        DisableThreadLibraryCalls(hModule);
        InitializeCriticalSection(&g_clrLock);
        g_clrLockReady = true;
    }
    else if (ulReason == DLL_PROCESS_DETACH)
    {
        // Only delete the critical section on explicit FreeLibrary (lpvReserved == nullptr);
        // during process exit other threads may have been terminated while holding locks.
        if (lpvReserved == nullptr && g_clrLockReady)
        {
            DeleteCriticalSection(&g_clrLock);
            g_clrLockReady = false;
        }
    }
    return TRUE;
}

STDAPI DllCanUnloadNow()
{
    // Never unload once CLR has been hosted in this process or any class factory / lock is active
    PVOID hostPtr = InterlockedCompareExchangePointer(reinterpret_cast<PVOID volatile*>(&g_corHost), nullptr, nullptr);
    if (hostPtr != nullptr ||
        InterlockedCompareExchange(&g_objectCount, 0, 0) > 0 ||
        InterlockedCompareExchange(&g_serverLockCount, 0, 0) > 0)
    {
        return S_FALSE;
    }
    return S_OK;
}

STDAPI DllGetClassObject(REFCLSID rclsid, REFIID riid, LPVOID* ppv)
{
    if (!ppv) return E_POINTER;
    *ppv = nullptr;
    if (rclsid != CLSID_OkoAddIn) return CLASS_E_CLASSNOTAVAILABLE;

    OkoClassFactory* factory = new (std::nothrow) OkoClassFactory();
    if (!factory) return E_OUTOFMEMORY;
    HRESULT hr = factory->QueryInterface(riid, ppv);
    factory->Release();
    return hr;
}

STDAPI DllRegisterServer()
{
    std::wstring shimPath;
    std::wstring managedDir;
    if (!GetModulePaths(shimPath, managedDir) || !VerifyRequiredManagedFiles(shimPath, managedDir))
    {
        return SELFREG_E_CLASS;
    }

    // 1. Clean any prior OKO registration (e.g. from OKOSetup.exe) then register ProgID & CLSID strictly under HKCU
    std::wstring progRoot = std::wstring(L"Software\\Classes\\") + kProgId;
    std::wstring clsidRoot = std::wstring(L"Software\\Classes\\CLSID\\") + kClsidStr;
    std::wstring inproc = clsidRoot + L"\\InprocServer32";

    RegDeleteTreeW(HKEY_CURRENT_USER, clsidRoot.c_str());
    CleanupStaleIdtExt2InterfaceOverride();

    HRESULT hr = RegSetString(HKEY_CURRENT_USER, progRoot, nullptr, kClassName);
    if (FAILED(hr)) return hr;
    hr = RegSetString(HKEY_CURRENT_USER, progRoot + L"\\CLSID", nullptr, kClsidStr);
    if (FAILED(hr)) return hr;

    hr = RegSetString(HKEY_CURRENT_USER, clsidRoot, nullptr, kClassName);
    if (FAILED(hr)) return hr;
    hr = RegSetString(HKEY_CURRENT_USER, clsidRoot + L"\\ProgId", nullptr, kProgId);
    if (FAILED(hr)) return hr;
    hr = RegSetString(HKEY_CURRENT_USER, clsidRoot + L"\\TypeLib", nullptr, kLibIdStr);
    if (FAILED(hr)) return hr;
    hr = RegSetString(HKEY_CURRENT_USER, clsidRoot + L"\\Version", nullptr, L"1.0");
    if (FAILED(hr)) return hr;
    hr = RegCreateEmptyKey(HKEY_CURRENT_USER, clsidRoot + L"\\Programmable");
    if (FAILED(hr)) return hr;
    hr = RegSetString(HKEY_CURRENT_USER, inproc, nullptr, shimPath);
    if (FAILED(hr)) return hr;
    hr = RegSetString(HKEY_CURRENT_USER, inproc, L"ThreadingModel", L"Both");
    if (FAILED(hr)) return hr;

    // 2. Register strictly OKO's own TypeLib key under HKCU (never overrides Microsoft's global IDTExtensibility2 Interface)
    hr = RegisterPerUserShimTypeLib(shimPath);
    if (FAILED(hr)) return hr;

    // 3. For Excel, also register the per-user OKO.ExcelTaskPaneHost ActiveX Custom Task Pane control
    if (kRegisterExcelTaskPane)
    {
        hr = RegisterExcelTaskPaneControl(managedDir);
        if (FAILED(hr)) return hr;
    }

    // 4. Register Office host add-in entry under HKCU\Software\Microsoft\Office\<Host>\Addins\<ProgId>
    hr = RegSetString(HKEY_CURRENT_USER, kOfficeAddinKey, L"FriendlyName", kFriendlyName);
    if (FAILED(hr)) return hr;
    hr = RegSetString(HKEY_CURRENT_USER, kOfficeAddinKey, L"Description", kDescription);
    if (FAILED(hr)) return hr;
    hr = RegSetDword(HKEY_CURRENT_USER, kOfficeAddinKey, L"LoadBehavior", 3);
    if (FAILED(hr)) return hr;
    hr = RegSetDword(HKEY_CURRENT_USER, kOfficeAddinKey, L"CommandLineSafe", 0);
    if (FAILED(hr)) return hr;

    return S_OK;
}

STDAPI DllUnregisterServer()
{
    std::wstring progRoot = std::wstring(L"Software\\Classes\\") + kProgId;
    std::wstring clsidRoot = std::wstring(L"Software\\Classes\\CLSID\\") + kClsidStr;
    std::wstring tlRoot = std::wstring(L"Software\\Classes\\TypeLib\\") + kLibIdStr;

    RegDeleteTreeW(HKEY_CURRENT_USER, kOfficeAddinKey);
    RegDeleteTreeW(HKEY_CURRENT_USER, progRoot.c_str());
    RegDeleteTreeW(HKEY_CURRENT_USER, clsidRoot.c_str());
    RegDeleteTreeW(HKEY_CURRENT_USER, tlRoot.c_str());
    CleanupStaleIdtExt2InterfaceOverride();

    if (kRegisterExcelTaskPane)
    {
        std::wstring tpProg = std::wstring(L"Software\\Classes\\") + kTaskPaneProgId;
        std::wstring tpClsid = std::wstring(L"Software\\Classes\\CLSID\\") + kTaskPaneClsid;
        RegDeleteTreeW(HKEY_CURRENT_USER, tpProg.c_str());
        RegDeleteTreeW(HKEY_CURRENT_USER, tpClsid.c_str());

        std::wstring lpProg = std::wstring(L"Software\\Classes\\") + kLambdaPaneProgId;
        std::wstring lpClsid = std::wstring(L"Software\\Classes\\CLSID\\") + kLambdaPaneClsid;
        RegDeleteTreeW(HKEY_CURRENT_USER, lpProg.c_str());
        RegDeleteTreeW(HKEY_CURRENT_USER, lpClsid.c_str());
    }

    return S_OK;
}
