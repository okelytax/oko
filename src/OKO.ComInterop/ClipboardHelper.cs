using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace OKO.ComInterop
{
    /// <summary>
    /// Win32 Unicode clipboard helper backed by a message-only NativeWindow and retry loop.
    /// Avoids Outlook/Office OLE thread flush hangs during Ribbon callbacks and never wipes
    /// prior clipboard content if OpenClipboard cannot be acquired.
    /// </summary>
    public static class ClipboardHelper
    {
        private const uint CfText = 1;
        private const uint CfUnicodeText = 13;
        private const uint GmemMoveable = 0x0002;
        private const int ClipboardAttempts = 15;
        private const int ClipboardRetryDelayMs = 50;
        private const int DefaultMaxReadChars = 65536;

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool OpenClipboard(IntPtr hWndNewOwner);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool EmptyClipboard();

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetClipboardData(uint uFormat, IntPtr hMem);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr GetClipboardData(uint uFormat);

        [DllImport("user32.dll")]
        private static extern bool IsClipboardFormatAvailable(uint format);

        [DllImport("user32.dll")]
        private static extern bool CloseClipboard();

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GlobalAlloc(uint uFlags, UIntPtr dwBytes);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GlobalLock(IntPtr hMem);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GlobalUnlock(IntPtr hMem);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GlobalFree(IntPtr hMem);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern UIntPtr GlobalSize(IntPtr hMem);

        private sealed class MessageOnlyOwnerWindow : NativeWindow, IDisposable
        {
            public MessageOnlyOwnerWindow()
            {
                // HWND_MESSAGE (-3) creates a real message-only clipboard owner without showing any UI.
                CreateHandle(new CreateParams { Parent = new IntPtr(-3) });
            }

            public void Dispose()
            {
                DestroyHandle();
            }
        }

        public static bool TrySetUnicodeText(string text, out string error)
        {
            error = null;
            if (text == null)
            {
                error = "Nothing to copy to the clipboard.";
                return false;
            }

            byte[] utf16Bytes = Encoding.Unicode.GetBytes(text + "\0");
            IntPtr hGlobal = GlobalAlloc(GmemMoveable, (UIntPtr)utf16Bytes.Length);
            if (hGlobal == IntPtr.Zero)
            {
                error = "Unable to allocate clipboard memory: " + new Win32Exception(Marshal.GetLastWin32Error()).Message;
                return false;
            }

            try
            {
                IntPtr locked = GlobalLock(hGlobal);
                if (locked == IntPtr.Zero)
                {
                    error = "Unable to lock clipboard memory: " + new Win32Exception(Marshal.GetLastWin32Error()).Message;
                    return false;
                }
                try
                {
                    Marshal.Copy(utf16Bytes, 0, locked, utf16Bytes.Length);
                }
                finally
                {
                    GlobalUnlock(hGlobal);
                }

                using (var owner = new MessageOnlyOwnerWindow())
                {
                    bool opened = false;
                    for (int attempt = 0; attempt < ClipboardAttempts; attempt++)
                    {
                        if (OpenClipboard(owner.Handle))
                        {
                            opened = true;
                            break;
                        }
                        if (attempt < ClipboardAttempts - 1)
                        {
                            Thread.Sleep(ClipboardRetryDelayMs);
                        }
                    }

                    if (!opened)
                    {
                        error = "Windows could not open the clipboard. Wait a moment and try again.";
                        return false;
                    }

                    try
                    {
                        if (!EmptyClipboard())
                        {
                            error = "Windows could not empty the clipboard: " + new Win32Exception(Marshal.GetLastWin32Error()).Message;
                            return false;
                        }
                        if (SetClipboardData(CfUnicodeText, hGlobal) == IntPtr.Zero)
                        {
                            error = "Windows could not publish Unicode text to the clipboard: " + new Win32Exception(Marshal.GetLastWin32Error()).Message;
                            return false;
                        }
                        // Ownership transferred to Windows once SetClipboardData succeeds.
                        hGlobal = IntPtr.Zero;
                        return true;
                    }
                    finally
                    {
                        CloseClipboard();
                    }
                }
            }
            catch (Exception ex)
            {
                error = "Unable to access the Windows clipboard: " + ex.Message;
                return false;
            }
            finally
            {
                if (hGlobal != IntPtr.Zero)
                {
                    GlobalFree(hGlobal);
                }
            }
        }

        /// <summary>
        /// Optional deterministic hook for automated safe regression tests so they never read or mutate the host clipboard.
        /// Returns Tuple(hasRichOrHtml, hasPlainText).
        /// </summary>
        public static Func<Tuple<bool, bool>> AutomationPasteProbe { get; set; }

        /// <summary>
        /// Optional deterministic hook for reading Unicode clipboard text in automated tests without touching the OS clipboard.
        /// </summary>
        public static Func<string> AutomationReadTextHook { get; set; }

        public static bool TryGetUnicodeText(out string text)
        {
            return TryGetUnicodeText(out text, DefaultMaxReadChars);
        }

        public static bool TryGetUnicodeText(out string text, int maxChars)
        {
            text = string.Empty;
            if (maxChars <= 0) maxChars = DefaultMaxReadChars;
            Func<string> hook = AutomationReadTextHook;
            if (hook != null)
            {
                string raw = hook() ?? string.Empty;
                text = raw.Length > maxChars ? raw.Substring(0, maxChars) : raw;
                return !string.IsNullOrEmpty(text);
            }

            try
            {
                bool opened = false;
                for (int attempt = 0; attempt < ClipboardAttempts; attempt++)
                {
                    if (OpenClipboard(IntPtr.Zero))
                    {
                        opened = true;
                        break;
                    }
                    if (attempt < ClipboardAttempts - 1)
                    {
                        Thread.Sleep(25);
                    }
                }

                if (!opened)
                {
                    return false;
                }

                try
                {
                    // 1. Prefer CF_UNICODETEXT with GlobalSize bounds checking (prevents AV & LOH spikes)
                    IntPtr handle = GetClipboardData(CfUnicodeText);
                    if (handle != IntPtr.Zero)
                    {
                        ulong totalBytes = GlobalSize(handle).ToUInt64();
                        if (totalBytes >= 2)
                        {
                            int maxBytes = (int)Math.Min(totalBytes, (ulong)maxChars * 2UL);
                            int charCap = maxBytes / 2;
                            IntPtr locked = GlobalLock(handle);
                            if (locked != IntPtr.Zero)
                            {
                                try
                                {
                                    char[] buf = new char[charCap];
                                    Marshal.Copy(locked, buf, 0, charCap);
                                    int nulIdx = Array.IndexOf(buf, '\0');
                                    int len = nulIdx >= 0 ? nulIdx : charCap;
                                    text = len > 0 ? new string(buf, 0, len) : string.Empty;
                                    return !string.IsNullOrEmpty(text);
                                }
                                finally
                                {
                                    GlobalUnlock(handle);
                                }
                            }
                        }
                    }

                    // 2. Fallback to CF_TEXT (ANSI) if CF_UNICODETEXT is absent
                    IntPtr ansiHandle = GetClipboardData(CfText);
                    if (ansiHandle != IntPtr.Zero)
                    {
                        ulong totalBytes = GlobalSize(ansiHandle).ToUInt64();
                        if (totalBytes >= 1)
                        {
                            int byteCap = (int)Math.Min(totalBytes, (ulong)maxChars);
                            IntPtr locked = GlobalLock(ansiHandle);
                            if (locked != IntPtr.Zero)
                            {
                                try
                                {
                                    byte[] buf = new byte[byteCap];
                                    Marshal.Copy(locked, buf, 0, byteCap);
                                    int nulIdx = Array.IndexOf(buf, (byte)0);
                                    int len = nulIdx >= 0 ? nulIdx : byteCap;
                                    text = len > 0 ? Encoding.Default.GetString(buf, 0, len) : string.Empty;
                                    return !string.IsNullOrEmpty(text);
                                }
                                finally
                                {
                                    GlobalUnlock(ansiHandle);
                                }
                            }
                        }
                    }

                    return false;
                }
                finally
                {
                    CloseClipboard();
                }
            }
            catch
            {
                text = string.Empty;
                return false;
            }
        }

        public static bool HasAnyPasteableContent(out bool hasRichOrHtml, out bool hasPlainText)
        {
            hasRichOrHtml = false;
            hasPlainText = false;
            Func<Tuple<bool, bool>> probe = AutomationPasteProbe;
            if (probe != null)
            {
                Tuple<bool, bool> result = probe();
                if (result == null) return false;
                hasRichOrHtml = result.Item1;
                hasPlainText = result.Item2;
                return hasRichOrHtml || hasPlainText;
            }
            try
            {
                hasRichOrHtml = Clipboard.ContainsData(DataFormats.Html) || Clipboard.ContainsData(DataFormats.Rtf);
                hasPlainText = Clipboard.ContainsText(TextDataFormat.UnicodeText) || Clipboard.ContainsText(TextDataFormat.Text);
                return hasRichOrHtml || hasPlainText;
            }
            catch
            {
                return false;
            }
        }
    }
}
