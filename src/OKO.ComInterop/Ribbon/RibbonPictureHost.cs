using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace OKO.ComInterop.Ribbon
{
    /// <summary>
    /// Zero-PIA COM helper converting 32-bit premultiplied-alpha GDI+ Bitmaps into native OLE
    /// <c>IPictureDisp</c> objects accepted by Office RibbonX <c>getImage</c> callbacks.
    /// Transfers HBITMAP ownership (<c>fOwn = true</c>) to the returned COM object so Office's
    /// release frees the GDI handle deterministically with zero leaks.
    /// </summary>
    public static class RibbonPictureHost
    {
        private static Guid IID_IPictureDisp = new Guid("7BF80981-BF32-101A-8BBB-00AA00300CAB");
        private const int PICTYPE_BITMAP = 1;
        private const int BI_RGB = 0;
        private const uint DIB_RGB_COLORS = 0;
        private const int LOGPIXELSX = 88;

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAPINFOHEADER
        {
            public uint biSize;
            public int biWidth;
            public int biHeight;
            public ushort biPlanes;
            public ushort biBitCount;
            public uint biCompression;
            public uint biSizeImage;
            public int biXPelsPerMeter;
            public int biYPelsPerMeter;
            public uint biClrUsed;
            public uint biClrImportant;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAPINFO
        {
            public BITMAPINFOHEADER bmiHeader;
            public uint bmiColors;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct PICTDESC_BITMAP
        {
            public int cbSizeofstruct;
            public int picType;
            public IntPtr hbitmap;
            public IntPtr hpal;
            public int padding;
        }

        [DllImport("gdi32.dll", SetLastError = true)]
        private static extern IntPtr CreateDIBSection(
            IntPtr hdc,
            [In] ref BITMAPINFO pbmi,
            uint iUsage,
            out IntPtr ppvBits,
            IntPtr hSection,
            uint dwOffset);

        [DllImport("gdi32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DeleteObject(IntPtr hObject);

        [DllImport("user32.dll")]
        private static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDC);

        [DllImport("gdi32.dll")]
        private static extern int GetDeviceCaps(IntPtr hdc, int nIndex);

        [DllImport("oleaut32.dll")]
        private static extern int OleCreatePictureIndirect(
            ref PICTDESC_BITMAP pictdesc,
            ref Guid riid,
            [MarshalAs(UnmanagedType.Bool)] bool fOwn,
            [MarshalAs(UnmanagedType.IUnknown)] out object ppvObj);

        /// <summary>
        /// Computes physical pixel icon dimension scaled cleanly to the current Windows display DPI
        /// (16/32 at 96 DPI, 20/40 at 120 DPI, 24/48 at 144 DPI, 32/64 at 192 DPI).
        /// </summary>
        public static int GetTargetIconPixels(bool isLarge)
        {
            int dpi = 96;
            IntPtr hdc = IntPtr.Zero;
            try
            {
                hdc = GetDC(IntPtr.Zero);
                if (hdc != IntPtr.Zero)
                {
                    int raw = GetDeviceCaps(hdc, LOGPIXELSX);
                    if (raw >= 96 && raw <= 384) dpi = raw;
                }
            }
            catch { }
            finally
            {
                if (hdc != IntPtr.Zero)
                {
                    try { ReleaseDC(IntPtr.Zero, hdc); } catch { }
                }
            }

            double scale = Math.Max(1.0, Math.Min(2.0, dpi / 96.0));
            int basePx = isLarge ? 32 : 16;
            return (int)Math.Round(basePx * scale);
        }

        /// <summary>
        /// Converts a GDI+ <see cref="Bitmap"/> into a 32bpp premultiplied-alpha <c>IPictureDisp</c>
        /// with <c>fOwn = true</c>. Does not dispose <paramref name="source"/>; callers should dispose it.
        /// </summary>
        public static object CreatePictureDispFromBitmap(Bitmap source)
        {
            if (source == null || source.Width <= 0 || source.Height <= 0) return null;

            Bitmap premul = null;
            bool ownsPremul = false;
            IntPtr hBitmap = IntPtr.Zero;
            try
            {
                if (source.PixelFormat == PixelFormat.Format32bppPArgb)
                {
                    premul = source;
                }
                else
                {
                    premul = new Bitmap(source.Width, source.Height, PixelFormat.Format32bppPArgb);
                    ownsPremul = true;
                    using (Graphics g = Graphics.FromImage(premul))
                    {
                        g.Clear(Color.Transparent);
                        g.DrawImageUnscaled(source, 0, 0);
                    }
                }

                int width = premul.Width;
                int height = premul.Height;

                var bmi = new BITMAPINFO
                {
                    bmiHeader = new BITMAPINFOHEADER
                    {
                        biSize = (uint)Marshal.SizeOf(typeof(BITMAPINFOHEADER)),
                        biWidth = width,
                        biHeight = -height, // top-down DIB matches BitmapData scanlines directly
                        biPlanes = 1,
                        biBitCount = 32,
                        biCompression = BI_RGB,
                        biSizeImage = (uint)(width * height * 4)
                    }
                };

                hBitmap = CreateDIBSection(IntPtr.Zero, ref bmi, DIB_RGB_COLORS, out IntPtr pvBits, IntPtr.Zero, 0);
                if (hBitmap == IntPtr.Zero || pvBits == IntPtr.Zero)
                {
                    return null;
                }

                BitmapData data = premul.LockBits(
                    new Rectangle(0, 0, width, height),
                    ImageLockMode.ReadOnly,
                    PixelFormat.Format32bppPArgb);
                try
                {
                    int rowBytes = width * 4;
                    byte[] rowBuf = new byte[rowBytes];
                    for (int y = 0; y < height; y++)
                    {
                        IntPtr srcRow = IntPtr.Add(data.Scan0, y * data.Stride);
                        IntPtr dstRow = IntPtr.Add(pvBits, y * rowBytes);
                        Marshal.Copy(srcRow, rowBuf, 0, rowBytes);
                        Marshal.Copy(rowBuf, 0, dstRow, rowBytes);
                    }
                }
                finally
                {
                    premul.UnlockBits(data);
                }

                var desc = new PICTDESC_BITMAP
                {
                    cbSizeofstruct = Marshal.SizeOf(typeof(PICTDESC_BITMAP)),
                    picType = PICTYPE_BITMAP,
                    hbitmap = hBitmap,
                    hpal = IntPtr.Zero
                };

                Guid iid = IID_IPictureDisp;
                int hr = OleCreatePictureIndirect(ref desc, ref iid, fOwn: true, out object picture);
                if (hr != 0 || picture == null)
                {
                    DeleteObject(hBitmap);
                    hBitmap = IntPtr.Zero;
                    return null;
                }

                // Ownership transferred to IPictureDisp (fOwn = true)
                hBitmap = IntPtr.Zero;
                return picture;
            }
            catch
            {
                if (hBitmap != IntPtr.Zero)
                {
                    try { DeleteObject(hBitmap); } catch { }
                }
                return null;
            }
            finally
            {
                if (ownsPremul && premul != null)
                {
                    premul.Dispose();
                }
            }
        }
    }
}
