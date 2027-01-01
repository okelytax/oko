using System;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

namespace OKO.ComInterop
{
    /// <summary>
    /// Safe late-bound COM automation utilities and embedded resource helpers.
    /// </summary>
    public static class ComHelper
    {
        public static void SafeRelease(object comObj)
        {
            if (comObj != null && Marshal.IsComObject(comObj))
            {
                try
                {
                    Marshal.ReleaseComObject(comObj);
                }
                catch
                {
                    // Ignore release errors during host teardown
                }
            }
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        public static void CollectGarbageForComShutdown()
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        public static bool SameComIdentity(object left, object right)
        {
            if (ReferenceEquals(left, right)) return true;
            if (left == null || right == null || !Marshal.IsComObject(left) || !Marshal.IsComObject(right)) return false;
            IntPtr first = IntPtr.Zero;
            IntPtr second = IntPtr.Zero;
            try
            {
                first = Marshal.GetIUnknownForObject(left);
                second = Marshal.GetIUnknownForObject(right);
                return first == second;
            }
            finally
            {
                if (first != IntPtr.Zero) Marshal.Release(first);
                if (second != IntPtr.Zero) Marshal.Release(second);
            }
        }

        /// <summary>
        /// O(1) COM identity set for deduplicating merged PowerPoint/Word cells without O(N^2) SameComIdentity scans.
        /// Uses canonical IUnknown pointers for live COM RCWs and reference identity for managed test fakes.
        /// </summary>
        public sealed class ComIdentitySet
        {
            private readonly System.Collections.Generic.HashSet<IntPtr> _comPointers = new System.Collections.Generic.HashSet<IntPtr>();
            private readonly System.Collections.Generic.HashSet<object> _managedRefs = new System.Collections.Generic.HashSet<object>(ReferenceEqualityComparer.Instance);

            public bool Add(object obj)
            {
                if (obj == null) return false;
                if (Marshal.IsComObject(obj))
                {
                    IntPtr unk = IntPtr.Zero;
                    try
                    {
                        unk = Marshal.GetIUnknownForObject(obj);
                        return _comPointers.Add(unk);
                    }
                    finally
                    {
                        if (unk != IntPtr.Zero) Marshal.Release(unk);
                    }
                }
                return _managedRefs.Add(obj);
            }

            private sealed class ReferenceEqualityComparer : System.Collections.Generic.IEqualityComparer<object>
            {
                public static readonly ReferenceEqualityComparer Instance = new ReferenceEqualityComparer();
                public new bool Equals(object x, object y) => ReferenceEquals(x, y);
                public int GetHashCode(object obj) => obj == null ? 0 : RuntimeHelpers.GetHashCode(obj);
            }
        }

        public static string ReadEmbeddedResource(Assembly assembly, string resourceSuffix)
        {
            string[] names = assembly.GetManifestResourceNames();
            foreach (string name in names)
            {
                if (name.EndsWith(resourceSuffix, StringComparison.OrdinalIgnoreCase))
                {
                    using (Stream stream = assembly.GetManifestResourceStream(name))
                    {
                        if (stream == null) return null;
                        using (var reader = new StreamReader(stream))
                        {
                            return reader.ReadToEnd();
                        }
                    }
                }
            }
            throw new FileNotFoundException($"Embedded resource ending with '{resourceSuffix}' was not found in {assembly.GetName().Name}.");
        }

        public static bool TryExecuteMso(object commandBars, string idMso)
        {
            if (commandBars == null || string.IsNullOrEmpty(idMso)) return false;
            try
            {
                dynamic cb = commandBars;
                if (cb.GetEnabledMso(idMso))
                {
                    cb.ExecuteMso(idMso);
                    return true;
                }
            }
            catch
            {
                // Host or context may not expose this idMso
            }
            return false;
        }

        public static bool TryGetEnabledMso(object commandBars, string idMso)
        {
            if (commandBars == null || string.IsNullOrEmpty(idMso)) return false;
            try
            {
                dynamic cb = commandBars;
                return (bool)cb.GetEnabledMso(idMso);
            }
            catch
            {
                return false;
            }
        }

        public static object SafeGetProperty(object target, string propertyName)
        {
            if (target == null) return null;
            try
            {
                return target.GetType().InvokeMember(
                    propertyName,
                    BindingFlags.GetProperty | BindingFlags.Public | BindingFlags.Instance,
                    null,
                    target,
                    null);
            }
            catch
            {
                return null;
            }
        }
    }
}
