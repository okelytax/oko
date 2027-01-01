using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Reflection;

namespace OKO.Tests
{
    [AttributeUsage(AttributeTargets.Method)]
    public sealed class TestAttribute : Attribute { }

    public static class Assert
    {
        public static void IsTrue(bool condition, string message = null)
        {
            if (!condition) throw new Exception(message ?? "Expected condition to be true.");
        }

        public static void IsFalse(bool condition, string message = null)
        {
            if (condition) throw new Exception(message ?? "Expected condition to be false.");
        }

        public static void AreEqual<T>(T expected, T actual, string message = null)
        {
            if (!EqualityComparer<T>.Default.Equals(expected, actual))
            {
                throw new Exception($"{message ?? "Values differ."} Expected: <{expected}>, Actual: <{actual}>");
            }
        }

        public static void AreNear(double expected, double actual, double tolerance = 1e-4, string message = null)
        {
            if (Math.Abs(expected - actual) > tolerance)
            {
                throw new Exception($"{message ?? "Numeric values differ."} Expected: <{expected}>, Actual: <{actual}>, Tol: <{tolerance}>");
            }
        }

        public static void Contains(string substring, string actual, string message = null)
        {
            if (actual == null || actual.IndexOf(substring, StringComparison.Ordinal) < 0)
            {
                throw new Exception($"{message ?? "Expected substring not found."} Expected substring: <{substring}>, Actual: <{actual}>");
            }
        }

        public static void DoesNotContain(string substring, string actual, string message = null)
        {
            if (actual != null && actual.IndexOf(substring, StringComparison.Ordinal) >= 0)
            {
                throw new Exception($"{message ?? "Unexpected substring found."} Forbidden: <{substring}>, Actual: <{actual}>");
            }
        }

        public static void NotNull(object value, string message = null)
        {
            if (value == null) throw new Exception(message ?? "Expected non-null value.");
        }
    }

    public static class Program
    {
        public static int Main(string[] args)
        {
            string filter = null;
            bool listOnly = false;
            for (int i = 0; i < args.Length; i++)
            {
                if (args[i] == "--filter")
                {
                    if (i + 1 >= args.Length)
                    {
                        Console.Error.WriteLine("ERROR: --filter requires a value.");
                        return 2;
                    }
                    filter = args[++i];
                }
                else if (args[i] == "--list")
                {
                    listOnly = true;
                }
                else
                {
                    Console.Error.WriteLine($"ERROR: Unknown argument: {args[i]}");
                    return 2;
                }
            }

            var asm = Assembly.GetExecutingAssembly();
            var methods = asm.GetTypes()
                .OrderBy(t => t.Name, StringComparer.Ordinal)
                .SelectMany(t => t.GetMethods(BindingFlags.Public | BindingFlags.Static)
                    .Where(m => m.GetCustomAttribute<TestAttribute>() != null)
                    .OrderBy(m => m.Name, StringComparer.Ordinal))
                .Where(m => string.IsNullOrEmpty(filter) ||
                            (m.DeclaringType.Name + "." + m.Name).IndexOf(filter, StringComparison.OrdinalIgnoreCase) >= 0)
                .ToList();

            if (listOnly)
            {
                foreach (MethodInfo m in methods)
                {
                    Console.WriteLine($"{m.DeclaringType.Name}.{m.Name}");
                }
                Console.WriteLine($"OKO.Tests: {methods.Count} matching test(s).");
                return methods.Count > 0 || string.IsNullOrEmpty(filter) ? 0 : 2;
            }

            if (methods.Count == 0)
            {
                Console.Error.WriteLine($"ERROR: No unit tests matched filter '{filter}'.");
                return 2;
            }

            int passed = 0;
            int failed = 0;
            var sw = Stopwatch.StartNew();

            foreach (MethodInfo method in methods)
            {
                string fullName = $"{method.DeclaringType.Name}.{method.Name}";
                try
                {
                    method.Invoke(null, null);
                    passed++;
                }
                catch (TargetInvocationException tie)
                {
                    failed++;
                    Console.WriteLine($"[FAIL] {fullName}: {tie.InnerException?.Message ?? tie.Message}");
                }
                catch (Exception ex)
                {
                    failed++;
                    Console.WriteLine($"[FAIL] {fullName}: {ex.Message}");
                }
            }

            sw.Stop();
            Console.WriteLine($"OKO.Tests: {passed} passed, {failed} failed ({methods.Count} total) in {sw.ElapsedMilliseconds} ms.");
            return failed == 0 ? 0 : 1;
        }
    }
}
