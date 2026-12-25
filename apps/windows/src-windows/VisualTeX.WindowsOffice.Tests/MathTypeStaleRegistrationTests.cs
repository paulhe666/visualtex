using Microsoft.Win32;
using VisualTeX.WordVsto;

namespace VisualTeX.WindowsOffice.Tests;

// A MathType registration whose program is gone (uninstalled or moved) must not count as an installed MathType: Word
// would start nothing on a double-click and show its Equation Editor 3.0 message instead.
public sealed class MathTypeStaleRegistrationTests
{
    [Theory]
    [InlineData("\"{0}\"", true, true)]
    [InlineData("{0} -Embedding", true, true)]
    [InlineData("\"{0}\"", false, false)]
    [InlineData("{0} -Embedding", false, false)]
    public void RegistrationCountsOnlyWhileItsProgramExists(string command, bool programExists, bool expected)
    {
        var name = "VisualTeXTest" + Guid.NewGuid().ToString("N");
        var clsid = Guid.NewGuid();
        var folder = Path.Combine(Path.GetTempPath(), name);
        var program = Path.Combine(folder, "MathType.exe");
        var classKey = @"Software\Classes\CLSID\" + clsid.ToString("B");
        var progIdKey = @"Software\Classes\" + name;
        try
        {
            Directory.CreateDirectory(folder);
            if (programExists) File.WriteAllBytes(program, Array.Empty<byte>());
            using (var key = Registry.CurrentUser.CreateSubKey(classKey))
            {
                key.SetValue(null, "MathType test registration");
                using var server = key.CreateSubKey("LocalServer32");
                server.SetValue(null, string.Format(command, program));
            }
            using (var key = Registry.CurrentUser.CreateSubKey(progIdKey + @"\CLSID"))
                key.SetValue(null, clsid.ToString("B"));

            Assert.Equal(expected, MathTypeOleInterop.TryResolveCapabilities(name, out _));
        }
        finally
        {
            Registry.CurrentUser.DeleteSubKeyTree(classKey, throwOnMissingSubKey: false);
            Registry.CurrentUser.DeleteSubKeyTree(progIdKey, throwOnMissingSubKey: false);
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }
}
