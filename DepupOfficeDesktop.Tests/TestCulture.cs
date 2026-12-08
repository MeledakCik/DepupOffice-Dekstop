using System.Globalization;
using System.Runtime.CompilerServices;

namespace DepupOfficeDesktop.Tests;

/// <summary>
/// Jalankan seluruh tes dengan budaya Windows lain, mis. Indonesia (desimal koma):
/// <c>DEPUP_TEST_CULTURE=id-ID dotnet test</c>. Menangkap angka yang tertulis "1,5" di XML docx/xlsx atau input yang
/// salah terbaca di komputer pengguna Indonesia, yang tidak terlihat bila tes berjalan di Windows berbahasa Inggris.
/// </summary>
internal static class TestCulture
{
    [ModuleInitializer]
    internal static void Apply()
    {
        if (Environment.GetEnvironmentVariable("DEPUP_TEST_CULTURE") is not { Length: > 0 } name) return;
        var culture = CultureInfo.GetCultureInfo(name);
        CultureInfo.DefaultThreadCurrentCulture = culture;
        CultureInfo.DefaultThreadCurrentUICulture = culture;
        CultureInfo.CurrentCulture = culture;
        CultureInfo.CurrentUICulture = culture;
    }
}
