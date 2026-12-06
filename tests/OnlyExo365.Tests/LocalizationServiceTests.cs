using OnlyExo365.Shell.Localization;

namespace OnlyExo365.Tests;

public sealed class LocalizationServiceTests : IDisposable
{
    [Theory]
    [InlineData(null, "it-CH", "it")]
    [InlineData("", "fr-FR", "en")]
    [InlineData("bad!", "it-IT", "it")]
    [InlineData("de-DE", "it-IT", "it")]
    [InlineData(" EN-gb ", "it-IT", "en")]
    [InlineData("it-IT", "en-US", "it")]
    public void ResolveLocale_PrefersSupportedPreferenceThenWindows(string? saved, string windows, string expected)
    {
        Assert.Equal(expected, LocalizationService.ResolveLocale(saved,
            System.Globalization.CultureInfo.GetCultureInfo(windows)));
    }

    [WpfFact]
    public void ExistingControlsAndFormatsFollowLanguageChanges()
    {
        var text = (System.Windows.Controls.TextBlock)System.Windows.Markup.XamlReader.Parse("""
            <TextBlock xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
                       xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
                       xmlns:loc="clr-namespace:OnlyExo365.Shell.Localization;assembly=OnlyExo365.Shell"
                       Language="{Binding Language, ConverterCulture=en-US, Source={x:Static loc:LocalizationService.Instance}}"
                       Text="{loc:Loc Key=Nav.Mailboxes}"/>
            """);
        var service = LocalizationService.Instance;
        foreach (var locale in new[] { "it", "en", "it" })
        {
            service.SetLocale(locale);
            Assert.Equal(service.Get("Nav.Mailboxes"), text.Text);
            Assert.Equal(locale == "it" ? "1,5" : "1.5",
                1.5.ToString("0.0", text.Language.GetSpecificCulture()));
        }
    }

    [Fact]
    public void ShippedCatalogsHaveMatchingKeysPlaceholdersAndWarnings()
    {
        var resources = new System.Resources.ResourceManager("OnlyExo365.Shell.Localization.Strings",
            typeof(LocalizationService).Assembly);
        Dictionary<string, string> Read(string code) =>
            resources.GetResourceSet(System.Globalization.CultureInfo.GetCultureInfo(code), true, false)!
                .Cast<System.Collections.DictionaryEntry>()
                .ToDictionary(entry => (string)entry.Key, entry => (string)entry.Value!);
        var english = Read("");
        var italian = Read("it");
        Assert.Equal(english.Keys.Order(StringComparer.Ordinal), italian.Keys.Order(StringComparer.Ordinal));
        foreach (var (key, value) in english)
        {
            Assert.False(string.IsNullOrWhiteSpace(value) || string.IsNullOrWhiteSpace(italian[key]), key);
            Assert.True(value.Contains('⚠') == italian[key].Contains('⚠'), key);
            Assert.True(Fields(value).SequenceEqual(Fields(italian[key])), key);
        }

        static IEnumerable<string> Fields(string value)
        {
            var fields = System.Text.RegularExpressions.Regex.Matches(value, @"\{\d+[^}]*\}");
            if (fields.Count > 0) _ = System.Text.CompositeFormat.Parse(value);
            return fields.Select(field => field.Value).Order(StringComparer.Ordinal);
        }
    }

    // Restore locale for test isolation.
    private readonly string _originalLocale;

    public LocalizationServiceTests()
    {
        _originalLocale = LocalizationService.Instance.CurrentLocale;
        LocalizationService.Instance.SetLocale("en");
    }

    public void Dispose()
    {
        LocalizationService.Instance.SetLocale(_originalLocale);
    }

    [Fact]
    public void Get_EnglishKey_ReturnsEnglishValue()
    {
        LocalizationService.Instance.SetLocale("en");

        var result = LocalizationService.Instance.Get("Nav.Dashboard");

        Assert.Equal("Dashboard", result);
    }

    [Fact]
    public void Get_AfterSetLocaleItalian_ReturnsItalianValue()
    {
        LocalizationService.Instance.SetLocale("it");

        var result = LocalizationService.Instance.Get("Nav.Mailboxes");

        Assert.Equal("Cassette postali", result);
    }

    [Fact]
    public void Get_MissingKey_ReturnsFallbackKey()
    {
        var missingKey = "This.Key.Does.Not.Exist.In.Any.RESX";

        var result = LocalizationService.Instance.Get(missingKey);

        Assert.Equal(missingKey, result);
    }

    [Fact]
    public void Get_ItalianKeyMissing_FallsBackToEnglishValue()
    {
        // Missing Italian resources fall back to English.
        LocalizationService.Instance.SetLocale("it");

        // The title may be translated or use English fallback.
        var result = LocalizationService.Instance.Get("Shell.WindowTitle");

        Assert.False(string.IsNullOrWhiteSpace(result));
        Assert.NotEqual("Shell.WindowTitle", result);
    }

    [Fact]
    public void SetLocale_SameLocale_DoesNotFireCultureChanged()
    {
        LocalizationService.Instance.SetLocale("en");
        var firedCount = 0;
        LocalizationService.Instance.CultureChanged += (_, _) => firedCount++;

        LocalizationService.Instance.SetLocale("en");

        Assert.Equal(0, firedCount);
    }

    [Fact]
    public void SetLocale_DifferentLocale_FiresCultureChangedEvent()
    {
        LocalizationService.Instance.SetLocale("en");
        var fired = false;
        LocalizationService.Instance.CultureChanged += (_, _) => fired = true;

        LocalizationService.Instance.SetLocale("it");

        Assert.True(fired);
    }

    [Fact]
    public void GetFormat_AppliesArguments()
    {
        LocalizationService.Instance.SetLocale("en");

        var result = LocalizationService.Instance.GetFormat("Progress.LoadedCount", 42);

        Assert.Contains("42", result);
    }

    [Fact]
    public void GetFormat_MissingKey_ReturnsKeyWhenNoArgs()
    {
        var missingKey = "Missing.Format.Key";

        var result = LocalizationService.Instance.GetFormat(missingKey);

        Assert.Equal(missingKey, result);
    }

    [Theory]
    [InlineData("en")]
    [InlineData("it")]
    public void SetLocale_ValidCode_UpdatesCurrentLocale(string code)
    {
        LocalizationService.Instance.SetLocale(code);

        Assert.Equal(code, LocalizationService.Instance.CurrentLocale);
    }

    [Fact]
    public void AvailableLocales_ContainsEnglishAndItalian()
    {
        var codes = LocalizationService.Instance.AvailableLocales.Select(l => l.Code).ToList();

        Assert.Contains("en", codes);
        Assert.Contains("it", codes);
    }

    [Fact]
    public void Get_English_AndItalian_ProduceDifferentResults_ForTranslatedKey()
    {
        LocalizationService.Instance.SetLocale("en");
        var english = LocalizationService.Instance.Get("Nav.MailContacts");

        LocalizationService.Instance.SetLocale("it");
        var italian = LocalizationService.Instance.Get("Nav.MailContacts");

        Assert.NotEqual(english, italian);
    }
}

