using System.ComponentModel;
using System.Globalization;
using System.Windows.Markup;
using System.Resources;

namespace OnlyExo365.Shell.Localization;

public sealed class LocalizationService : ILocalizationService, INotifyPropertyChanged
{
    private static readonly ResourceManager _rm =
        new("OnlyExo365.Shell.Localization.Strings",
            typeof(LocalizationService).Assembly);

    private string _currentLocale = "en";

    public static LocalizationService Instance { get; } = new();

    private LocalizationService() { }

    public string CurrentLocale => _currentLocale;

    public IReadOnlyList<LocaleOption> AvailableLocales { get; } =
    [
        new LocaleOption("en", "English"),
        new LocaleOption("it", "Italiano")
    ];

    public string this[string key] => Get(key);

    public CultureInfo FormatCulture => CultureInfo.GetCultureInfo(_currentLocale == "it" ? "it-IT" : "en-US");
    public XmlLanguage Language => XmlLanguage.GetLanguage(FormatCulture.IetfLanguageTag);

    internal static string ResolveLocale(string? preference, CultureInfo systemLanguage)
    {
        var code = preference?.Trim();
        if (!string.IsNullOrEmpty(code))
        {
            try
            {
                var saved = CultureInfo.GetCultureInfo(code, predefinedOnly: true).TwoLetterISOLanguageName;
                if (saved is "it" or "en") return saved;
            }
            catch (CultureNotFoundException) { }
        }

        return systemLanguage.TwoLetterISOLanguageName == "it" ? "it" : "en";
    }

    public string Get(string key)
    {
        var culture = CultureInfo.GetCultureInfo(_currentLocale);
        return _rm.GetString(key, culture) ?? key;
    }

    public string GetFormat(string key, params object[] args)
    {
        var template = Get(key);
        return args.Length == 0 ? template : string.Format(FormatCulture, template, args);
    }

    public void SetLocale(string localeCode)
    {
        localeCode = ResolveLocale(localeCode, CultureInfo.CurrentUICulture);
        if (_currentLocale == localeCode) return;
        _currentLocale = localeCode;
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(CurrentLocale)));
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(FormatCulture)));
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Language)));
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(System.Windows.Data.Binding.IndexerName));
        CultureChanged?.Invoke(this, EventArgs.Empty);
    }

    public event PropertyChangedEventHandler? PropertyChanged;
    public event EventHandler? CultureChanged;
}

