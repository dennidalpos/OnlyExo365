using System.Windows;
using System.Windows.Data;
using System.Windows.Markup;

namespace OnlyExo365.Shell.Localization;

[MarkupExtensionReturnType(typeof(object))]
public sealed class LocExtension : MarkupExtension
{
    public string Key { get; set; } = string.Empty;

    public override object ProvideValue(IServiceProvider serviceProvider)
    {
        var target = serviceProvider.GetService(typeof(IProvideValueTarget)) as IProvideValueTarget;
        // CLR properties such as Binding.FallbackValue require a literal.
        if (target?.TargetProperty is not DependencyProperty && target?.TargetObject is not Setter)
            return Loc.Get(Key);

        var binding = new Binding($"[{Key}]")
        {
            Source = LocalizationService.Instance,
            Mode = BindingMode.OneWay
        };
        return binding.ProvideValue(serviceProvider);
    }
}
