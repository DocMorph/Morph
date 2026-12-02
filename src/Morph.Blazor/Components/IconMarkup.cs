namespace Morph;

/// <summary>
/// Renders an IconifyBundle icon as inline SVG markup. IconifyBundle is referenced build-time only (see
/// Morph.Blazor.csproj): its generator embeds Icon and the used Lucide icons into this assembly, so there is
/// no IconifyBundle.Blazor component to render with. Razor only binds public components, and an embedded
/// Icon is internal, so the icons render as markup instead. The output matches what
/// <c>&lt;Iconify Value="..." aria-hidden="true" focusable="false" /&gt;</c> rendered.
/// </summary>
static class IconMarkup
{
    /// <summary>
    /// A decorative icon: hidden from assistive technology and out of the tab order, the label being on the
    /// control that draws it.
    /// </summary>
    public static MarkupString Decorative(Icon icon, string? cssClass = null)
    {
        if (!icon.HasBody)
        {
            return new("");
        }

        var width = Format(icon.Width);
        var height = Format(icon.Height);
        var cssAttribute = "";
        if (!string.IsNullOrEmpty(cssClass))
        {
            cssAttribute = $" class=\"{cssClass}\"";
        }

        return new(
            $"""<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" viewBox="0 0 {width} {height}"{cssAttribute} aria-hidden="true" focusable="false">{icon.Body}</svg>""");
    }

    // SVG numbers are always '.'-decimal and culture-independent.
    static string Format(double value) =>
        value.ToString(CultureInfo.InvariantCulture);
}
