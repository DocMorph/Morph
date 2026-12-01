namespace Morph;

/// <summary>The output formats the browser components produce, from any <see cref="InputFormat"/>.</summary>
public enum OutputFormat
{
    /// <summary>Rendered page images (one PNG per page; multi-page downloads as a zip).</summary>
    Png,

    /// <summary>Plain-text rendition, extracted from the HTML export.</summary>
    Text,

    /// <summary>Self-contained HTML document (styles inline, images embedded as data URIs).</summary>
    Html,

    /// <summary>Markdown.</summary>
    Markdown,

    /// <summary>Vector-text PDF, in an app that adds it with the Morph.Blazor.Pdf package (<c>AddMorphPdf()</c>).</summary>
    Pdf,
}
