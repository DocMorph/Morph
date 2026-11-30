namespace Morph;

/// <summary>
/// An indeterminate progress bar for the read / render / convert phases. Morph's converters run to
/// completion without a per-item progress callback, so the bar always animates.
/// </summary>
public partial class ConversionProgress
{
    /// <summary>Human-readable description of the current phase, e.g. "Rendering preview…".</summary>
    [Parameter]
    public string? Label { get; set; }

    /// <summary>Optional trailing detail, e.g. "5 pages" or the uploaded file's size.</summary>
    [Parameter]
    public string? Detail { get; set; }

    string? reported;

    /// <summary>
    /// Shows a detail that changes while the phase goes on, drawing this and nothing around it: the editor's
    /// ribbon need not be drawn again for a count. It stands until what this is in is next drawn.
    /// </summary>
    internal void Report(string detail)
    {
        reported = detail;
        StateHasChanged();
    }

    /// <inheritdoc />
    protected override void OnParametersSet() =>
        reported = null;
}
