/// <summary>
/// One page of a <see cref="LaidOutDocument"/>: its 1-based number, the <see cref="PageSettings"/> of the
/// section it starts in, and the <see cref="PlacedItem"/>s placed on it in paint order — text lines
/// (<see cref="PlacedLine"/>) and table rows (<see cref="PlacedTableRow"/>) so far, with images, rules
/// and shapes joining as further placed-item kinds in later slices.
/// </summary>
/// <remarks>
/// A page a continuous break falls on is its starting section's page: Word draws that section's
/// header, footer and page border on it, and numbers it as that section does (<c>_probe_contband</c>,
/// <c>_probe_contcols</c>, <c>_probe_contrestart</c>). The break changes only the columns from where it
/// lands, which <see cref="ColumnRegions"/> keeps.
/// </remarks>
sealed record LaidOutPage(int Number, PageSettings Settings, IReadOnlyList<PlacedItem> Items)
{
    /// <summary>
    /// The column layouts continuous breaks switched the page to, in order down the page. Empty when the
    /// body keeps the columns of <see cref="Settings"/> to the page's foot.
    /// </summary>
    public IReadOnlyList<ColumnRegion> ColumnRegions { get; init; } = [];

    /// <summary>The settings whose columns and side margins the body stands in at <paramref name="y"/>.</summary>
    public PageSettings ColumnsAt(float y)
    {
        var settings = Settings;
        foreach (var region in ColumnRegions)
        {
            if (region.Top > y + 0.01f)
            {
                break;
            }

            settings = region.Settings;
        }

        return settings;
    }
}
