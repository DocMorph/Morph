/// <summary>
/// Where a continuous section break switched a page to another column layout: the y its columns begin
/// at, below what the page had laid out before the break, and the section whose columns and side
/// margins the body stands in from there (<see cref="LaidOutPage.ColumnRegions"/>).
/// </summary>
readonly record struct ColumnRegion(float Top, PageSettings Settings);
