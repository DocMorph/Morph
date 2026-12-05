/// <summary>
/// Options for the plain-text exporter (<see cref="TextExporter"/>): the shared ones alone. The fonts
/// count even though nothing is drawn, since a chart's labels are its layout's, which measures them.
/// </summary>
sealed record TextExportOptions : ExportOptions;
