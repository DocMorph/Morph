namespace Morph;

/// <summary>
/// Writes a source file as a PDF, for <see cref="ConversionService.ToPdf"/>. Morph.Blazor.Pdf hands one in
/// rather than this package having its own, because Morph.Pdf brings a native library (Krilla's), which
/// would relink the runtime of every app that references this package, those that never write a PDF too.
/// </summary>
delegate byte[] PdfWriter(Stream stream, InputFormat source, PdfExportOptions options, Cancel cancel);
