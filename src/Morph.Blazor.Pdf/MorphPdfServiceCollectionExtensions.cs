namespace Morph;

/// <summary>Adds PDF to the formats Morph's Blazor components write.</summary>
public static class MorphPdfServiceCollectionExtensions
{
    /// <summary>
    /// Adds PDF output. Call it once at startup, beside
    /// <see cref="MorphServiceCollectionExtensions.AddMorph"/>:
    /// <code>
    /// builder.Services.AddMorph();
    /// builder.Services.AddMorphPdf();
    /// </code>
    /// <see cref="ConversionService.WritableFormats"/> then has PDF in it, which is what
    /// <see cref="MorphConverter"/>'s picker and <see cref="MorphEditor"/>'s File menu offer, and
    /// <see cref="ConversionService.ToPdf"/> writes one. It holds for the whole process, as
    /// <see cref="ConversionService"/> does: what can be written is what is linked into the app.
    /// </summary>
    public static IServiceCollection AddMorphPdf(this IServiceCollection services)
    {
        ConversionService.WritePdfWith(Write);
        return services;
    }

    static byte[] Write(Stream stream, InputFormat source, PdfExportOptions options, Cancel cancel) =>
        source switch
        {
            InputFormat.Docx => PdfDocumentConverter.ConvertToPdf(stream, options, cancel),
            InputFormat.Xlsx => PdfExcelConverter.ConvertToPdf(stream, options, cancel),
            InputFormat.Pptx => PdfPowerPointConverter.ConvertToPdf(stream, options, cancel),
            _ => throw ConversionService.UnknownSource(source),
        };
}
