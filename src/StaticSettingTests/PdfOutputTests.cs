using Microsoft.Extensions.DependencyInjection;
using Morph;

/// <summary>
/// Guards that Morph.Blazor writes PDF only in an app that adds Morph.Blazor.Pdf. Lives in the
/// single-threaded StaticSettingTests project because <c>AddMorphPdf</c> holds for the whole process. One
/// test, before and then after the call, so that no other can run between the two.
/// </summary>
public class PdfOutputTests
{
    [Test]
    public async Task Pdf_IsWritable_OnceAdded()
    {
        await Assert.That(Writable()).IsEqualTo("Png, Html, Markdown, Text");
        // Described all the same: what an app shows when it asks for a PDF it cannot write.
        await Assert.That(ConversionService.Find(OutputFormat.Pdf)!.DisplayName).IsEqualTo("PDF");
        await Assert.That(() => ConversionService.ToPdf([], InputFormat.Docx, ""))
            .Throws<InvalidOperationException>()
            .WithMessageContaining("Morph.Blazor.Pdf");
        await Assert.That(() => ConversionService.BuildDownload([], InputFormat.Docx, OutputFormat.Pdf, new(), ""))
            .Throws<InvalidOperationException>()
            .WithMessageContaining("AddMorphPdf()");

        new ServiceCollection().AddMorphPdf();

        // In the place it has always had, second.
        await Assert.That(Writable()).IsEqualTo("Png, Pdf, Html, Markdown, Text");
    }

    static string Writable() =>
        string.Join(", ", ConversionService.WritableFormats.Select(_ => _.Format));
}
