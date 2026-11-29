/// <summary>
/// Rules read off Word's own renders of corpus documents (2026-11-29): the face a right-to-left run
/// takes, the faces Word itself substitutes, and spacing a LibreOffice document adds.
/// </summary>
public class WordSubstitutionAndSpacingTests
{
    static ParsedDocument Parse(string scenario)
    {
        var path = Path.Combine(ProjectFiles.ProjectDirectory, "Inputs", "word", scenario, "input.docx");
        using var stream = File.OpenRead(path);
        return new DocumentParser().Parse(stream);
    }

    // feature_capture/01's "All features" is a w:rtl run in a package with no styles part: Word draws
    // it in Times New Roman, its complex-script default, where the document's Latin text is Aptos.
    [Test]
    public async Task A_right_to_left_run_takes_the_complex_script_face()
    {
        var run = Parse(Path.Combine("feature_capture", "01")).Elements.OfType<ParagraphElement>()
            .SelectMany(_ => _.Runs)
            .Single(_ => _.Text == "All features");

        await Assert.That(run.Properties.FontFamily).IsEqualTo("Times New Roman");
        await Assert.That(run.Properties.FontSizePoints).IsEqualTo(12);
    }

    // Word draws "Segoe UI Variable" and the misspelt "AvenirNext LT Pro Medium" in Calibri, so text
    // in them is Calibri's, at Calibri's pixels; a true stand-in (Eras Medium ITC, set in Century Gothic) is not.
    [Test]
    [Arguments("AvenirNext LT Pro Medium", true)]
    [Arguments("Segoe UI Variable", true)]
    [Arguments("Calibri", true)]
    [Arguments("Eras Medium ITC", false)]
    public async Task A_face_Word_draws_in_its_substitute_is_covered(string family, bool covered)
    {
        using var resolver = LayoutFonts.CreateResolver(ProjectFonts.Directory, null);

        await Assert.That(resolver.Covers(family)).IsEqualTo(covered);
    }

    // ole_chart_preview sets w:doNotUseHTMLParagraphAutoSpacing, and Word adds Heading 1's 12pt before
    // to the empty paragraph's 11.25pt after rather than taking the larger.
    [Test]
    public async Task Under_the_old_spacing_rule_before_and_after_add()
    {
        var heading = Parse("ole_chart_preview").Elements.OfType<ParagraphElement>()
            .First(_ => _.Properties.StyleId == "Heading1");

        await Assert.That(heading.Properties.AddsSpacingBefore).IsTrue();
        await Assert.That(ParagraphGap.Before(11.25f, "BodyText", true, heading.Properties)).IsEqualTo(12f);
    }

    // Without it the larger stands.
    [Test]
    public async Task Otherwise_before_and_after_collapse() =>
        await Assert.That(ParagraphGap.Before(11.25f, "BodyText", true, new() { SpacingBeforePoints = 12 })).IsEqualTo(0.75f).Within(1e-5f);
}
