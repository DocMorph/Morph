static class ElementExtensions
{
    extension(IEnumerable<DocumentElement> elements)
    {
        /// <summary>
        /// The paragraphs directly in <paramref name="elements"/>. Those nested in a table, a text box or a frame are
        /// not included.
        /// </summary>
        public IEnumerable<ParagraphElement> Paragraphs() =>
            elements.OfType<ParagraphElement>();

        public ParagraphElement FirstParagraph() =>
            elements.Paragraphs().First();

        public ParagraphElement FirstParagraph(Func<ParagraphElement, bool> predicate) =>
            elements.Paragraphs().First(predicate);

        public ParagraphElement LastParagraph() =>
            elements.Paragraphs().Last();

        /// <summary>
        /// The only paragraph directly in <paramref name="elements"/>. Throws when there is not exactly one.
        /// </summary>
        public ParagraphElement Paragraph() =>
            elements.Paragraphs().Single();

        /// <summary>
        /// The only paragraph directly in <paramref name="elements"/> that matches. Throws when there is not exactly one.
        /// </summary>
        public ParagraphElement Paragraph(Func<ParagraphElement, bool> predicate) =>
            elements.Paragraphs().Single(predicate);
    }

    extension(IEnumerable<ParagraphElement> paragraphs)
    {
        public IEnumerable<Run> Runs() =>
            paragraphs.SelectMany(_ => _.Runs);
    }

    extension(IEnumerable<Run> runs)
    {
        public string Text() =>
            string.Concat(runs.Select(_ => _.Text));
    }
}
