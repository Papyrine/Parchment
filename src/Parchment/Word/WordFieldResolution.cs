/// <summary>
/// Resolves a document's table of contents and page references against an
/// <see cref="IPageNumberResolver"/>, so the values are in the file before Word ever opens it.
/// </summary>
static class WordFieldResolution
{
    /// <summary>
    /// Give every table of contents its entries. Runs while the document is still being built,
    /// because entries added later would change the pagination that <see cref="Resolve"/> measures.
    /// </summary>
    public static void WriteTableOfContents(Body body, BookmarkIds bookmarks)
    {
        foreach (var field in WordFieldRegion.Scan(body).Where(_ => _.IsTableOfContents))
        {
            WordTableOfContentsBuilder.WriteEntries(body, field, bookmarks);
        }
    }

    /// <summary>
    /// Measure the finished document and write the page numbers into it.
    /// </summary>
    /// <remarks>
    /// The resolver is handed a copy rather than the document itself: it is arbitrary caller code,
    /// and a renderer that seeks or disposes the stream it was given would otherwise corrupt the
    /// output it is measuring. An array of its own for the same reason: a resolver may keep the
    /// stream, and the document's array goes to another render once this one is done.
    /// </remarks>
    public static async Task Resolve(PooledStream document, IPageNumberResolver resolver, Cancel cancel)
    {
        using var copy = new MemoryStream(document.Written.ToArray(), false);
        var pages = await resolver.Resolve(copy, cancel).ConfigureAwait(false);
        cancel.ThrowIfCancellationRequested();
        if (pages.Count == 0)
        {
            return;
        }

        document.Position = 0;
        using (var doc = WordprocessingDocument.Open(document, true))
        {
            var body = doc.MainDocumentPart?.Document?.Body;
            if (body == null)
            {
                return;
            }

            foreach (var field in WordFieldRegion.Scan(body))
            {
                Apply(field, pages);
            }

            ApplyToEntries(body, pages);

            // Saved by the dispose - see "A package is saved by its Dispose" in contributing.md.
        }

        document.Position = 0;
    }

    static void Apply(WordFieldRegion field, IReadOnlyDictionary<string, int> pages)
    {
        if (field.PageReferenceTarget is not { } target)
        {
            return;
        }

        if (pages.TryGetValue(target, out var page))
        {
            field.SetResult(page.ToString(CultureInfo.InvariantCulture));
        }
    }

    // A table-of-contents entry keeps its own page number in its last run, beside the hyperlink that
    // names which bookmark it points at. An entry the resolver could not place keeps its placeholder
    // and leaves the field marked for Word, so the reader still has a way to get a number.
    static void ApplyToEntries(Body body, IReadOnlyDictionary<string, int> pages)
    {
        foreach (var field in WordFieldRegion.Scan(body).Where(_ => _.IsTableOfContents))
        {
            var resolved = true;
            foreach (var link in EntriesOf(field))
            {
                var anchor = link.Anchor?.Value;
                var number = link.Elements<Run>().LastOrDefault()?.GetFirstChild<Text>();
                if (anchor == null || number == null)
                {
                    continue;
                }

                if (pages.TryGetValue(anchor, out var page))
                {
                    number.Text = page.ToString(CultureInfo.InvariantCulture);
                }
                else
                {
                    resolved = false;
                }
            }

            // A field with no heading in range was never built: it still shows its placeholder, in
            // a paragraph with no entry in it. That is nothing to resolve rather than nothing left
            // to, so it stays marked and Word tries again when the document is opened.
            if (resolved &&
                field.Paragraph.Elements<Hyperlink>().Any())
            {
                field.ClearDirty();
            }
        }
    }

    // The entries run from the paragraph the field starts in to the one its end marker closes. They
    // are that paragraph's siblings, and it is not always the body's child: a [TOC] in a table cell
    // has its entries built in the cell. So the walk starts at the field rather than at the body,
    // which would never come across a paragraph one level down and would report nothing to resolve.
    static IEnumerable<Hyperlink> EntriesOf(WordFieldRegion field)
    {
        for (OpenXmlElement? element = field.Paragraph; element != null; element = element.NextSibling())
        {
            if (element is not Paragraph paragraph)
            {
                continue;
            }

            foreach (var hyperlink in paragraph.Elements<Hyperlink>())
            {
                yield return hyperlink;
            }

            if (paragraph.Elements<Run>().Any(_ => _.GetFirstChild<FieldChar>()?.FieldCharType?.Value == FieldCharValues.End))
            {
                yield break;
            }
        }
    }
}
