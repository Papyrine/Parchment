/// <summary>
/// A <c>[ParchmentModel]</c> target together with the templates it binds, out of all the project
/// carries.
///
/// Each target gets its own, so an edit to one model or one template re-runs the output of only the
/// models whose input it changed. Everything here is narrowed to what that model's output reads: a
/// file named after another model is left out, and so is every style document when the model's
/// template is a docx.
/// </summary>
sealed record ModelInput(
    LocatedTarget Located,
    string HintName,
    // Every template named after the model. One between the two is the ordinary case; none is
    // PARCH004 and more than one is PARCH020.
    EquatableArray<DocxData> Docs,
    EquatableArray<MarkdownData> Markdowns,
    // For PARCH004 only: the templates the generator did see, which is what lets its message point
    // at a near-miss. Null once a template matches, so another model's template being added or
    // removed leaves this one cached.
    string? TemplatesSeen,
    // For a lone markdown template only: the style documents named after the model, and when there
    // are none, the shared one it inherits.
    EquatableArray<DotxData> StyleCandidates,
    DotxData? SharedStyle,
    string? ProjectDirectory)
{
    /// <summary>
    /// The style document the markdown renders against. Null when there is none, and when the
    /// candidates are ambiguous.
    /// </summary>
    public DotxData? Style
    {
        get
        {
            if (StyleCandidates.Count == 1)
            {
                return StyleCandidates[0];
            }

            return SharedStyle;
        }
    }
}
