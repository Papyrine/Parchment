# <img src="/src/icon.png" height="30px"> Parchment

[![Build status](https://github.com/Papyrine/Parchment/actions/workflows/build.yml/badge.svg)](https://github.com/Papyrine/Parchment/actions/workflows/build.yml)
[![NuGet Status](https://img.shields.io/nuget/v/Parchment.svg?label=Parchment)](https://www.nuget.org/packages/Parchment/)

Parchment is a Word (.docx) document generation library with two complementary rendering modes. It combines a .NET data model with either a docx template (token replacement, loops, conditionals) or a markdown template (full content rendering), both driven by [liquid](https://shopify.github.io/liquid/) via [Fluid](https://github.com/sebastienros/fluid). Markdown is parsed with [Markdig](https://github.com/xoofx/markdig); HTML chunks are converted via [OfficeOpenXml.Html](https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/Html.md).

**See [Milestones](../../milestones?state=closed) for release notes.**


## Open Source Maintenance Fee

This project participates in the [Open Source Maintenance Fee](https://opensourcemaintenancefee.org). The source code is freely available under the terms of the [license](license.txt). To support sustainable maintenance, use of the project's official binary releases in revenue-generating activities and all government agencies requires adherence to the [Open Source Maintenance Fee EULA](OsmfEula.txt). The fee is paid by [sponsoring Papyrine](https://github.com/sponsors/Papyrine).

This project uses [SponsorCheck](https://github.com/SimonCropp/SponsorCheck) to surface a build-time reminder in consuming projects that are not yet sponsoring.


## NuGet package

[Parchment](https://www.nuget.org/packages/Parchment/)


## Two modes

Parchment supports two complementary template formats:

1. **Docx template** — start from a hand-crafted Word document with `{{ field }}` substitution tokens and `{% for %}` / `{% if %}` block tags. Output preserves every detail of the source document.
2. **Markdown template** — start from a `.md` file with full liquid support. Markdown is parsed by Markdig and rendered into a target docx. Optionally provide a style-source `.dotx` whose styles, headers, footers, and section properties are inherited.


## One template per model

A template belongs to its model type and is rendered by it. On the recommended [source generator](#source-generator-recommended) path there is nothing to register at all: `[ParchmentModel]` on the model finds the template (and any `.dotx` style document) [by convention](#how-a-template-is-found), embeds it into the generated source, and a module initializer registers it when the assembly loads — so rendering is the whole API:

```cs
[ParchmentModel]
public partial class Invoice
{
    // ...
}

var store = new TemplateStore();
await store.Render(invoice, stream);
```

Registering by hand exists for templates the generator cannot see — content produced at runtime, per-tenant templates, and the like. The model still goes through the generator: mark it `[ParchmentBindable]` and its accessors are pre-compiled with no template bound, ready for whatever template arrives at runtime:

```cs
[ParchmentBindable]
public partial class Invoice
{
    // ...
}

store.RegisterMarkdownTemplate<Invoice>(markdown);
```

Either way the model type is the whole address — there is no name to repeat at registration and at every render, so there is no string for the compiler to fail to check. A model has exactly one template; re-registering the same model replaces it. Where two documents genuinely share data, give each its own model type — a thin wrapper class holding the shared data is enough, and it gives the template a type to be found by.


## Docx template


### Input docx content

<!-- snippet: SubstitutionInput -->
<a id='snippet-SubstitutionInput'></a>
```cs
Invoice {{ Number }}

Customer: {{ Customer.Name }}

Total: {{ Total }} {{ Currency }}
```
<sup><a href='/src/Parchment.Tests/UsageTests.cs#L8-L14' title='Snippet source file'>snippet source</a> | <a href='#snippet-SubstitutionInput' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### Word form fields

A template authored as a Word *form* holds its placeholders as legacy `FORMTEXT` fields rather than
tokens. Registration rewrites each one into a `{{ FieldName }}` token, so such a template binds with no
change to the document: name the form field after the model member and it substitutes like any other
token. The run properties of the field result are kept, so the substituted text is formatted as the
field displayed. A field inside a hyperlink, a tracked insertion or a content control is rewritten the
same way, and a field nested in the result of a form field is replaced along with it.

These are left untouched, because none can be a substitution site:

 * Checkbox and dropdown fields, whose values Word manages itself.
 * A field whose name could not be a member reference — `Due date` rather than `DueDate`.
 * A field that begins in one paragraph and ends in a later one.
 * A field inside a tracked deletion.


### Render

<!-- snippet: Substitution -->
<a id='snippet-Substitution'></a>
```cs
var store = new TemplateStore();
store.RegisterDocxTemplate<Invoice>(template);

using var stream = new MemoryStream();
await store.Render(SampleData.Invoice(), stream);
```
<sup><a href='/src/Parchment.Tests/UsageTests.cs#L17-L25' title='Snippet source file'>snippet source</a> | <a href='#snippet-Substitution' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


### Token naming

Tokens match model members case-insensitively, in both flows and at every depth of a path (`{{ customer.name }}` reads `Customer.Name`), but Parchment uses PascalCase by convention (`{{ Customer.Name }}`), not snake_case. There is no snake-case translation layer — stick with the property name as declared on the model.

Tokens in `MainDocumentPart`, every `HeaderPart` / `FooterPart`, `FootnotesPart`, and `EndnotesPart` are all scanned and substituted, so page headers, footers, and footnotes can use `{{ ... }}` and `{% ... %}` exactly like body paragraphs.


### Loops

A `{% for %}` paragraph and its matching `{% endfor %}` repeat the intervening content once per item.

```
{% for line in Lines %}
- {{ line.Description }}: {{ line.Quantity }} x {{ line.UnitPrice }}
{% endfor %}
```

The liquid loop modifiers `limit:`, `offset:` and `reversed` apply as they do in a markdown template: the offset is skipped first, the limit is taken from what remains, and `reversed` flips that window. Both numbers can be model members (`{% for line in Lines limit: PageSize %}`). As in liquid, a negative limit selects nothing, a negative offset counts places before the first item that the limit spends first, and a value beyond an `int` is taken as the nearest one. `reversed` is written straight after the loop source, as liquid requires: `{% for line in Lines reversed limit: 5 %}`. Written after `limit:` or `offset:`, it fails registration with the tag spelled the way liquid reads it. `offset: continue` is rejected at registration, since it depends on liquid's own loop state.

The body isn't restricted to paragraphs. Anything between the open and close paragraphs at the same nesting level — additional paragraphs, `<w:tbl>` tables, images, section breaks — is captured and cloned per iteration. This makes per-group "heading + table" layouts straightforward: place a styled heading paragraph and a hand-crafted Word table between `{% for %}` and `{% endfor %}`, and reference the loop variable inside the table cells.

```
{% for dept in Departments %}
[heading paragraph: {{ dept.Name }}]
[Word table with cells {{ dept.X }}, {{ dept.Y }}, ...]
{% endfor %}
```

A footnote or endnote whose reference sits in the repeated content is repeated with it: every iteration gets a note of its own, numbered in reading order. The note's text binds against the model like any other footnote, so it cannot use the loop variable. A reference removed by an empty loop or an unchosen `{% if %}` branch takes its note with it.

Each copy of a table is a table of its own. Word joins two tables that have nothing between them, so an empty paragraph is written between one copy and the next when the loop body starts and ends with a table. The same applies to any two tables of the template left with nothing between them once the tag paragraphs of a loop or a conditional are removed. For one table with a row per item, bind the collection as an [Excelsior table](#excelsior-tables) instead of looping over a one-row table.

The open and close tags must be siblings (same parent element). A `{% for %}` paragraph in the body and an `{% endfor %}` paragraph inside a table cell do not pair up, and neither do tags in two different cells or rows of one table: registration fails with a `ParchmentRegistrationException` naming both tags, and the source generator reports [`PARCH028`](#parch028--block-tags-in-different-containers). The same holds for every tag of a conditional — `{% if %}`, each `{% elsif %}` / `{% else %}`, and `{% endif %}`.

A tag paragraph is removed from the output, and only the tag goes with it. A page break, a picture, a text box or a footnote or endnote reference sharing the paragraph stays where the tag was. A tag paragraph is not part of the block it delimits, so what it holds is kept once: it is not repeated per iteration and does not depend on which branch is chosen. Content meant to repeat or to be conditional belongs in a paragraph of its own between the tags. A section break is kept as well. Word stores one on the last paragraph of its section, which is the `{% endfor %}` or `{% endif %}` paragraph when the section ends with a block, and it moves to the paragraph before it in the output. Where a table comes before it instead, or a paragraph that already ends another section, the break stays on an empty paragraph. A bookmark, a comment or a field on a tag paragraph is removed with it.

### Conditionals

```
{% if Customer.IsPreferred %}
Preferred customer: {{ Customer.Name }}
{% else %}
Regular customer: {{ Customer.Name }}
{% endif %}
```


### Nested loops and conditionals

Loops and conditionals can be nested to arbitrary depth. The outer loop variable stays in scope for inner constructs.

```
{% for group in Groups %}
{{ group.Name }}
{% for item in group.Items %}
- {{ item }}
{% endfor %}
{% endfor %}
```


### Token override hatches

A model property can return any of the following. Type it as the one it returns — `HtmlToken`, `MarkdownToken`, `OpenXmlToken`, `MutateToken` — when that never changes. Type it as their base `TokenValue` only when it does change from one render to the next, which is the one thing the base buys: an implicit conversion from `string`, so the same member can be plain text one time and markup the next.

- A plain `string` (or any value Fluid stringifies) — plain text substitution. This is the default when the property is typed as `string` directly; assigning a string to a `TokenValue` property goes through the same path via the implicit conversion.
- `new MarkdownToken(string)` — the value is rendered as markdown via Markdig and spliced into the host paragraph.
- `new HtmlToken(string)` — the value is converted from HTML (via [OfficeOpenXml.Html](https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/Html.md)) and spliced into the host paragraph.
- `new OpenXmlToken(Func<IOpenXmlContext, IEnumerable<OpenXmlElement>>)` — the callback emits raw OpenXML elements. Useful for rich tables, generated charts, custom-styled lists.
- `new MutateToken(Action<Paragraph, IOpenXmlContext>)` — the callback receives the host paragraph and mutates it in place. The token text is cleared before the callback runs. Useful for adding runs with custom formatting, injecting bookmarks, or tweaking paragraph properties while preserving the original paragraph.

These hatches substitute structurally, replacing or mutating the host paragraph, which is something only the docx flow has. A [markdown template](#markdown-template) renders liquid to markdown source first and parses that source afterwards, so there is no host paragraph at substitution time. There they behave as follows. Plain text is [escaped](#bound-values-are-escaped) like any other bound value. `MarkdownToken` contributes its source, which is what the parser is about to read anyway. `HtmlToken` is held aside and converted once the markdown has been parsed — html written into markdown source would be classified by Markdig rather than converted, which is not the same answer — so it carries the [`| html` rule](#html-filter) that the token be alone in its block. `OpenXmlToken` has no source form at all, so it takes the same route `HtmlToken` does: it is held aside and its delegate runs once the markdown has been parsed, against the paragraph the marker produced — so it carries the same rule that the token be alone in its block. `MutateToken` is the one with no answer here, and throws `ParchmentRenderException`: it mutates the paragraph a docx template already had, and the only paragraph a markdown template can offer is one Markdig built after the fact. Reach for `RegisterDocxTemplate` when a token needs to mutate its host.

A token is rendered whole and nothing can be read off it. `{{ Body.Source }}` on an `HtmlToken` member, or any other member of a token type, including one a derived token type adds, is rejected at registration and reported as [PARCH001](#parch001--unknown-model-member) by the source generator. To print the source text as well, expose it as a `string` member of the model.

#### List filters

`bullet_list` and `numbered_list` render an `IEnumerable<string>` property as a real Word list (`<w:numPr>` with a proper numbering definition), not as literal text. The token must sit alone in its paragraph — the host paragraph is replaced with one `<w:p>` per item.

Both filters also work in a [markdown template](#markdown-template), where they emit markdown list source that the renderer then parses — the result is the same Word list. So is `| markdown`, which passes its source straight through to the markdown parser.

There the filter's own markers are syntax but the items are not, so each item is [escaped](#bound-values-are-escaped) while the markers are left alone:

<!-- snippet: ListFilterComparison -->
<a id='snippet-ListFilterComparison'></a>
```handlebars
{{ Items | bullet_list }}

{{ Items | numbered_list }}
```
<sup><a href='/src/Parchment.Tests/Markdown/EscapingTests.cs#L161-L165' title='Snippet source file'>snippet source</a> | <a href='#snippet-ListFilterComparison' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

With `Items = ["Totals | and dates", "1. Not a nested list", "**Not bold**"]` — real bullets and real numbering, and an item reading `1.` is an item rather than a list inside a list:

![List filters](/src/Parchment.Tests/Markdown/EscapingTests.DocumentedListFilters.verified.png)

Content:

<!-- snippet: BulletListFilterContent -->
<a id='snippet-BulletListFilterContent'></a>
```cs
using var template = DocxTemplateBuilder.Build(
    """
    Tags:

    {{ Tags | bullet_list }}
    """);
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L268-L277' title='Snippet source file'>snippet source</a> | <a href='#snippet-BulletListFilterContent' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Render:

<!-- snippet: BulletListFilterRender -->
<a id='snippet-BulletListFilterRender'></a>
```cs
var store = new TemplateStore();
store.RegisterDocxTemplate<Invoice>(template);
using var stream = new MemoryStream();
await store.Render(SampleData.Invoice(), stream);
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L279-L286' title='Snippet source file'>snippet source</a> | <a href='#snippet-BulletListFilterRender' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`numbered_list` is identical in shape — swap the filter name to produce a decimal-numbered list instead of bullets.


#### `escape_xml` filter

Escapes `<`, `>`, `&`, `"`, and `'` in a string value. Useful when a token's value is spliced into a context where raw markup would be interpreted — e.g. feeding a user-supplied string into a `MarkdownToken` source that contains HTML blocks:

```
{{ UserSuppliedComment | escape_xml }}
```

In a markdown template this is rarely the right tool: a bare `{{ }}` is [already escaped](#bound-values-are-escaped) against markdown, which covers `<`, `>` and `&` as well. `escape_xml` earns its place only when the template is assembling markup by hand and the value has to be safe inside *that* — the filter opts out of markdown escaping, so its entities survive as entities rather than printing.

There a line break in the value is written as `<br />`, the same [line break](#line-breaks) any other bound value gets. Left in the source as a newline it would be whitespace to the markup, and a blank line would end the HTML block the value sits in — the rest of a hand-written table then spills out of it as markdown. The break is an element, so this covers a value in element content and not one inside an attribute.


#### Markdown property

Return a `MarkdownToken` from a model property to inject rendered markdown at the substitution site:

Model:

<!-- snippet: MarkdownPropertyModel -->
<a id='snippet-MarkdownPropertyModel'></a>
```cs
[ParchmentBindable]
public partial class NoteModel
{
    public required string Title;
    public required MarkdownToken Body;
}
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L10-L19' title='Snippet source file'>snippet source</a> | <a href='#snippet-MarkdownPropertyModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Content:

<!-- snippet: MarkdownPropertyContent -->
<a id='snippet-MarkdownPropertyContent'></a>
```cs
# {{ Title }}

{{ Body }}
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L27-L31' title='Snippet source file'>snippet source</a> | <a href='#snippet-MarkdownPropertyContent' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Render:

<!-- snippet: MarkdownPropertyRender -->
<a id='snippet-MarkdownPropertyRender'></a>
```cs
var store = new TemplateStore();
store.RegisterDocxTemplate<NoteModel>(template);
await store.Render(
    new NoteModel
    {
        Title = "Weekly summary",
        Body = new(
            """
            ## Highlights

            - Shipped the **new feature**
            - Closed _several_ bugs
            - Ran a code review

            > Stay the course
            """)
    },
    stream);
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L34-L55' title='Snippet source file'>snippet source</a> | <a href='#snippet-MarkdownPropertyRender' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The same type does the same job in a markdown template, where it is also what exempts the value from [escaping](#bound-values-are-escaped) — a plain `string` on the same model stays text:

<!-- snippet: TokenValueComparison -->
<a id='snippet-TokenValueComparison'></a>
```handlebars
{{ Details }}

{{ Token }}
```
<sup><a href='/src/Parchment.Tests/Markdown/EscapingTests.cs#L141-L145' title='Snippet source file'>snippet source</a> | <a href='#snippet-TokenValueComparison' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

With `Details` a `string` and `Token` a `TokenValue` returning a `MarkdownToken`, both holding `**…**`:

![TokenValue in a markdown template](/src/Parchment.Tests/Markdown/EscapingTests.DocumentedTokenValue.verified.png)

**Which type to declare** is covered under [Token override hatches](#token-override-hatches): the concrete type when the format is fixed, `TokenValue` when it varies per render.

When the format is fixed, an [`[Html]` / `[Markdown]` annotation](#html-and-markdown-properties) usually beats both. It says the same thing and leaves the property a plain `string`, so the model stays a DTO that deserializes, binds from a database, and can be handed to code that has never heard of Parchment.


#### Markdown filter

Alternatively, use the `| markdown` filter on a plain `string` property:

Model:

<!-- snippet: MarkdownFilterModel -->
<a id='snippet-MarkdownFilterModel'></a>
```cs
[ParchmentBindable]
public partial class ArticleModel
{
    public required string Heading;
    public required string Content;
}
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L61-L70' title='Snippet source file'>snippet source</a> | <a href='#snippet-MarkdownFilterModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Content:

<!-- snippet: MarkdownFilterContent -->
<a id='snippet-MarkdownFilterContent'></a>
```cs
# {{ Heading }}

{{ Content | markdown }}
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L78-L82' title='Snippet source file'>snippet source</a> | <a href='#snippet-MarkdownFilterContent' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Render:

<!-- snippet: MarkdownFilterRender -->
<a id='snippet-MarkdownFilterRender'></a>
```cs
var store = new TemplateStore();
store.RegisterDocxTemplate<ArticleModel>(template);
await store.Render(
    new ArticleModel
    {
        Heading = "Release notes",
        Content =
            """
            ### Bug fixes

            - Fixed crash on **empty input**
            - Resolved _timeout_ in batch mode
            """
    },
    stream);
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L85-L103' title='Snippet source file'>snippet source</a> | <a href='#snippet-MarkdownFilterRender' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Both approaches produce the same structural replacement — the host paragraph is swapped with the rendered markdown elements when the token is the entire paragraph. If the token shares its paragraph with other text or with sibling tokens, the runtime falls back to inline splicing (single produced paragraph → its runs are extracted and merged into the host) or paragraph splitting (multiple produced blocks → host is split at the token offset and the produced blocks slot between the two halves). See [Inline-aware structural replacement](#inline-aware-structural-replacement) for the full rules.

**Filter order**: `markdown`, `html`, `bullet_list` and `numbered_list` turn the value into Word content, so each has to be the last filter of its token. Filters that work on the text go before it — `{{ Content | upcase | markdown }}` — and one placed after it fails registration ([`PARCH037`](#parch037--filter-after-a-format-filter), which also covers how a markdown template differs).

**Markdown templates**: the filter is needed here too. A markdown template's substitutions are escaped — see [Bound values are escaped](#bound-values-are-escaped) — so a plain `string` property containing markdown syntax prints that syntax instead of applying it. `| markdown` is what says the value is source, and a `[Markdown]` annotation or a `MarkdownToken` says the same thing at the model:

Model:

<!-- snippet: MarkdownTemplatePropertyModel -->
<a id='snippet-MarkdownTemplatePropertyModel'></a>
```cs
[ParchmentBindable]
public partial class BriefModel
{
    public required string Title;
    public required string Details;
}
```
<sup><a href='/src/Parchment.Tests/Markdown/MarkdownFlowTests.cs#L115-L124' title='Snippet source file'>snippet source</a> | <a href='#snippet-MarkdownTemplatePropertyModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Content:

<!-- snippet: MarkdownTemplatePropertyContent -->
<a id='snippet-MarkdownTemplatePropertyContent'></a>
```handlebars
# {{ Title }}

{{ Details | markdown }}
```
<sup><a href='/src/Parchment.Tests/Markdown/MarkdownFlowTests.cs#L132-L136' title='Snippet source file'>snippet source</a> | <a href='#snippet-MarkdownTemplatePropertyContent' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Render:

<!-- snippet: MarkdownTemplatePropertyUsage -->
<a id='snippet-MarkdownTemplatePropertyUsage'></a>
```cs
var store = new TemplateStore();
store.RegisterMarkdownTemplate<BriefModel>(
    markdown,
    styleSource);

await store.Render(
    new BriefModel
    {
        Title = "Sprint recap",
        Details =
            """
            ## Done

            - Landed the **search** feature
            - Fixed _three_ regressions

            > Ship it.
            """
    },
    targetStream);
```
<sup><a href='/src/Parchment.Tests/Markdown/MarkdownFlowTests.cs#L141-L164' title='Snippet source file'>snippet source</a> | <a href='#snippet-MarkdownTemplatePropertyUsage' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

What the filter changes, with the same value bound twice:

<!-- snippet: MarkdownFilterComparison -->
<a id='snippet-MarkdownFilterComparison'></a>
```handlebars
{{ Details }}

{{ Details | markdown }}
```
<sup><a href='/src/Parchment.Tests/Markdown/EscapingTests.cs#L84-L88' title='Snippet source file'>snippet source</a> | <a href='#snippet-MarkdownFilterComparison' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

With `Details = "**Bold** and _italic_"`:

![Markdown filter](/src/Parchment.Tests/Markdown/EscapingTests.DocumentedMarkdownFilter.verified.png)


#### Html filter

`| html` is the counterpart to `| markdown` — it says a plain `string` property holds HTML source.

Both flows convert the value with the HTML converter, so what comes out is decided by HTML rules. In a docx template it becomes an `HtmlToken` at the substitution site. In a markdown template it cannot be written into the source and left there — source is classified by Markdig, and that is not the same thing: `<span>a *b* c</span>` written into markdown prints the span as literal text and turns `*b*` italic, which is markdown's answer rather than HTML's. So the value is held aside and converted once the markdown has been parsed.

That makes `| html` different from `| raw`, which only turns encoding off and leaves the classifying to Markdig. Use `| raw` when that is what is wanted; use `| html` to say the value is HTML and have it treated as such. An `[Html]` annotation rewrites the token to this filter, so it converts the same way.

**A converted value replaces the block it sits in**, because HTML converts to whole blocks — paragraphs, lists, tables. So in a markdown template the token has to be alone in its block; sharing a paragraph with other text fails the render rather than discarding that text. An `[Html]` member and an [`HtmlToken`](#html-property) convert by the same route, so the rule covers them too. The docx flow has no such restriction — it splices or splits the host paragraph instead, per [Inline-aware structural replacement](#inline-aware-structural-replacement).


The same value bound twice, plain and filtered:

<!-- snippet: HtmlFilterComparison -->
<a id='snippet-HtmlFilterComparison'></a>
```handlebars
{{ Details }}

{{ Details | html }}
```
<sup><a href='/src/Parchment.Tests/Markdown/EscapingTests.cs#L103-L107' title='Snippet source file'>snippet source</a> | <a href='#snippet-HtmlFilterComparison' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

With `Details = "<b>Bold</b> and <i>italic</i>"`:

![Html filter](/src/Parchment.Tests/Markdown/EscapingTests.DocumentedHtmlFilter.verified.png)


#### `raw` filter

Liquid's own filter. It turns encoding off rather than naming a format, so the value is written into the markdown as-is and Markdig decides what it is. Useful when a value is known-good markdown, or a mix — and the honest choice when the format genuinely varies:

<!-- snippet: RawFilterComparison -->
<a id='snippet-RawFilterComparison'></a>
```handlebars
{{ Details }}

{{ Details | raw }}
```
<sup><a href='/src/Parchment.Tests/Markdown/EscapingTests.cs#L122-L126' title='Snippet source file'>snippet source</a> | <a href='#snippet-RawFilterComparison' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

With `Details = "**Bold** and <i>italic</i>"` — the second line renders both, because markdown source and inline html both reach the renderer:

![Raw filter](/src/Parchment.Tests/Markdown/EscapingTests.DocumentedRawFilter.verified.png)

Markdig handles a handful of inline tags itself, which is why `<i>` works above. That is not HTML conversion, though — anything outside that handful is classified by markdown rules or printed literally. When the value is HTML, `| html` is the filter that converts it.

`raw` has no effect in a docx template: nothing is encoded there, and a value only becomes markup by being an `HtmlToken` or `MarkdownToken`.


#### Html property

Return an `HtmlToken` from a model property to convert HTML source to Word elements at the substitution site. Use it when the value arrives as HTML — typically from a CMS, a WYSIWYG editor, or any system that already speaks HTML:

Model:

<!-- snippet: HtmlPropertyModel -->
<a id='snippet-HtmlPropertyModel'></a>
```cs
[ParchmentBindable]
public partial class PostModel
{
    public required string Title;
    public required HtmlToken Body;
}
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L160-L169' title='Snippet source file'>snippet source</a> | <a href='#snippet-HtmlPropertyModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Content:

<!-- snippet: HtmlPropertyContent -->
<a id='snippet-HtmlPropertyContent'></a>
```cs
# {{ Title }}

{{ Body }}
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L177-L181' title='Snippet source file'>snippet source</a> | <a href='#snippet-HtmlPropertyContent' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Render:

<!-- snippet: HtmlPropertyRender -->
<a id='snippet-HtmlPropertyRender'></a>
```cs
var store = new TemplateStore();
store.RegisterDocxTemplate<PostModel>(template);
await store.Render(
    new PostModel
    {
        Title = "Welcome",
        Body = new(
            """
            <p>Welcome to the <b>weekly digest</b>.</p>
            <ul>
              <li>Search performance is up</li>
              <li>Two regressions closed</li>
            </ul>
            """)
    },
    stream);
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L184-L203' title='Snippet source file'>snippet source</a> | <a href='#snippet-HtmlPropertyRender' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


#### OpenXml property

When the output can't be expressed as markdown or HTML — generated tables, charts, custom-styled callouts — use `new OpenXmlToken(...)` to emit raw OpenXML directly. The callback receives an `IOpenXmlContext` exposing numbering, image parts, and style lookups:

Model:

<!-- snippet: OpenXmlPropertyModel -->
<a id='snippet-OpenXmlPropertyModel'></a>
```cs
[ParchmentBindable]
public partial class ReportModel
{
    public required string Title;
    public required OpenXmlToken Callout;
}
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L209-L218' title='Snippet source file'>snippet source</a> | <a href='#snippet-OpenXmlPropertyModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Content:

<!-- snippet: OpenXmlPropertyContent -->
<a id='snippet-OpenXmlPropertyContent'></a>
```cs
# {{ Title }}

{{ Callout }}
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L226-L230' title='Snippet source file'>snippet source</a> | <a href='#snippet-OpenXmlPropertyContent' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Render:

<!-- snippet: OpenXmlPropertyRender -->
<a id='snippet-OpenXmlPropertyRender'></a>
```cs
var store = new TemplateStore();
store.RegisterDocxTemplate<ReportModel>(template);
await store.Render(
    new ReportModel
    {
        Title = "Status",
        Callout = new(_ =>
        [
            new Paragraph(
                new Run(
                    new RunProperties(
                        new Bold(),
                        new Color
                        {
                            Val = "C00000"
                        }),
                    new Text("Critical: review required")
                    {
                        Space = SpaceProcessingModeValues.Preserve
                    }))
        ])
    },
    stream);
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L233-L259' title='Snippet source file'>snippet source</a> | <a href='#snippet-OpenXmlPropertyRender' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


#### Mutate paragraph

Use `new MutateToken(...)` to receive the host paragraph and modify it in place. The token text is cleared before the callback runs, so the original paragraph structure (properties, styles) is preserved. Any other tokens in the paragraph are substituted first, so the callback sees their values and is free to change anything in the paragraph:

Model:

<!-- snippet: MutateModel -->
<a id='snippet-MutateModel'></a>
```cs
[ParchmentBindable]
public partial class StyledModel
{
    public required string Label;
    public required MutateToken Highlight;
}
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L109-L118' title='Snippet source file'>snippet source</a> | <a href='#snippet-MutateModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Content:

<!-- snippet: MutateContent -->
<a id='snippet-MutateContent'></a>
```cs
{{ Label }}

{{ Highlight }}
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L126-L130' title='Snippet source file'>snippet source</a> | <a href='#snippet-MutateContent' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Render:

<!-- snippet: MutateRender -->
<a id='snippet-MutateRender'></a>
```cs
var store = new TemplateStore();
store.RegisterDocxTemplate<StyledModel>(template);
await store.Render(
    new StyledModel
    {
        Label = "Before",
        Highlight = new((paragraph, _) =>
        {
            paragraph.Append(
                new Run(
                    new RunProperties(
                        new Bold()),
                    new Text("Custom content")
                    {
                        Space = SpaceProcessingModeValues.Preserve
                    }));
        })
    }, stream);
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L133-L154' title='Snippet source file'>snippet source</a> | <a href='#snippet-MutateRender' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

A bookmark the callback opens and closes inside the paragraph is renumbered once the callback returns, so that its `w:id` is unique in the document: the id the callback writes only has to match between its own `w:bookmarkStart` and `w:bookmarkEnd`. The name is left as written.


### Excelsior tables

Mark any collection property on the model with `[ExcelsiorTable]` and the matching `{{ ... }}` substitution is rendered as a fully-formatted Word table by [Excelsior](https://github.com/Papyrine/Excelsior) at render time. Headings, column ordering, formatting, null display, and custom render callbacks all come from Excelsior's `[Column]` attribute on the element type — the same configuration surface used for spreadsheets.

Both flows render the table. A docx template swaps the token's host paragraph for it; a markdown template has no host paragraph at substitution time, so the token is replaced with a marker before the source is parsed and the marker's paragraph becomes the table once the markdown is OpenXML. The rules below apply either way — read "paragraph" as "line" in a markdown template.

Mark the collection on the model:

<!-- snippet: ExcelsiorTableModel -->
<a id='snippet-ExcelsiorTableModel'></a>
```cs
[ParchmentBindable]
public partial class Quote
{
    public required string Reference;

    [ExcelsiorTable]
    public required IReadOnlyList<QuoteLine> Lines;
}

public class QuoteLine
{
    [Column(Heading = "Item", Order = 1)]
    public required string Description;

    [Column(Heading = "Qty", Order = 2)]
    public required int Quantity;

    [Column(Order = 3, Format = "C0")]
    public required decimal UnitPrice;
}
```
<sup><a href='/src/Parchment.Tests/Docx/ExcelsiorTableTests.cs#L7-L30' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelsiorTableModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Drop a `{{ Lines }}` substitution into the template on its own line. The template:

![Template before render](/src/Parchment.Tests/Scenarios/excelsior-table/input.png)

Register and render normally:

<!-- snippet: ExcelsiorTableUsage -->
<a id='snippet-ExcelsiorTableUsage'></a>
```cs
var templatePath = Path.Combine(ScenarioPath("excelsior-table"), "input.docx");

var store = new TemplateStore();
store.RegisterDocxTemplate<Quote>(templatePath);

var model = new Quote
{
    Reference = "Q-2026-0042",
    Lines =
    [
        new()
        {
            Description = "Strategy workshop",
            Quantity = 2,
            UnitPrice = 4500m
        },
        new()
        {
            Description = "Implementation support",
            Quantity = 8,
            UnitPrice = 1750m
        },
        new()
        {
            Description = "Documentation review",
            Quantity = 1,
            UnitPrice = 950m
        }
    ]
};

using var stream = new MemoryStream();
await store.Render(model, stream);
```
<sup><a href='/src/Parchment.Tests/Docx/ExcelsiorTableTests.cs#L539-L575' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelsiorTableUsage' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The rendered output:

![Rendered output](/src/Parchment.Tests/Scenarios/excelsior-table/output.verified.png)

Rules:

- The substitution must sit alone in its own block — the table replaces the block, so surrounding text would be discarded. That is its own paragraph in a docx template and its own line in a markdown one. The runtime throws at registration (`ParchmentRegistrationException`) and the source generator emits `PARCH007` if this is violated.
- The substitution must be a plain member-access expression — filters (`{{ Lines | reverse }}`) and arithmetic are rejected because the Excelsior path walks the model object directly and bypasses Fluid evaluation. Diagnostic `PARCH008` covers this at compile time.
- Nested paths like `{{ Customer.Lines }}` work — the registration walks the model type recursively at build time, so `[ExcelsiorTable]` can sit on any reachable collection property.
- Currency and date formatting in the rendered table honor `Excelsior.ValueRenderer.Culture` (defaults to `CultureInfo.CurrentCulture`). Set it once in a module initializer to override the default locale.
- Loop-scoped tokens are **not** rendered as tables — the map is keyed on dotted paths from the root model, so `{{ dept.Lines }}` inside `{% for dept in Departments %}` falls through to plain Fluid output. For a per-group table inside a loop (or any table needing styling beyond the options below), build it directly with `OpenXmlToken` + Excelsior's `WordTableBuilder` — see [Loop-scoped or fully-custom tables](#loop-scoped-or-fully-custom-tables) below.

#### Links to somewhere in the document

Excelsior's `Link` type renders a clickable cell. A `#name` target is treated as addressing this document rather than the web, matching what `[text](#name)` means in a markdown template:

- **`new Link("#alpha", "Alpha")`** — a hyperlink anchored to the `alpha` bookmark. Excelsior registers every link as an external relationship, which is right for `https://` and wrong for a fragment, so the relationship is dropped and the anchor set in its place.
- **`new Link("#alpha", "")`** — no text to click, so the cell becomes a `PAGEREF` field instead: the page the bookmark is on. With a [page number resolver](#resolving-page-numbers) configured the number is written in before the file is saved, exactly as it is for an empty markdown link.

That makes a contents table expressible as a model — one column of anchored titles, one of page numbers — instead of as hand-written markdown.

#### Branding the table from template styles

By default the rendered table uses Excelsior's default cell formatting, which falls back to the host document's `Normal` paragraph style. To drive the cell font, size, and spacing from named paragraph styles defined in the template, set `HeadingParagraphStyle` / `BodyParagraphStyle` on the attribute:

<!-- snippet: ExcelsiorTableParagraphStyles -->
<a id='snippet-ExcelsiorTableParagraphStyles'></a>
```cs
[ParchmentBindable]
public partial class StyledQuote
{
    [ExcelsiorTable(HeadingParagraphStyle = "TBLHeading", BodyParagraphStyle = "TBLText")]
    public required IReadOnlyList<QuoteLine> Lines;
}
```
<sup><a href='/src/Parchment.Tests/Docx/ExcelsiorTableTests.cs#L106-L115' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelsiorTableParagraphStyles' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The style ids must exist in the template's styles part. Unlike inline run formatting, a paragraph style reaches **every** cell paragraph — including `IsHtml` and link cells — so the look is consistent across all content. (These map straight onto Excelsior's `WordTableBuilder.HeadingParagraphStyle`/`BodyParagraphStyle`.)

Those two style the text in the cells. `TableStyle` styles the table itself — borders, banding, cell margins — in place of the built-in `TableGrid`:

```cs
[ExcelsiorTable(TableStyle = "LinedColumns", BodyParagraphStyle = "TBLText")]
public required IReadOnlyList<QuoteLine> Lines;
```

All three ids must exist in the template's styles part. `TableGrid` is inserted when a host lacks it, being a Word built-in with a known definition; a template's own style is the template's to define, so a missing one renders unstyled rather than as something invented. (These map straight onto Excelsior's `WordTableBuilder.HeadingParagraphStyle`/`BodyParagraphStyle`/`TableStyle`.)

An attribute carries constants, and some of what a table needs is code — per-column configuration, merged rows. `Configure` names a static method on the declaring type that receives the builder after the attribute's own settings, so what it sets wins:

<!-- snippet: ExcelsiorTableConfigure -->
<a id='snippet-ExcelsiorTableConfigure'></a>
```cs
[ParchmentBindable]
public partial class ConfiguredQuoteModel
{
    [ExcelsiorTable(Configure = nameof(Configure))]
    public required IReadOnlyList<QuoteLine> Lines { get; init; }

    // The escape hatch for what the attribute cannot say: it carries constants, and per-column
    // configuration is code. Called with the builder after the attribute settings are applied.
    static void Configure(WordTableBuilder<QuoteLine> builder) =>
        builder.Column(_ => _.Description, _ => _.Heading = "Deliverable");
}
```
<sup><a href='/src/Parchment.Tests/Markdown/MarkdownExcelsiorTableTests.cs#L19-L33' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelsiorTableConfigure' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The name is resolved at compile time: the source generator emits a direct call, so a missing method is [`PARCH026`](#parch026--excelsiortable-configure-method-not-found) on the member that named it, and a wrong signature is an ordinary compile error.

The method can be private when the member sits on the model itself, or on a `partial` type the model reaches (a nested object's class, or a base class). On a type that is not `partial` it has to be `internal` or wider, since the generated registration lives in the model and calls it from there; a private one is `PARCH026` too.

#### Loop-scoped or fully-custom tables

`[ExcelsiorTable]` only resolves for collections reachable from the root model — a token like `{{ dept.Lines }}` inside a `{% for dept in Departments %}` loop falls through to plain Fluid output. In those cases, bypass the attribute and build the table directly with Excelsior's [`WordTableBuilder`](https://github.com/Papyrine/Excelsior#word-tables), returning it from an [`OpenXmlToken`](#custom-openxmltoken-programmatic-embedding) on a `TokenValue`-typed property:

<!-- snippet: ExcelsiorTableViaOpenXmlToken -->
<a id='snippet-ExcelsiorTableViaOpenXmlToken'></a>
```cs
[ParchmentBindable]
public partial class GroupedReport
{
    public required IReadOnlyList<QuoteLine> Lines;

    // [ExcelsiorTable] can't render a loop-scoped or fully-styled table, so build it directly
    // with Excelsior's WordTableBuilder and return it from an OpenXmlToken. The token's
    // {{ LinesTable }} substitution must sit alone in its paragraph (structural replacement).
    public TokenValue LinesTable =>
        new OpenXmlToken(context =>
        [
            new WordTableBuilder<QuoteLine>(Lines)
                .HeadingParagraphStyle("TBLHeading")
                .BodyParagraphStyle("TBLText")
                .Build(context.MainPart)
        ]);
}
```
<sup><a href='/src/Parchment.Tests/Docx/ExcelsiorTableTests.cs#L155-L175' title='Snippet source file'>snippet source</a> | <a href='#snippet-ExcelsiorTableViaOpenXmlToken' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Reference the property with a solo `{{ LinesTable }}` token (it must sit alone in its paragraph — the same structural-replacement rule as any `OpenXmlToken`). The full `WordTableBuilder` surface is available — `headingStyle`/`bodyStyle` callbacks, per-column `CellStyle`, and the `HeadingParagraphStyle`/`BodyParagraphStyle` shown above. Because the property is evaluated per render, the same pattern inside a `{% for %}` loop produces one table per iteration.


### Html and Markdown properties

Mark a `string` property with `[Html]` or `[Markdown]` (any attribute named `HtmlAttribute` / `MarkdownAttribute`, or `[StringSyntax("html")]` / `[StringSyntax("markdown")]`) and the matching `{{ ... }}` substitution is rendered as a structurally-replaced block of Word content instead of raw text. Html runs through the `OfficeOpenXml.Html` converter; markdown runs through the same Markdig pipeline used by the full markdown template flow.

**Both flows read the annotation.** A docx template resolves it per token at render time; a markdown template rewrites the token to carry `| html` or `| markdown` at registration, which is what exempts it from [escaping](#bound-values-are-escaped). Either way the format is declared once, on the member, rather than at every site that renders it. The annotation applies to a member reached from the model root — an annotated member of a loop item is not resolved in either flow — and only to a token that is a plain member access, per [`PARCH010`](#parch010--html--markdown-token-with-filters-or-complex-expression). In a markdown template it applies to the body; a style source's header or footer binds substitutions, loops and conditionals only. An `[Html]` member in a markdown template also inherits that filter's rule that the token be alone in its block, since its value replaces the block it converts into.

The annotation follows C# attribute inheritance. A property that overrides an annotated one is annotated too, unless the attribute class declares `Inherited = false` (as `StringSyntaxAttribute` does), and an attribute class deriving from `HtmlAttribute` or `MarkdownAttribute` counts as its base. A member hiding another with `new`, or implementing an annotated interface member, takes nothing from it. `[ExcelsiorTable]` and `[EditableField]` are inherited by an override in the same way.

The attributes are detected by name — Parchment does not ship them. Define them in a consuming project (or use `[StringSyntax("html")]` from `System.Diagnostics.CodeAnalysis`):

<!-- snippet: HtmlAttribute -->
<a id='snippet-HtmlAttribute'></a>
```cs
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Field)]
sealed class HtmlAttribute : Attribute;
```
<sup><a href='/src/Parchment.Tests/Docx/FormatAttributeTests.cs#L7-L10' title='Snippet source file'>snippet source</a> | <a href='#snippet-HtmlAttribute' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Mark the property:

<!-- snippet: HtmlModel -->
<a id='snippet-HtmlModel'></a>
```cs
[ParchmentBindable]
public partial class HtmlDoc
{
    public required string Title;

    [Html]
    public required string Body;
}
```
<sup><a href='/src/Parchment.Tests/Docx/FormatAttributeTests.cs#L28-L37' title='Snippet source file'>snippet source</a> | <a href='#snippet-HtmlModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Drop a `{{ Body }}` substitution into the template on its own line:

![Template before render](/src/Parchment.Tests/Scenarios/html-property/input.png)

<!-- snippet: HtmlUsage -->
<a id='snippet-HtmlUsage'></a>
```cs
var templatePath = Path.Combine(ScenarioPath("html-property"), "input.docx");

var store = new TemplateStore();
store.RegisterDocxTemplate<HtmlDoc>(templatePath);

var model = new HtmlDoc
{
    Title = "Report",
    Body = "<p>Hello <b>world</b></p><p>Second para</p>"
};

using var stream = new MemoryStream();
await store.Render(model, stream);
```
<sup><a href='/src/Parchment.Tests/Docx/FormatAttributeTests.cs#L86-L100' title='Snippet source file'>snippet source</a> | <a href='#snippet-HtmlUsage' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

![Rendered output](/src/Parchment.Tests/Scenarios/html-property/output.verified.png)

`[Markdown]` is the same shape — mark the property with a `MarkdownAttribute`-named attribute (or `[StringSyntax("markdown")]`) and the string is parsed as markdown at render time:

<!-- snippet: MarkdownModel -->
<a id='snippet-MarkdownModel'></a>
```cs
[ParchmentBindable]
public partial class MarkdownDoc
{
    public required string Title;

    [Markdown]
    public required string Body;
}
```
<sup><a href='/src/Parchment.Tests/Docx/FormatAttributeTests.cs#L39-L48' title='Snippet source file'>snippet source</a> | <a href='#snippet-MarkdownModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

![Template before render](/src/Parchment.Tests/Scenarios/markdown-property/input.png)

![Rendered output](/src/Parchment.Tests/Scenarios/markdown-property/output.verified.png)

As an alternative to defining custom attributes, `[StringSyntax]` from `System.Diagnostics.CodeAnalysis` is equivalent (case-insensitive):

<!-- snippet: StringSyntaxHtmlModel -->
<a id='snippet-StringSyntaxHtmlModel'></a>
```cs
[ParchmentBindable]
public partial class StringSyntaxHtmlDoc
{
    public required string Title;

    [StringSyntax("html")]
    public required string Body;
}
```
<sup><a href='/src/Parchment.Tests/Docx/FormatAttributeTests.cs#L50-L59' title='Snippet source file'>snippet source</a> | <a href='#snippet-StringSyntaxHtmlModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

<!-- snippet: StringSyntaxMarkdownModel -->
<a id='snippet-StringSyntaxMarkdownModel'></a>
```cs
public class StringSyntaxMarkdownDoc
{
    public required string Title;

    [StringSyntax("markdown")]
    public required string Body;
}
```
<sup><a href='/src/Parchment.Tests/Docx/FormatAttributeTests.cs#L61-L69' title='Snippet source file'>snippet source</a> | <a href='#snippet-StringSyntaxMarkdownModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Rules:

- The substitution must be a plain member-access expression — filters and arithmetic are rejected because the formatted rendering is selected by attribute rather than Fluid evaluation. Diagnostic `PARCH010`.
- Only `string` / `string?` properties are supported.
- `[Html]` + `[Markdown]` on the same property, or `[Html]` + `[StringSyntax("markdown")]` (and vice versa), is rejected at registration as a mismatch.
- Unlike `[ExcelsiorTable]`, the token does **not** have to sit alone in its paragraph. Surrounding text and sibling tokens are preserved — see [Inline-aware structural replacement](#inline-aware-structural-replacement).

#### Inline-aware structural replacement

When an `[Html]` / `[Markdown]` token shares its paragraph with other text or sibling tokens, Parchment chooses one of three modes based on what the rendered content looks like:

| Token position | Rendered shape | Result |
| --- | --- | --- |
| Solo (the only token in the paragraph, with nothing but whitespace around it) | Anything | Host paragraph is replaced by the rendered elements. The host's `pPr` is lost; rendered paragraphs/tables stand on their own. A section break on the host moves to the last rendered paragraph, and a page break, picture or note reference sharing the host stays in a paragraph of its own, before or after the rendered elements. |
| Non-solo | A single paragraph (typical for inline-only HTML like `<b>x</b>`, or single-line markdown) | The produced paragraph's `pPr` is dropped; its runs are spliced into the host at the token offset. Surrounding text and the host's `pPr` are preserved. |
| Non-solo | Multiple block-level elements, or a non-paragraph block (table) | The host is split at the token offset: text before becomes its own paragraph (cloning host's `pPr`), the rendered blocks slot in between, and text after becomes another paragraph (also cloning host's `pPr`). Empty before/after halves are still emitted. |

The two halves of a split share the host's `pPr` as formatting, but three of its settings belong to one end of the paragraph and are kept once. A section break (`w:sectPr`) goes to the half after the rendered blocks, so the section still ends where the host paragraph ended. A page break before (`w:pageBreakBefore`) and list numbering (`w:numPr`) stay on the half before them, so a split list item is still one numbered item. This applies to what the paragraph states directly: a page break or numbering that comes from the paragraph style still reaches both halves.

Two non-solo block-shaped tokens in the same paragraph are rejected at render time — the splits would overlap and there is no defined way to compose them. Move one of the tokens to its own paragraph.


### Enumerable string properties

Any property assignable to `IEnumerable<string>` (`string[]`, `List<string>`, `IReadOnlyList<string>`, etc.) is auto-rendered as a Word native bullet list when referenced as a solo `{{ Property }}` substitution. **No attribute is required** — detection is purely type-driven, mirroring [Excelsior's Enumerable string properties](https://github.com/Papyrine/Excelsior#enumerable-string-properties) feature.

Mark the property:

<!-- snippet: StringListModel -->
<a id='snippet-StringListModel'></a>
```cs
[ParchmentBindable]
public partial class Person
{
    public required string Name;
    public required IEnumerable<string> Tags;
}
```
<sup><a href='/src/Parchment.Tests/Docx/StringListTests.cs#L7-L14' title='Snippet source file'>snippet source</a> | <a href='#snippet-StringListModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Drop a `{{ Tags }}` substitution into the template on its own line:

![Template before render](/src/Parchment.Tests/Scenarios/string-list/input.png)

Register and render normally:

<!-- snippet: StringListUsage -->
<a id='snippet-StringListUsage'></a>
```cs
var templatePath = Path.Combine(ScenarioPath("string-list"), "input.docx");

var store = new TemplateStore();
store.RegisterDocxTemplate<Person>(templatePath);

var model = new Person
{
    Name = "Ada Lovelace",
    Tags = ["Author", "Mathematician", "Engineer"]
};

using var stream = new MemoryStream();
await store.Render(model, stream);
```
<sup><a href='/src/Parchment.Tests/Docx/StringListTests.cs#L127-L143' title='Snippet source file'>snippet source</a> | <a href='#snippet-StringListUsage' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The rendered output:

![Rendered output](/src/Parchment.Tests/Scenarios/string-list/output.verified.png)

Behavior:

- The auto path is **opportunistic, not strict**: it only fires when the token sits alone in its paragraph and has no filter chain. Otherwise the substitution falls through to standard Fluid evaluation — so existing `{{ Tags | bullet_list }}` and `{{ Tags | numbered_list }}` filter usage keeps working unchanged.
- A null collection renders as empty (no error). An empty collection renders as no paragraphs.
- Properties marked `[ExcelsiorTable]` keep ownership — the Excelsior path runs first. `[ExcelsiorTable]` on an `IEnumerable<string>` itself is [`PARCH034`](#parch034--excelsiortable-member-is-not-a-collection-of-rows): a string has no columns to tabulate.
- Only a sequence of strings counts: `string[]` and anything else implementing `IEnumerable<string>`. A multi-dimensional `string[,]` is not an `IEnumerable<string>` and a jagged `string[][]` is a sequence of arrays, so neither is a string list.
- Loop-scoped tokens fall through. The detection map is keyed on dotted paths from the root model only, matching the `[ExcelsiorTable]` and `[Html]`/`[Markdown]` limitations. Inside `{% for c in Customers %}{{ c.Tags }}{% endfor %}`, use the explicit `bullet_list` filter.
- Numbered output: opt out of the auto path with `{{ Tags | numbered_list }}`.


## Editable fields (two-way binding)

Mark model members with `[EditableField]` and the rendered docx becomes a fillable, locked form:

- Each marked member renders as a Word **content control** (`w:sdt`) tagged with the member's dotted model path and typed per the member — plain text, checkbox, date picker, dropdown, or a rich-text block for HTML.
- The rest of the document is locked: `w:documentProtection w:edit="readOnly"` is written into the output's settings, with an editable-range exception (`w:permStart`/`w:permEnd`, everyone) punched around each control. Users can fill the fields but not edit anything else; the controls themselves are locked against deletion (`w:lock="sdtLocked"`).
- `ParchmentExtractor` reads the values back out of the returned document and applies them onto a model instance — two-way binding for the editable subset. The document is a lossy projection of the model (loops expanded, formatting applied), so it is the *editable subset* that round-trips, merged onto a caller-supplied model.

Model:

<!-- snippet: EditableFieldsModel -->
<a id='snippet-EditableFieldsModel'></a>
```cs
[ParchmentBindable]
public partial class OrderForm
{
    public required string Number;

    [EditableField]
    public required string PurchaseOrder { get; set; }

    [EditableField]
    public bool Approved { get; set; }

    [EditableField]
    public OrderStatus Status { get; set; }

    [EditableField(MultiLine = true)]
    public string? Notes { get; set; }
}

public enum OrderStatus
{
    Draft,
    Submitted,
    Accepted
}
```
<sup><a href='/src/Parchment.Tests/Docx/EditableFieldTests.cs#L10-L35' title='Snippet source file'>snippet source</a> | <a href='#snippet-EditableFieldsModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The template ([input.docx](/src/Parchment.Tests/Scenarios/editable-fields/input.docx)):

![Template before render](/src/Parchment.Tests/Scenarios/editable-fields/input.png)

Register and render normally:

<!-- snippet: EditableFieldsUsage -->
<a id='snippet-EditableFieldsUsage'></a>
```cs
var templatePath = Path.Combine(ScenarioPath("editable-fields"), "input.docx");

var store = new TemplateStore();
store.RegisterDocxTemplate<OrderForm>(templatePath);

var model = new OrderForm
{
    Number = "ORD-2026-042",
    PurchaseOrder = "PO-77041",
    Approved = true,
    Status = OrderStatus.Submitted,
    Notes = null
};

using var stream = new MemoryStream();
await store.Render(model, stream);
```
<sup><a href='/src/Parchment.Tests/Docx/EditableFieldTests.cs#L40-L57' title='Snippet source file'>snippet source</a> | <a href='#snippet-EditableFieldsUsage' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The rendered output — editable fields as content controls, everything else read-only:

![Rendered output](/src/Parchment.Tests/Scenarios/editable-fields/output.verified.png)

After the user fills in the form in Word, extract the edited values back onto a model:

<!-- snippet: EditableFieldsExtract -->
<a id='snippet-EditableFieldsExtract'></a>
```cs
var result = ParchmentExtractor.Extract<OrderForm>(stream);

result.ApplyTo(model);
```
<sup><a href='/src/Parchment.Tests/Docx/EditableFieldTests.cs#L100-L104' title='Snippet source file'>snippet source</a> | <a href='#snippet-EditableFieldsExtract' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

`ExtractResult.Fields` reports a per-field outcome — `Extracted`, `Empty` (placeholder showing), `Missing` (control deleted, or the document wasn't produced from a template bound to this model), `ParseFailed` (with the raw text for diagnostics), `Duplicate`, or `Unreachable` (a value inside an [editable collection](#editable-collections) row that had no object to be stored on) — and `AllExtracted` is true when every field read cleanly. `ApplyTo` assigns `Extracted` values and applies `Empty` as null to nullable members only — an `Empty` field targeting a non-nullable member is skipped, preserving whatever value the caller-supplied model already holds (a cleared control can't overwrite a non-nullable member with a default, because there's no null to assign). It validates that every intermediate object on nested paths is non-null *before* mutating anything (throwing `ParchmentExtractionException` otherwise). Extraction needs no `TemplateStore` — controls are matched by tag, so a service that only receives filled-in documents never has to register the template. A document that cannot be read (not a docx package, no main body, a part that is not well-formed XML, a Strict Open XML save) throws `ParchmentExtractionException` with the underlying error as `InnerException`; a null or disposed stream and a missing file keep their own exception types.

### Control kinds

| Member type | Control | Round-trip value |
| --- | --- | --- |
| `string` | plain text (`MultiLine = true` allows line breaks) | the text |
| `bool` | checkbox | `w14:checked` — no text parsing |
| `DateOnly` / `DateTime` | date picker (`DateFormat` option, default `yyyy-MM-dd`) | canonical `w:fullDate`, maintained by Word's picker |
| `DateTimeOffset` | plain text (round-trippable ISO, default `yyyy-MM-ddTHH:mm:sszzz`) | the ISO text, parsed offset-preserving |
| `TimeOnly` | plain text (default `HH:mm:ss`) | the text |
| enums (not `[Flags]`) | dropdown, one item per member (friendly label shown, member name stored) | `w:listItem` value |
| numeric types | plain text (invariant format) | the text, parsed without group separators (see [Culture](#culture)) |
| `string` marked `[Html]` | rich-text block control (block `w:sdt`) holding editable formatted content | HTML serialized back from the block |

Dropdown labels are unique. Enum names that share a value each get an item labelled from that name's own `[Display]` attribute or humanized name, and such a value selects its first declared name. A label already used by an earlier item is suffixed with the member name, as in `Same (Second)`.

Nullable variants are supported except `bool?` — a checkbox cannot represent null. Null values render as the control's grey placeholder — kind-appropriate text (`Choose an item` for a dropdown, `Enter a date` for a date picker, `Enter text` for text, `Enter rich text` for an `[Html]` block) — and extract as `Empty`, which `ApplyTo` writes back as null on a nullable member and skips on a non-nullable one (leaving its existing value). A member reached through a null parent object renders the same way; a checkbox, having no placeholder, renders unchecked and extracts as `false`. Members must have a public non-init setter so extraction can write back.

**Why the temporal split.** `DateOnly` and `DateTime` use Word's native date picker, whose `w:fullDate` is a canonical value the picker maintains — so those never depend on parsing display text. `DateTimeOffset` and `TimeOnly` get **plain-text** controls instead: Word has no offset-aware or time-only picker, and `w:fullDate` is a bare `DateTime` that cannot carry an offset. Their run text is therefore the source of truth, rendered in a round-trippable ISO format and parsed back with the offset intact. Two consequences worth knowing:

- A `DateTime` is a wall-clock value end to end: `w:fullDate` is written from the value's own clock reading with no zone conversion and no offset, whatever its `Kind`, and it comes back as the same reading with `DateTimeKind.Unspecified` — re-stamp the `Kind` where a specific one is required. Its time-of-day survives in `w:fullDate` even though the default `yyyy-MM-dd` format hides it; a time-bearing `DateFormat` (e.g. `"yyyy-MM-dd HH:mm"`) makes the time visible and editable as text.
- The `DateTimeOffset` / `TimeOnly` defaults keep seconds but not sub-second precision; a `DateFormat` such as `"o"` preserves it. These parse display text: the rendered form is read first, then the extraction culture (see [Culture](#culture)).
- Parsed date text never borrows from the machine running the extraction. Text with no offset reads as `+00:00` (so a `DateTimeOffset` `DateFormat` without `zzz` does not round-trip the offset), and text with no year, such as `09:00` or `6 July`, is `ParseFailed` rather than today's date. Outside the declared `DateFormat` the year must be written with four digits. The same applies to a `DateOnly` / `DateTime` whose `w:fullDate` is absent.

**Friendly enum labels.** A dropdown shows a friendly label but stores the member name. The label comes from the same [Excelsior](https://github.com/Papyrine/Excelsior) rendering used for inline `{{ enum }}` substitutions and Excelsior table cells: a `[Display(Name = …)]` / `[Description]` attribute or a global `ValueRenderer.ForEnums` override if configured, otherwise the humanized member name (`NotYetCommenced` → `Not yet commenced`). Only the *display* is affected — each `w:listItem` keeps the member name as its `w:val`, so extraction reads the enum back from that regardless of the label, and no `[Display]` attribute or culture setting can break the round-trip.

### Rich text (HTML)

A `string` member marked both `[EditableField]` and `[Html]` renders as an **editable rich-content block**. The HTML value becomes formatted Word content — paragraphs, bold / italic / underline / strikethrough, superscript / subscript, bullet and numbered lists, links, and `h1`–`h6` headings — inside a block-level content control wrapped in an editable range, so the formatted content stays editable while the rest of the document remains locked. Extraction serializes the (possibly Word-edited) block back to an HTML string, so the field round-trips as HTML rather than flattened text:

<!-- snippet: EditableRichTextModel -->
<a id='snippet-EditableRichTextModel'></a>
```cs
[ParchmentBindable]
public partial class EditableArticle
{
    public required string Title;

    [Html]
    [EditableField]
    public required string Body { get; set; }
}
```
<sup><a href='/src/Parchment.Tests/Docx/EditableFieldTests.cs#L1689-L1699' title='Snippet source file'>snippet source</a> | <a href='#snippet-EditableRichTextModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The token must sit alone in its paragraph (the control is block-level, matching the read-only `[Html]` rule). The round-trip covers the subset a rich-text editor emits; content outside that subset degrades to its text. A heading is bold and a link is underlined by default, so neither is reported as `<strong>` or `<u>` and an unedited field extracts to the HTML it was rendered from. A departure from the default is reported as an inline style: `<span style="font-weight:normal">` for heading text whose bold was switched off, and `style="text-decoration:none"` on a link that is not underlined throughout. `[Markdown]` combined with `[EditableField]` is rejected (`PARCH015`) — editable round-trip is HTML-only, since extraction has no OpenXML-to-Markdown serializer.

When a model has an `[EditableField] [Html]` member, registration seeds list and style definitions into the template so Word's list buttons and style gallery work inside the editable block. Word can apply a list or a named style only against a definition that already exists — creating one writes to the document-level `word/numbering.xml` or `word/styles.xml`, which read-only protection locks — so without the seed the bullet and numbering buttons and the heading styles stay greyed out. Seeding definitions Word can reference makes them live, so a user can add a list or apply a heading to a field that started with neither:

- `WordNumbering.EnsureListDefinitions` seeds a bullet and a numbered list definition.
- `WordStyles.EnsureStyleDefinitions` seeds `Normal`, `Heading1`–`Heading6`, and `ListParagraph`.

Both are idempotent (a definition the template already provides is left alone) and skipped entirely when protection is off (`ProtectionMode.None`) or no member is `[Html]`. The seeded definitions are unused clutter if never applied, which is harmless.

### Protection is cooperative, not security

Word enforces `w:documentProtection` in its UI only. No password is set (a password would add no real protection while forcing non-deterministic salt generation into the output), so any user can lift the protection via Review → Restrict Editing, and any program can edit the underlying XML regardless. Editable fields are the right tool for *guiding* users to fill in specific values — not for tamper-proofing.

The exception is a template its author already protected with a password in Word: that password (the salt and hash, copied as-is, so output stays deterministic) and any formatting restrictions are kept, and lifting the protection in the output asks for it. Whatever edit mode the template had (forms, comments, tracked changes, or protection configured but not enforced) becomes enforced `readOnly`, the strictest mode, with the editable fields as its only exceptions. Existing protection without a password is replaced.

Protection is applied at registration whenever the model declares at least one `[EditableField]` member. Opt out per template:

<!-- snippet: ProtectionModeNone -->
<a id='snippet-ProtectionModeNone'></a>
```cs
store.RegisterDocxTemplate<EditableOrder>(template, ProtectionMode.None);
```
<sup><a href='/src/Parchment.Tests/Docx/EditableFieldTests.cs#L706-L708' title='Snippet source file'>snippet source</a> | <a href='#snippet-ProtectionModeNone' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

or via the source-generator attribute:

<!-- snippet: GeneratorProtectionMode -->
<a id='snippet-GeneratorProtectionMode'></a>
```cs
[ParchmentModel(Protection = ProtectionMode.None)]
public partial class OrderForm
{
    public required string Number { get; init; }

    [EditableField]
    public required string PurchaseOrder { get; set; }
}
```
<sup><a href='/src/ParchmentModel/OrderForm.cs#L4-L13' title='Snippet source file'>snippet source</a> | <a href='#snippet-GeneratorProtectionMode' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

With `ProtectionMode.None` the fields still render as tagged controls (and still extract); the rest of the document stays editable too.

### Plain-text fields accept character formatting

A plain `[EditableField]` renders as a Word plain-text content control (`<w:text/>`). That element constrains the control's *content model* — a single run of text, no images, no nested controls, no extra paragraphs — but it says nothing about run properties, and Word deliberately lets a user bold or italicise the control's contents. Nothing on `w:sdt` forbids it: `w:lock="sdtLocked"` only stops the control being deleted.

The formatting is cosmetic. Extraction reads the control's text (see [What extraction reads as text](#what-extraction-reads-as-text)) and ignores `w:rPr` entirely, so a bolded field extracts exactly as an unbolded one and the emphasis never reaches the model. This applies to plain fields only — for an `[EditableField] [Html]` field, formatting *is* the value, and bold round-trips as `<strong>`.

The one way to make Word refuse the keystroke is `w:documentProtection w:edit="forms"`, which disallows formatting inside the protected region. Parchment writes `readOnly` instead, because forms protection also blocks selecting and copying the locked text.

### What extraction reads as text

Word does not keep every character of a control in `w:t`. Some are elements of their own, and both the plain-text and the rich-text reader return the character each stands for:

- `w:tab` is a tab. A tab in a rendered value is written as `w:tab` too, not left inside `w:t`, where Word draws it as a space and rewrites it on the first save. A rich-text value carries it as `<span style="white-space:pre">&#9;</span>`, since a bare tab in html folds to a space; that span renders back to a `w:tab`.
- `w:br` and `w:cr` are a newline (`<br>` in rich text).
- `w:noBreakHyphen` is U+2011.
- `w:softHyphen` is nothing. It marks where a word may be hyphenated and is not part of the word.
- `w:sym` (Insert → Symbol) is the character at its code point. The font is not part of a value, so a symbol-font glyph (Symbol, Wingdings) comes back as the private use code point Word stored for it (`U+F000` plus the font's character code), which only means something in that font.

### Rich content cannot be whitelisted in Word

There is no way to tell Word "allow bold and italic in this control, but not tables". The file format has no per-control formatting whitelist, and the two protection dials that come close are both the wrong shape:

- **`w:edit="forms"` is all-or-nothing.** Users may fill in fields and nothing else: no bold, no italic, no table insertion. There is no way to permit character formatting while denying block content.
- **`w:formatting="1"` is style-granular, not element-granular.** It means *only allow formatting with unlocked styles* — the unit of permission is a style (a style carrying `<w:locked/>` cannot be applied), and switching it on blocks direct formatting outright. Bold and italic are direct formatting rather than styles, and a table is not a style at all, so neither can be expressed. It is orthogonal to `w:edit`.

`w:sdt` itself offers only a fixed menu of discrete control types — plain text, rich text, combo box, dropdown, date, checkbox, picture. "Rich text" means any content: paragraphs, images, tables. There is no inline-emphasis-only variant.

So the boundary is enforced on extraction, not in Word. Whatever a user pastes into an `[EditableField] [Html]` control, only the supported subset survives the round-trip: a table degrades to its cell paragraphs (no text is dropped, but it never returns as `<table>`), and other unsupported content degrades to its text. A text box and an equation degrade the same way, a picture has no text and is dropped, and a field contributes its result. Tracked changes are read as if every one had been accepted, in plain-text controls too: inserted text is kept and deleted text is not. Tighten the rule further — stripping `<strong>`, say — in the serializer, not in the protection settings.

### Culture

Checkbox, date, and dropdown values round-trip through canonical control state and never depend on display text. String content is taken verbatim. Numerics, `DateTimeOffset` and `TimeOnly` are read from display text, and that text is always rendered with the invariant culture — the render culture is not configurable. Extraction therefore reads the invariant form first, so a document nobody edited extracts the rendered values whatever `culture` is passed to `Extract`. The `culture` parameter (default `CultureInfo.InvariantCulture`) describes what a person may type instead; it never needs to match the render.

Rules for a typed number:

- A `.` is always the decimal point, as rendered. The extraction culture adds its own decimal separator: `12,5` extracts as 12.5 under `de-DE` and is `ParseFailed` under the invariant culture.
- Group separators are never accepted, for any numeric type or culture. `1,000`, `1.234,56` and `1 234` are `ParseFailed` instead of a guess, since one culture's group separator is another's decimal separator.
- Integer types take digits and a leading sign only.
- Currency and percent symbols are `ParseFailed`.

A date or time typed in a form other than the rendered one is parsed with the extraction culture.

### Rules and limitations

- **Docx flow only.** Markdown templates substitute into text before parsing, so substitution sites don't exist in the output; `[EditableField]` is ignored there — same rule as `[ExcelsiorTable]` and `[Html]`/`[Markdown]`.
- **Document body only.** A token referencing an editable member in a header or footer renders as a plain read-only substitution — deliberate, so an editable body field can be mirrored read-only in a footer. Extraction reads the single body control.
- **Loops render read-only.** An editable token inside `{% for %}` would stamp one control per iteration and produce duplicate tags, so loop bodies render editable members as plain text (`PARCH018` warns at compile time).
- **One token per member** in the body (`PARCH017`) — the dotted path is the control's tag and must be unique for extraction. A token inside a text box counts once: Word stores a text box as a DrawingML shape with a VML fallback copy, both copies render the control, and extraction reads the DrawingML one. Plain member access only; filters are rejected (`PARCH016`).
- **No structural mixing.** An editable token cannot share a paragraph with an `[ExcelsiorTable]` / `[Html]` / `[Markdown]` token — structural replacement clones paragraph halves and would corrupt the editable range. Rejected at registration.
- `[EditableField]` combined with `[ExcelsiorTable]` or `[Markdown]` on the same member is rejected (`PARCH015`); `[Html]` (or `[StringSyntax("html")]`) instead selects the rich-text kind (see [Rich text (HTML)](#rich-text-html)). Unsupported member types are rejected (`PARCH013`); a missing setter is rejected (`PARCH014`). All fail fast at runtime registration.
- **Static members are skipped**, matching the other per-template maps — see [Model binding limitations](#model-binding-limitations).
- **No structs on the way to an editable member.** Extraction writes each value back along the member path, and a write through a struct lands on a copy. An `[EditableField]` member declared in a struct, or in a class held by one, is rejected ([`PARCH032`](#parch032--editablefield-member-is-reached-through-a-struct)). A struct member without `[EditableField]` still binds and renders.

### Editable collections

Mark a collection member — a `List<T>`, `T[]`, or `IList<T>` of a POCO element type — with `[EditableField]`, and a `{% for %}` loop over it renders as a **Word repeating section** (`w15:repeatingSection`). Reviewers add, remove, and reorder rows with Word's native repeating-section controls; each row's fields are ordinary editable controls, and `ParchmentExtractor` rebuilds the list from whatever rows the document ends up with.

<!-- snippet: EditableCollectionModel -->
<a id='snippet-EditableCollectionModel'></a>
```cs
public class Budget
{
    [EditableField]
    public required string Year { get; set; }

    [EditableField]
    public required decimal Amount { get; set; }
}

[ParchmentBindable]
public partial class BudgetPlan
{
    public required string Title;

    [EditableField]
    public required List<Budget> Budgets { get; set; }
}
```
<sup><a href='/src/Parchment.Tests/Docx/EditableCollectionTests.cs#L7-L27' title='Snippet source file'>snippet source</a> | <a href='#snippet-EditableCollectionModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The template is a plain loop; the loop-variable tokens become the per-row controls:

```liquid
{% for b in Budgets %}
Year: {{ b.Year }} Amount: {{ b.Amount }}
{% endfor %}
```

After the form comes back, extract onto a model instance — the rebuilt list replaces the collection member:

<!-- snippet: EditableCollectionExtract -->
<a id='snippet-EditableCollectionExtract'></a>
```cs
var result = ParchmentExtractor.Extract<BudgetPlan>(stream);

// model.Budgets is the edited list - added rows appear, removed rows are gone
result.ApplyTo(model);
```
<sup><a href='/src/Parchment.Tests/Docx/EditableCollectionTests.cs#L227-L234' title='Snippet source file'>snippet source</a> | <a href='#snippet-EditableCollectionExtract' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

- **Replace-all round-trip.** The document's rows are the new state. A caller that preserves entity identity (matching rebuilt items onto tracked records by id) performs that mapping itself — the library does not infer identity.
- **One loop binds the collection.** The loop holding the tokens for the item's editable members is the repeating section, and each of those tokens appears in it once; a second such loop, or a second token for one member, is rejected at registration ([`PARCH017`](#parch017--editablefield-member-referenced-more-than-once-in-the-body)). A loop over the same collection that holds none of them — a summary printing members that are not `[EditableField]` — renders as an ordinary read-only loop, and extraction leaves the collection alone when no loop binds it.
- **No loop modifiers.** `limit:`, `offset:` and `reversed` on the loop are rejected at registration ([`PARCH027`](#parch027--loop-over-an-editablefield-collection-carries-a-modifier)): the rows rendered are the rows extracted, so a window or a reversal would be written back as the collection.
- **Item tokens follow the field rules.** Directly inside the loop, a token through the loop variable (`{{ b.Year }}`) is a control: plain member access only (`PARCH016` — a filter such as `{{ b.Year | plus: 1 }}` is rejected, since the control is built from the member and the filtered text could not be read back) and one token per member within the loop (`PARCH017`). A loop nested inside it, and a root editable member used inside it, render read-only (`PARCH018`), where filters and repeats are fine.
- **An empty collection renders one blank row** so Word has a template to clone. Its controls show placeholder text rather than default values, so an empty collection that comes back untouched extracts as empty; filling in any control of the row yields one item, with the members left blank keeping the element's defaults. An all-blank row extracts as nothing, so clearing a row deletes it, and a row added in Word and left untouched adds nothing. A checkbox is always either checked or not, so an unchecked box alone makes an entry only in a row rendered from an item.
- **Row fields are reported like any other.** `ExtractResult.Fields` carries one entry per member of each extracted row, with the row in the path — `Budgets[1].Amount` — where the index is the item's position in the rebuilt list (a dropped row is not counted and reports nothing). A value that does not parse (`abc` in a number, a dropdown value that is not a member name) is `ParseFailed` with its raw text, and a control deleted from the row is `Missing`; either makes `AllExtracted` false. `ApplyTo` still assigns the rebuilt list, in which such a member holds the element type's default, so check `AllExtracted` or the row entries before trusting it. A row whose only content is unparseable text is kept, not dropped as cleared.
- **The element type must be reconstructable**: a class with a public parameterless constructor and settable `[EditableField]` members, plus a settable collection member declared as `List<T>`, `T[]`, or an interface `List<T>` implements ([`PARCH022`](#parch022--editablefield-collection-has-an-unsupported-shape)). A struct element type is rejected as well. One nesting level — an element type cannot itself hold an editable collection.
- **Members on a nested object** (`{{ b.Owner.Name }}`) round-trip: extraction builds each item from nothing, so it creates the objects on the way to an extracted value. That needs a settable member whose type is a concrete class with a public parameterless constructor, unless the element initializes the object itself. Where neither holds the value cannot be stored: the rebuilt item is left without it, the row's entry for that member in `Fields` is `Unreachable` (`Budgets[1].Owner.Name`), and `AllExtracted` is false.
- **Scalar collections** (`string[]`, `List<int>`) are modelled by wrapping the value in a single-field element type, so every repeating section carries named, item-relative control tags.
- **Protection stays `readOnly`.** The repeating section sits inside a `permStart`/`permEnd` range, so add/remove works under the same lock-down as every other control. `readOnly` (rather than fill-in-forms protection) is deliberate: it keeps the locked text selectable and copyable, which forms protection blocks.


## Markdown template

A markdown template is a `.md` file containing the full body of the document plus liquid tokens for substitution, looping, and conditional content. The template below combines headings, emphasis, a pipe table driven by a loop, an ordered list driven by a loop, and a blockquote chosen by an `{% if %}`:


### Sample

<!-- snippet: MarkdownTemplate -->
<a id='snippet-MarkdownTemplate'></a>
```handlebars
# {{ Report.Title }}

*Prepared by **{{ Report.Author }}** on {{ Report.Date }}*

## Summary

{{ Report.Summary }}

## Findings

| Area | Status | Owner |
| --- | --- | --- |
{% for finding in Report.Findings -%}
| {{ finding.Area }} | {{ finding.Status }} | {{ finding.Owner }} |
{% endfor %}

## Action items

{% for item in Report.Actions %}
1. **{{ item.Title }}** — {{ item.Detail }}
{% endfor %}

{% if Report.HasRisks %}
> ⚠ Outstanding risks remain. See appendix for mitigation plan.
{% else %}
> No outstanding risks.
{% endif %}
```
<sup><a href='/src/Parchment.Tests/UsageTests.cs#L60-L88' title='Snippet source file'>snippet source</a> | <a href='#snippet-MarkdownTemplate' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The model the template binds against:

<!-- snippet: ReportModel -->
<a id='snippet-ReportModel'></a>
```cs
[ParchmentModel]
public partial class ReportContext
{
    public required Report Report;
}

public class Report
{
    public required string Title;
    public required string Author;
    public required Date Date;
    public required string Summary;
    public required IReadOnlyList<Finding> Findings;
    public required IReadOnlyList<ActionItem> Actions;
    public required bool HasRisks;
}

public class Finding
{
    public required string Area;
    public required string Status;
    public required string Owner;
}

public class ActionItem
{
    public required string Title;
    public required string Detail;
}
```
<sup><a href='/src/ParchmentModel/Report.cs#L4-L36' title='Snippet source file'>snippet source</a> | <a href='#snippet-ReportModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Render it like any other template:

<!-- snippet: Markdown -->
<a id='snippet-Markdown'></a>
```cs
using var brandDocx = DocxTemplateBuilder.Build();
var reportModel = SampleData.Report();

var store = new TemplateStore();
store.RegisterMarkdownTemplate<ReportContext>(
    markdownSource,
    styleSource: brandDocx);

using var stream = new MemoryStream();
await store.Render(reportModel, stream);
```
<sup><a href='/src/Parchment.Tests/UsageTests.cs#L91-L104' title='Snippet source file'>snippet source</a> | <a href='#snippet-Markdown' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The rendered docx (page 1):

![Markdown template output](/src/Parchment.Tests/UsageTests.Markdown%2300.verified.png)

The optional `styleSource` is a Word template (`.dotx`) whose styles, headers, footers, theme, and section properties (page size, margins, header/footer references) are inherited by the output. If omitted, a built-in blank template is used. On the source-generator path the style source is found by [convention](#how-a-style-document-is-found) — `TypeName.parchment.dotx`, or the nearest `parchment.dotx` up the directory tree — and embedded with the template.

The markdown replaces the body and nothing else, so those inherited parts arrive as authored — and their tokens bind against the same model. A `{{ Season }}` in the style source's header, or a `{% if %}` in its footer, works exactly as it would in the docx flow. Only the body-only token kinds are unavailable there: `[ExcelsiorTable]`, `[Format]`, string lists and editable fields are docx-flow features and do not apply to a markdown template's header.

A Word template (`.dotx`/`.dotm`) is accepted as a style source. The style source is cloned and the clone becomes the rendered output, so the package is retyped to a document at registration — otherwise the output would be template-typed and Word would open it as a new unsaved document based on it rather than as the document itself. The same applies to a template passed to `RegisterDocxTemplate`.

The output is always a plain, macro-free document. A macro-enabled source (`.docm`/`.dotm`) is accepted in both flows, and its VBA project is removed at registration together with the parts that exist only for it (the supplementary VBA data, signatures, and the keyboard and toolbar customizations bound to the macros), so the rendered package is a valid `.docx` and never a `.docx` with macros inside. Macros in the template do not run in, and are not carried into, the output.


### Bound values are escaped

A markdown template is assembled as text and then parsed, so without escaping a model value is not data — it is more template. A `|` ends the table cell it was substituted into, a leading `-` turns the paragraph into a bullet, `{.Heading1}` restyles the paragraph around it, and `<b>` is read as html. Every `{{ }}` result is therefore escaped into the markdown rather than becoming part of it.

Template:

<!-- snippet: EscapingTemplate -->
<a id='snippet-EscapingTemplate'></a>
```handlebars
# Feedback

| Reviewer | Comment |
| --- | --- |
| {{ Author }} | {{ Comment }} |

{{ Verdict }}
```
<sup><a href='/src/Parchment.Tests/Markdown/EscapingTests.cs#L41-L49' title='Snippet source file'>snippet source</a> | <a href='#snippet-EscapingTemplate' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Model:

<!-- snippet: EscapingModel -->
<a id='snippet-EscapingModel'></a>
```cs
[ParchmentBindable]
public partial class FeedbackModel
{
    public required string Author;

    // Whatever the reviewer typed. Text, whether or not it happens to read as markdown.
    public required string Comment;

    // Written by the template's authors rather than by a reviewer, so it is markup.
    [Markdown]
    public required string Verdict;
}
```
<sup><a href='/src/Parchment.Tests/Markdown/EscapingTests.cs#L18-L33' title='Snippet source file'>snippet source</a> | <a href='#snippet-EscapingModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Render:

<!-- snippet: EscapingUsage -->
<a id='snippet-EscapingUsage'></a>
```cs
await store.Render(
    new FeedbackModel
    {
        Author = "A. Okafor",
        Comment = "Ship it | but **check** the totals\nand the delivery dates",
        Verdict = "**Approved** with conditions"
    },
    stream);
```
<sup><a href='/src/Parchment.Tests/Markdown/EscapingTests.cs#L58-L69' title='Snippet source file'>snippet source</a> | <a href='#snippet-EscapingUsage' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The rendered docx:

![Escaped bound values](/src/Parchment.Tests/Markdown/EscapingTests.Documented.verified.png)

Four things to read off it. The `|` stayed inside the Comment cell rather than opening a third column. `**check**` printed as the reviewer typed it instead of turning bold. The `\n` became a real line break, inside the cell. And `Verdict` — annotated `[Markdown]` — rendered its `**Approved**` bold, because the annotation is the claim that the value is markup.

The same holds for syntax that is read from the shape of a line rather than from a character. A value that opens with spaces or a tab keeps them as the whitespace they are instead of becoming an indented code block, matching the docx flow, and a value that reads `[TOC]` or `[SECTION]` prints that text: a [table of contents](#table-of-contents) or a [section break](#page-orientation) comes from a marker the template spells, or from a value declared as markup in one of the ways below.

Escaping is an **output** concern only. Conditions, filter inputs and loop sources see exactly what the model holds, so `{% if Title == "a|b" %}` still matches.

Three ways to say a value *is* markup — one per site, and two that say it once at the model:

| | |
|---|---|
| `{{ Value \| markdown }}` / `{{ Value \| html }}` | States what the value is at the site that renders it, and it is parsed as that. See [Markdown filter](#markdown-filter) and [Html filter](#html-filter). |
| `{{ Value \| raw }}` | Liquid's own filter. Says only "stop encoding", leaving what the value turns out to be up to Markdig — which for HTML is not the same as converting it. See [`raw` filter](#raw-filter). |
| `[Markdown]` / `[Html]` / `[StringSyntax]` on the member | Read in both flows. The token is rewritten to carry the matching filter at registration, so the annotation is the single place the format is declared. See [Html and Markdown properties](#html-and-markdown-properties). |
| A `MarkdownToken` / `HtmlToken` member | The type is the claim. Declare it as `TokenValue` instead when the format varies per render — plain text one time, markup the next. See [Markdown property](#markdown-property) and [Html property](#html-property). |

An annotated member reached by a token carrying anything else — a filter, an expression — is escaped like any other value: what the token renders is that filter's output, not the member the annotation describes. This is the rule the docx flow states as [`PARCH010`](#parch010--html--markdown-token-with-filters-or-complex-expression).

`escape_xml`, `bullet_list` and `numbered_list` handle it themselves — the list filters escape each item while keeping their own markers, so an item reading `1. First` is an item and not a nested list.

Quotes and dashes are deliberately *not* escaped, so [smarty pants](#smarty-pants) still applies to bound text. Values landing inside a code span or fence are the one place escaping cannot help: backslash escapes are not processed there, so the escape prints.

A url written in the template with a bound tail — `https://example.com/orders/{{ Id }}`, bare or as `<https://example.com/orders/{{ Id }}>` — is the other place escapes are read verbatim, and there they are removed again, so the link's text and target carry the value as it is. The value is still not syntax: the link ends where a url typed out in full would end — at a space, a `<` or a line break, and before trailing punctuation such as a final `.` — and whatever follows is escaped text. A `file:` url is the exception, left exactly as written because a backslash is a path separator there.

Emphasis written around a token goes with a blank value. Markdown has no empty emphasis — `****` prints as four asterisks, and alone on a line it is a horizontal rule — so when the value between the delimiters is null, empty or only spaces, `**{{ Name }}**`, `_{{ Name }}_`, `~~{{ Name }}~~` and `` `{{ Name }}` `` leave what the bare token would: nothing. Only delimiters directly around a token are affected; empty emphasis typed into the template, or arriving in a value that is markdown source, prints as written.

The docx flow needs none of this. It substitutes into Word runs rather than into source, so a value there was always the text it is.

#### Line breaks

A newline in a bound value is a line break in the document, in both flows — the `\n` in `Comment` above is why the rendered cell reads across two lines rather than running on. `\r\n` is one break, not two.

The break stays *inside* the host paragraph — a blank line in a value does not start a new one. A new paragraph would leave the value's own style behind and orphan any `{.Style}` attached to the token's paragraph, so multi-line content keeps the formatting the template gave it.

A value passed through [`escape_xml`](#escape_xml-filter) gets the same break, so the rule also holds for one written into an HTML block.

Editable fields are the exception: their values round-trip back out through extraction, so a newline in one stays a newline in the text rather than becoming a break.


### Supported Markdig extensions

#### [Emphasis extras](https://github.com/xoofx/markdig/blob/main/src/Markdig.Tests/Specs/EmphasisExtraSpecs.md)

Extended emphasis syntax beyond standard bold/italic:

```markdown
~~strikethrough~~
~subscript~
^superscript^
++underline++
==highlight==
```

Standard `*italic*`, `**bold**`, and `_italic_` work as usual.

#### [Pipe tables](https://github.com/xoofx/markdig/blob/main/src/Markdig.Tests/Specs/PipeTableSpecs.md)

```markdown
| A | B |
|---|---|
| 1 | 2 |
| 3 | 4 |
```

Header cells are bold and centered, and the header row carries `<w:tblHeader/>` so it repeats on every page a table spans. Rendered output:

![Pipe table output](/src/Parchment.Tests/Markdown/Renderers/TableRendererTests.PipeTableEmitsTableWithGridRowsAndHeaderFormatting.verified.png)

Column alignment markers in the header separator row (`:---`, `:---:`, `---:`) are honored for both header and body cells:

```markdown
| Left | Center | Right | Default |
|:-----|:------:|------:|---------|
| a    | b      | c     | d       |
| e    | f      | g     | h       |
```

Columns with no alignment marker fall back to the defaults (header centered, body left). Rendered output:

![Aligned pipe table output](/src/Parchment.Tests/Markdown/Renderers/TableRendererTests.PipeTableHonorsColumnAlignment.verified.png)

The number of dashes in each separator cell determines the column's relative width. The table uses fixed layout and each `gridCol` / cell gets an explicit width proportional to its dash count:

```markdown
| Name | Description           | Count |
|------|--------------------|------|
| A    | Short                 | 1     |
| BB   | A longer description  | 22    |
```

Dash counts 6 / 20 / 6 yield widths in the same ratio (18.75% / 62.5% / 18.75%). Rendered output:

![Pipe table column widths](/src/Parchment.Tests/Markdown/Renderers/TableRendererTests.PipeTableHonorsColumnWidthsFromDashCounts.verified.png)

Behaviour notes:

- If the `|` characters in the header, separator, and body rows all line up at the same column positions, dash counts are treated as readability padding and ignored — the table sizes naturally. Custom widths are inferred only when the separator dashes intentionally break that alignment. The two snippets below illustrate the distinction:

  ```markdown
  | Left | Center | Right | Default |    ← pipes align across all rows ⇒ uniform widths
  |:-----|:------:|------:|---------|
  | a    | b      | c     | d       |
  ```

  ```markdown
  | Name | Description           | Count |    ← separator pipes shift ⇒ widths apply
  |------|--------------------|------|
  | A    | Short                 | 1     |
  ```

- When all column widths are equal (uniform separators like `|---|---|`), no explicit widths are emitted and the table is left on Word's default autofit, which sizes each column to its content rather than distributing evenly. Uniform separators are the conventional way to write a separator row rather than a request for equal columns, so they are read as "no opinion on widths". The consequence is that equal columns cannot currently be stated at all — equal dash counts are indistinguishable from the conventional separator, so relative widths are the only thing dash counts can express.
- Tables nested in blockquotes or list items are auto-sized to fit their indented container, so the explicit dxa column widths are skipped regardless of dash counts.
- Word holds at most 63 columns in a table and does not open a document with a wider one, so a pipe or grid table that is wider than that at its widest row fails the render with a `ParchmentRenderException` naming both counts.

#### [Grid tables](https://github.com/xoofx/markdig/blob/main/src/Markdig.Tests/Specs/GridTableSpecs.md)

Grid tables use `+---+` borders and `+===+` to separate the header row:

```markdown
+---+---+
| A | B |
+===+===+
| 1 | 2 |
+---+---+
| 3 | 4 |
+---+---+
```

A cell spanning several columns emits `<w:gridSpan>` and takes the combined width of the columns it covers. Row spanning (`vMerge`) is not supported.

Rendered output:

![Grid table output](/src/Parchment.Tests/Markdown/Renderers/TableRendererTests.GridTableEmitsTableWithCorrectStructure.verified.png)

#### [Auto links](https://github.com/xoofx/markdig/blob/main/src/Markdig.Tests/Specs/AutoLinks.md)

Bare URLs are automatically converted to hyperlinks with the `Hyperlink` character style. A URL is recognised by how it starts: `http://`, `https://`, `ftp://`, `mailto:`, `tel:` or `www.`. An email address on its own is not one, so it takes the `mailto:` prefix, which is left out of the link text, or angle brackets:

```markdown
Visit https://example.com or email mailto:user@example.com or <user@example.com>
```

A token can supply the tail of a bare URL (`https://example.com/orders/{{ Id }}`), but not its host or the address after `mailto:` — those stay text. Use an inline link for them: `[{{ Email }}](mailto:{{ Email }})`.

#### [List extras](https://github.com/xoofx/markdig/blob/main/src/Markdig.Tests/Specs/ListExtraSpecs.md)

Alpha and roman numeral list markers beyond standard `1.` numbering:

```markdown
a. lower alpha
b. items

A. upper alpha
B. items

i. lower roman
ii. items

I. upper roman
II. items
```

Each format produces the corresponding Word numbering definition. Rendered output (lower alpha):

![Lower alpha list output](/src/Parchment.Tests/Markdown/Renderers/ListBlockRendererTests.LowerAlphaListUsesLowerLetterFormat.verified.png)

#### [Smarty pants](https://github.com/xoofx/markdig/blob/main/src/Markdig.Tests/Specs/SmartyPantsSpecs.md)

ASCII quotes and dashes are replaced with typographic equivalents:

| Input | Output |
|---|---|
| `'text'` | \u2018text\u2019 (curly single quotes) |
| `"text"` | \u201Ctext\u201D (curly double quotes) |
| `<<text>>` | \u00ABtext\u00BB (angle quotes) |
| `--` | \u2013 (en-dash) |
| `---` | \u2014 (em-dash) |
| `...` | \u2026 (ellipsis) |

### Tabs

A tab character in markdown text renders as a real Word tab (`<w:tab/>`), landing on the paragraph style's tab stops:

```markdown
A	SUBMISSIONS WITHIN AUTHORITY
B	SECOND ITEM
```

A tab left inside `<w:t>` is not a Word tab — Word renders the raw character as ordinary whitespace — so the tab is emitted as its own element beside the text.

Two things markdown does with tabs elsewhere still apply, since they happen before rendering: a **leading** tab is indentation (four spaces, or a code block), and a **trailing** tab is trimmed with the rest of the line's trailing whitespace. A tab between text is the one that survives to become a Word tab. HTML has no equivalent — a tab in html source folds to a space, per html's own rules — so markdown text is the way to ask for one.


#### [Generic attributes](https://github.com/xoofx/markdig/blob/main/src/Markdig.Tests/Specs/GenericAttributesSpecs.md)

Attach a Word style with `{.StyleName}` syntax. The first class attribute wins, and what it becomes depends on what it is attached to — a paragraph style, a character style, or a table style. The name is not checked against the style source, since Word also resolves latent built-in styles that never appear in `styles.xml`.

An id (`{#intro}`) becomes a Word bookmark — see [Bookmarks and internal links](#bookmarks-and-internal-links). The rest of what the syntax can carry has nowhere to map and is ignored: key=value properties (`{.Caption width=400}`, other than `levels` on a [`[TOC]`](#table-of-contents) and the page setup attributes on a [`[SECTION]`](#page-orientation)), and any class after the first (`{.Caption .Muted}` applies `Caption`). Markdown written for both html and Word therefore renders under Word rather than being rejected.

Headings and paragraphs take the style as their `ParagraphStyleId`:

```markdown
## Section heading {.MyCustomHeading}

Some intro paragraph. {.IntroBlock}
```

Emphasis takes it as a character style (`RunStyle`), alongside the emphasis itself:

```markdown
**Important** {.LeadIn} — the rest of the sentence.
```

Emphasis is the only inline markdown that can carry a style, so it is the only one that can be given a character style this way — and it applies its own bold or italic alongside. To style a run of text without that, use `<span class="...">`:

```markdown
Delivery Goal <span class="Heading3-lightChar">[Required]</span>
```

The class becomes the `RunStyle` for every run the span encloses, nested spans resolve innermost-first, and a span with no class styles nothing. A run takes one character style, so where several apply to the same text the one on emphasis wins, then a span's class, then one on inline code, then the link's (`Hyperlink` unless the link names its own) — whichever of them encloses the other. Only the class is read: an inline `style` attribute is ignored here, unlike a span inside an html *block*, which [OfficeOpenXml.Html](https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/Html.md) renders in full.

A list takes it on its own line, and it applies to every item. A style on an individual item wins over one on the list. Without either, items keep the built-in `ListParagraph`:

```markdown
{.ChecklistItem}
- applies to both items
- and this one

- plain item
- styled item{.Highlight}
```

A table takes it as its `TableStyle` (`tblStyle`), and it must lead the table on its own line — a trailing attribute directly after the last row stops the table parsing, and one after a blank line binds to nothing:

```markdown
{.BrandTable}
| Name | Status |
|------|--------|
| A    | Ready  |
```

**Direct formatting stands down for a styled table.** Word lets direct formatting beat a table style, so an unstyled markdown table's default borders, cell margins, and bold-centred header would silently override the style. When `{.StyleName}` is present none of them are emitted, leaving the style in full control — including its own header formatting via conditional `firstRow`. The header row still repeats across pages. Without a style the defaults are unchanged.

An explicit column alignment (`|:-:|`, `|--:|`) is the exception, and still applies to a styled table. Those defaults are formatting the renderer supplies on the author's behalf; an alignment is the author asking for one directly, so a style does not override it. The header's *implicit* centring — which nothing in the markdown asked for — does stand down.

Quotes, code blocks, inline code and links each override the built-in style they would otherwise get — `Quote`, `Code` and `Hyperlink`. A quote takes it on the line above and it applies to every line; one written at the end of a quoted line applies to that line alone and wins over the block's. A code fence takes it in the info string, after any language:

```markdown
{.PullQuote}
> Applies to the whole quote.
> This line overrides it. {.Attribution}

``` {.Snippet}
fenced code
```

Use `code`{.Mono} for inline code, and [a link](https://example.com){.Reference}.
```

A fence's language is not a style: ```` ```csharp ```` keeps `Code`, because Markdig turns the info string into a `language-csharp` class that nobody wrote.

Three places accept the syntax but cannot receive it, because markdown binds the attribute elsewhere: on a thematic break and after a table row it lands on a paragraph, on a table cell it lands on the whole table, and an html block takes none at all. Style the table itself, or the paragraph, instead.


### Bookmarks and internal links

An id on a heading or paragraph becomes a Word bookmark wrapping that text, and a link whose target starts with `#` points at it — a real internal link, not a url:

```markdown
# Summary {#summary}

Detail that refers back to the [summary](#summary).
```

A bookmark name is far more restricted than an html id: it must start with a letter or underscore, may then carry only letters, digits and underscores, and stops at 40 characters. Rather than reject an id that html would accept, anything else is folded to an underscore and the name truncated — `{#my-id}` becomes `my_id`, `{#9lives}` becomes `_9lives`. A link target is folded by the same rules, so `[jump](#my-id)` still resolves. Markdown carrying ids for html therefore keeps working under Word. Two ids that fold to the same name, or differ only by case, which Word ignores, stay separate bookmarks: the later one takes a numeric suffix (`{#my-id}` then `{#my_id}` gives `my_id` and `my_id_2`), and each link reaches the heading whose id it was written with. When the same id is written twice, or sits on a heading inside a loop, the first occurrence keeps it, as in html, and the later ones get no bookmark. A link to an id that nothing carries is still written, and does nothing when clicked.

An id and a style can sit on the same block: `Text {#note}{.BOXText}`.

Any other link target has to be an absolute url (`https://…`, `mailto:…`, `file:///…`) to become a hyperlink. A relative target (`page.html`, `/docs/page`) has nothing to be relative to in a generated document, and a target that is not a url at all, which a bound value can easily be, cannot be linked. Both are written as the link text followed by the target in parentheses — `text (page.html)` — which is also what an `<a href>` in `[Html]` content becomes. Text that already is the target is not repeated.

A link with **no text** and a `#` target becomes a page reference instead — the page the bookmark lands on, which only Word can compute:

```markdown
| Section | Page |
| --- | --- |
| [Summary](#summary) | [](#summary) |
```

Word fills the number in when it updates the field (see below).


### Table of contents

A paragraph whose entire content is `[TOC]` becomes a Word table-of-contents field:

```markdown
Contents {.TOCHeading}

[TOC]{levels=1}
```

`levels` sets the heading depth to include — `1` lists Heading1 only, and the default is Word's own 3. A style attribute applies to the field's paragraph.

`[TOC]` is the spelling several markdown dialects already use, and markdown itself does nothing with it: with no `(url)` or `[label]` after it, it is the literal text `[TOC]`. So a template that also renders to html degrades to showing the marker rather than breaking, and `[TOC](https://example.com)` is still an ordinary link. Only a paragraph that is *nothing but* the marker is a request for the field.

**Fields carry instructions, not answers.** A table of contents and a page reference both depend on where content lands on a page, which is a product of layout — so by default the rendered docx holds the field, and Word computes the value. Both are emitted dirty, so Word builds the table of contents when the document opens and offers to refresh page references. Until then a placeholder shows in their place, which is what a reader that does not update fields will display.

To fill them in instead, see [Resolving page numbers](#resolving-page-numbers).


### Page orientation

A paragraph whose entire content is `[SECTION]` becomes a Word section break, so a document can turn a page sideways for the content that needs it and turn back afterwards:

```markdown
Portrait to begin with.

[SECTION]{orientation=landscape}

A wide table belongs here.

[SECTION]{orientation=portrait}

And back to portrait.
```

`orientation` takes `landscape` or `portrait` and is required. The rest of the page setup is optional, all in twips:

| Attribute | Takes | Sets |
|-----------|-------|------|
| `margins` | four values, in the order css writes them | the four page edges |
| `header`  | one value | the distance from the top of the page to the header |
| `footer`  | one value | the distance from the bottom of the page to the footer |

```markdown
[SECTION]{orientation=landscape margins=1134,1418,1134,1418 header=567 footer=567}
```

The two distances are their own attributes rather than a fifth and sixth margin because they measure something else — where the header and footer sit relative to the page edge, not where the text sits — and because a template moving only the text should not have to restate them. They are the setting to reach for when a page edge will not come in any further: a top margin below the distance the header needs is one Word overrides, pushing the text back down to clear it, so shortening the run of the page means moving the header up as well as the margin in.

Each attribute is read on its own, and a value that does not parse is ignored rather than rejected — a typo costs that one setting, not the section break or the settings beside it. Anything a marker does not name keeps what the style source had, the gutter included. `header` and `footer` are measured from the page edge inwards, so a negative one has nothing it could mean and is ignored. A top or bottom margin may legitimately be negative; a left or right margin may not.

A number that parses but cannot be a measurement on a page is rejected rather than ignored, and the render throws a `ParchmentRenderException` naming the attribute and the value: a negative left or right margin, or any value beyond 31680 twips (22 inches, the longest side Word gives a page) in either direction.

Everything else about the page comes from the [style source](#markdown-template): each section is derived from its `<w:sectPr>`, so headers, footers, page borders and paper size carry into all of them rather than being dropped for the two properties the marker named. Page numbering continues across the breaks — only the first section keeps a `w:pgNumType` start, matching what Word writes when a section break is inserted by hand. A template with no style source has no page setup to derive from, and rendering one throws.

A paragraph that arrives already carrying a finished `<w:sectPr>` — one returned by an `OpenXmlToken`, say — is not a marker and is left exactly as written. It ends the section before it and nothing more: the next marker, and the rest of the document, continue from the settings that were in force before it (the previous marker's, or the style source's), and it counts as a section when deciding which one is first and keeps a page number start.

The marker reads as "from here on", which is not how Word stores it: a `<w:sectPr>` inside a paragraph describes the section that *ends* there. That inversion is handled on the way in, so the settings a marker declares apply to what follows it, and the last marker in the template describes the rest of the document.

A break is only written between content, so no section is ever empty and no blank page comes of one: a marker with nothing before it sets up the first section rather than ending an empty one, markers with nothing between them are one break whose settings are read in order exactly as they are with content between them (so the later marker wins whatever both name), and a marker with nothing after it is ignored. Blank lines are not content, and a `[TOC]` is.

A markdown value rendered by a [docx template](#docx-template) — a [`[Markdown]` member](#html-and-markdown-properties), a `MarkdownToken`, or `| markdown` — can hold the marker as well. The template stands in for the style source: each section is derived from the `<w:sectPr>` of the template section the value lands in, and the marker reaches as far as that section's end, where the page setup the template gave the next section takes over again. Only the document body can hold a section break, so a marker in a value rendered into a table cell, a header, a footer, a footnote or an endnote throws `ParchmentRenderException`, as does one in a template whose body has no `<w:sectPr>`.

`[SECTION]` follows `[TOC]` in costing no syntax: with no `(url)` or `[label]` after it, markdown leaves it as the literal text `[SECTION]`, so a template that also renders to html degrades to showing the marker. An `orientation` that is missing or unrecognised is not read as a marker at all and stays that text, which is what makes a typo visible rather than a section break that quietly changes nothing. As with any [generic attribute](#generic-attributes), a marker in a table cell cannot receive one and stays text too.


### Resolving page numbers

Leaving the fields for Word costs the reader a prompt on open, and shows placeholder text until they accept it. Supply a `PageNumbers` resolver and the values are computed as the document is built:

```csharp
var store = new TemplateStore
{
    PageNumbers = new MorphPageNumberResolver()
};
```

`MorphPageNumberResolver` ships in the separate `Parchment.Morph` package and lays the document out with [Morph](https://github.com/Papyrine/Morph). Any other engine can be plugged in by implementing the interface, which is the whole surface — Parchment builds the entries, the styles and the links itself, and asks only where each bookmark landed:

```csharp
public interface IPageNumberResolver
{
    Task<IReadOnlyDictionary<string, int>> Resolve(Stream docx, Cancel cancel);
}
```

With a resolver configured, a `[TOC]` is built out into real entries — one per heading in range, each styled `TOC1`…`TOC9`, linked to its heading and ending in a page number, with a dot leader to the right margin, or to the edge of the cell for a `[TOC]` in a table cell. A heading in a table cell is listed like any other. Headings that carry no `{#id}` are bookmarked automatically, the way Word names its own. Page references get their numbers the same way, and nothing is left marked dirty, so Word opens the document without asking to recalculate anything. The exception is a `[TOC]` with no heading in range: there is nothing to build, so it keeps its placeholder and stays dirty for Word.

**A table of contents changes its own pagination**, which is why the entries are written before anything measures: growing the field from a one-line placeholder to thirty entries pushes every heading below it down a page and would invalidate the numbers already taken. Filling a number into a line that already exists reflows nothing, so one measuring pass is enough.

Two costs are worth knowing. Resolving means laying the document out, so it is a real pass rather than a lookup. And a resolver is only as right as its agreement with Word: an engine that breaks a page one line earlier reports numbers that are wrong and, with nothing left dirty, look authoritative. The fields survive so a reader can still refresh them — but nobody refreshes numbers that look right.


### HTML comments are stripped

HTML comment blocks (`<!-- ... -->`) are dropped during rendering rather than passed through as empty paragraphs. This allows embedding snippet markers, authoring notes, or TODOs in template sources without bleeding visible whitespace into the output docx:

```markdown
# {{ Title }}

<!-- TODO: add executive summary -->
Body text follows the heading.
```

Only standalone comment *blocks* are removed; inline HTML, scripts, styles, and any other HTML constructs render normally via [OfficeOpenXml.Html](https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/Html.md).


## Images

Parchment has no dedicated image binding or attribute. Images flow through one of three paths depending on where the reference lives.


### Static images embedded in the template

Pictures placed directly in the `.docx` template (Word's Insert &rarr; Picture, or pasted in) pass through to the output verbatim. Token scanning only mutates paragraphs that contain liquid tokens; image parts, drawings, and shapes elsewhere in the document are cloned byte-for-byte. Drop a logo into the header in Word, render, the logo comes out — no model wiring needed.


### `<img>` inside HTML and markdown `![alt](url)`

`<img>` tags (in an `[Html]` property, an HTML block inside a markdown template, or inline HTML inside a `[Markdown]` property) and markdown `![alt](url)` syntax both delegate to [OfficeOpenXml.Html](https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/Html.md)'s `ImageResolver`. The same resolution table applies to both:

| `src` / `url` value | Result |
| --- | --- |
| `data:image/...;base64,...` (data URI) | Bytes decoded, embedded as `<w:drawing>` |
| `file:///...` URI | File read from disk, embedded |
| Absolute or CWD-relative file path (e.g. `C:\images\logo.png`, `images/logo.png`) | File read from disk, embedded |
| `http://...` / `https://...` | Fetched synchronously, embedded |
| Path that fails the active `ImagePolicy` (or fails to read) | Falls back to rendering the alt text |

By default, `TemplateStore` exposes `LocalImages = ImagePolicy.AllowAll()` and `WebImages = ImagePolicy.AllowAll()` — Parchment renders developer-bound model content, so locking either down by default would silently break `<img src="C:\...">` and `![](path)` references. If a model carries images from less-trusted sources, override the policies on the store:

<!-- snippet: ImagePolicies -->
<a id='snippet-ImagePolicies'></a>
```cs
var store = new TemplateStore
{
    LocalImages = OfficeOpenXml.Html.ImagePolicy.SafeDirectories("C:/assets/branding"),
    WebImages = OfficeOpenXml.Html.ImagePolicy.Deny()
};
```
<sup><a href='/src/Parchment.Tests/Markdown/MarkdownFlowTests.cs#L1088-L1096' title='Snippet source file'>snippet source</a> | <a href='#snippet-ImagePolicies' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The `ImagePolicy` type is OfficeOpenXml.Html's — `Deny`, `AllowAll`, `SafeDomains(...)`, `SafeDirectories(...)`, `Filter(predicate)`. See [OfficeOpenXml.Html's image-policy docs](https://github.com/Papyrine/OfficeOpenXml/blob/main/docs/Html.md#remote-images) for the full surface.

Determinism holds as long as the bytes at the resolved source don't change between renders. Enabling `WebImages` couples render output to network state — if reproducibility matters, materialize web URLs into the model (or use `ImagePolicy.Deny()` for `WebImages`) before rendering.


### Custom `OpenXmlToken` (programmatic embedding)

For full control — explicit sizing, anchored positioning, charts, anything outside markdown or HTML — return an `OpenXmlToken` from a `TokenValue`-typed model property. The render delegate receives an `IOpenXmlContext` whose `AddImagePart(byte[] bytes, string contentType)` adds an `ImagePart` to the document and returns its relationship ID. The content type selects the part type and has to be one the Open XML SDK has an image part for: `image/png`, `image/jpeg`, `image/gif`, `image/bmp`, `image/tiff`, `image/x-icon`, `image/x-pcx`, `image/jp2`, `image/x-emf`, `image/x-wmf` or `image/svg+xml`. Case and parameters (`image/png; charset=binary`) are ignored and common aliases such as `image/jpg`, `image/x-png` and `image/svg` are accepted; any other type, `image/webp` for example, throws an `ArgumentException`. Build the `<w:drawing>` directly (inline or anchor element, EMU-sized extents, blip ref pointing at the rel-id) and yield it as one of the produced elements.

Use this path when image bytes live in memory (rendered chart, database blob, dynamically generated PNG) and round-tripping through base64 or a temp file would be wasteful.

Model:

<!-- snippet: ImageTokenModel -->
<a id='snippet-ImageTokenModel'></a>
```cs
[ParchmentBindable]
public partial class BrandKit
{
    public required string Title;
    public required OpenXmlToken Logo;
}
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L292-L301' title='Snippet source file'>snippet source</a> | <a href='#snippet-ImageTokenModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Word's `Drawing` element conflicts with the `OfficeOpenXml.Drawing` namespace, so namespace aliases keep the construction code readable:

<!-- snippet: ImageTokenAliases -->
<a id='snippet-ImageTokenAliases'></a>
```cs
using A = OfficeOpenXml.Drawing;
using PIC = OfficeOpenXml.Drawing.Pictures;
using DW = OfficeOpenXml.Drawing.Wordprocessing;
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L1-L5' title='Snippet source file'>snippet source</a> | <a href='#snippet-ImageTokenAliases' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Template content:

<!-- snippet: ImageTokenContent -->
<a id='snippet-ImageTokenContent'></a>
```cs
# {{ Title }}

{{ Logo }}
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L309-L313' title='Snippet source file'>snippet source</a> | <a href='#snippet-ImageTokenContent' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Render — `context.AddImagePart` returns a relationship ID; the rest is standard OpenXML drawing plumbing (extent in EMUs, blip referencing the rel-id, preset shape geometry):

<!-- snippet: ImageTokenRender -->
<a id='snippet-ImageTokenRender'></a>
```cs
var store = new TemplateStore();
store.RegisterDocxTemplate<BrandKit>(template);
await store.Render(
    new BrandKit
    {
        Title = "Brand kit",
        Logo = new(context =>
        {
            var relId = context.AddImagePart(imageBytes, "image/png");

            // Word measures images in EMUs (English Metric Units): 914400 per inch.
            const long widthEmu = 914400L;
            const long heightEmu = 914400L;

            var inline = new DW.Inline(
                new DW.Extent
                {
                    Cx = widthEmu,
                    Cy = heightEmu
                },
                new DW.DocProperties
                {
                    Id = 1U,
                    Name = "Logo"
                },
                new A.Graphic(
                    new A.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties
                                {
                                    Id = 0U,
                                    Name = "logo.png"
                                },
                                new PIC.NonVisualPictureDrawingProperties()),
                            new PIC.BlipFill(
                                new A.Blip
                                {
                                    Embed = relId
                                },
                                new A.Stretch(new A.FillRectangle())),
                            new PIC.ShapeProperties(
                                new A.Transform2D(
                                    new A.Offset
                                    {
                                        X = 0L,
                                        Y = 0L
                                    },
                                    new A.Extents
                                    {
                                        Cx = widthEmu,
                                        Cy = heightEmu
                                    }),
                                new A.PresetGeometry(new A.AdjustValueList())
                                {
                                    Preset = A.ShapeTypeValues.Rectangle
                                })))
                    {
                        Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture"
                    }));

            return [new Paragraph(new Run(new Drawing(inline)))];
        })
    },
    stream);
```
<sup><a href='/src/Parchment.Tests/Docx/TokenOverrideTests.cs#L320-L388' title='Snippet source file'>snippet source</a> | <a href='#snippet-ImageTokenRender' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->


## Document properties

Pass a `WordDocumentProperties` to `Render` or `RenderToFile` to stamp the values Word shows in the File > Info pane and the Advanced Properties dialog. Every member is optional:

<!-- snippet: WordDocumentProperties -->
<a id='snippet-WordDocumentProperties'></a>
```cs
await store.Render(
    model,
    stream,
    new WordDocumentProperties
    {
        Title = "Bill 42",
        Author = "Drafting Office",
        Status = "Final",
        Company = "Papyrine",
        Custom =
        {
            ["BillNumber"] = "42",
            ["Introduced"] = new Date(2026, 3, 1)
        }
    });
```
<sup><a href='/src/Parchment.Tests/DocumentPropertiesTests.cs#L502-L520' title='Snippet source file'>snippet source</a> | <a href='#snippet-WordDocumentProperties' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

Title, Author, Subject, Keywords, Comments, Category, Status and LastModifiedBy map to the core part (`docProps/core.xml`); Company and Manager to the extended part (`docProps/app.xml`); and `Custom` to the user-defined part (`docProps/custom.xml`).

**Every part is merged, never rewritten.** A template usually arrives carrying properties of its own, and replacing a part wholesale drops them silently. Only the values set are touched: an unset member leaves that property as the template had it, a `Custom` entry whose name matches an existing property replaces it, and one that does not is added. Properties the template carries that `Custom` does not name are left alone — to drop one, name it in `RemoveCustom`.

Supported `Custom` value types are `string`, `char`, `bool`, integral and floating-point numbers, `DateTime`, `DateOnly` and `Guid`. Anything else throws a `ParchmentRenderException` naming the property and the type rather than coercing, which would write something like `System.Int32[]` into the property and hide the mistake.

A character XML cannot carry (a control character, an unpaired surrogate) is dropped from every property value and from `Custom` names, the same as from substituted token text.

Numbers and dates are written culture-invariantly, so the current culture's calendar and separators never reach the part. A date property is a UTC instant: a `DateOnly` is written as midnight UTC of that day, a `DateTime` of kind `Utc` or `Unspecified` is written with its clock reading unchanged, and only a `DateTime` of kind `Local` is converted from the machine's time zone to UTC. A `Local` value keeps the instant it names, which makes the output depend on the machine's zone; pass `Utc` or `Unspecified` values where the [determinism](#determinism) guarantee matters.

Set `ClearBuiltIn` where the template's properties are not wanted. It discards them before the values above are applied, so the output starts empty rather than inheriting them:

<!-- snippet: ClearBuiltIn -->
<a id='snippet-ClearBuiltIn'></a>
```cs
var properties = new WordDocumentProperties
{
    ClearBuiltIn = true,
    Title = "Bill 42"
};
```
<sup><a href='/src/Parchment.Tests/DocumentPropertiesTests.cs#L565-L573' title='Snippet source file'>snippet source</a> | <a href='#snippet-ClearBuiltIn' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

A template that a person has edited carries their editing history — `Creator` and `LastModifiedBy` name them, and `Revision` and `LastPrinted` describe work that has nothing to do with the generated document. Clearing covers the core part in full, including the values this type cannot set, plus `Company` and `Manager` on the extended part. User-defined properties are left alone, since those are normally the template's own data rather than metadata about who edited it — use `RemoveCustom` to drop those by name.

`Excelsior` exposes `BookProperties` with much the same shape for workbooks. The two are named apart deliberately, so a project writing both Word and Excel can import both namespaces and name either without an alias.


## Registration-time validation

Registering by hand (`RegisterDocxTemplate<T>(...)`) fully validates the template against `T` at registration — before any render runs. Missing members, block tags targeting non-enumerable properties, or `[ExcelsiorTable]` tokens that break the solo-in-paragraph / plain-member-access rules throw `ParchmentRegistrationException` immediately. On the source-generator path the same rules already ran at compile time as PARCH diagnostics, and the store re-validates when it materializes the embedded definition on the model's first render.

Validation covers loop bodies. A loop variable is bound to the element type of whatever it iterates, so a member reached through it is checked like any other:

```handlebars
{% for portfolio in Portfolios %}{% if portfolio.HasVariations %}…{% endif %}{% endfor %}
```

If `HasVariations` is not a member of the element type, registration throws. Left unchecked this is a silent failure rather than a loud one — liquid resolves the unknown member to nil, the `{% if %}` goes false, and the whole block vanishes from the rendered document with nothing reported.

A collection or a string reaches a template as liquid's own array or string rather than as the CLR object, so the members that bind on one are liquid's: `size`, `first` and `last`, in lower case. `first` and `last` are typed as the element, so `{{ Lines.first.Name }}` is checked like any other path. CLR members such as `Count` and `Length`, and the properties of a model's own collection class, do not bind and are rejected at registration, since `{% if Lines.Count > 0 %}` would otherwise be false for every model; the form that works is `{% if Lines.size > 0 %}`. On a dictionary only `size` is accepted. A loop over a dictionary with string keys binds its variable to the entry, in the dictionary's own order: `{% for kv in Lookup %}{{ kv.Key }}: {{ kv.Value }}{% endfor %}`, with `kv.Value.Name` checked against the value type. `kv[0]` and `kv[1]` read the same two halves.

An enum reaches a template as the text it prints as, so nothing can be read off it and its constants cannot be named. `{{ Status.Final }}` and `{% if Status == Status.Final %}` are rejected at registration, since the first would print nothing and the second would be false for every model. The form that works compares against the text `{{ Status }}` prints: `{% if Status == "Final" %}`.

**Markdown templates only:** identifiers that liquid itself introduces are accepted without being model members: `forloop` inside a loop body, and the targets of `{% assign %}` and `{% capture %}`. Members off those are not checked, since the type is not knowable at registration. The *value* of an `{% assign %}` still is — `{% assign total = NoSuchThing %}` throws. Docx templates support none of the three: they iterate through Parchment's own scope tree rather than liquid's `{% for %}`, so `forloop` is never populated, and `assign` / `capture` are not among the supported block tags (`for`, `endfor`, `if`, `elsif`, `else`, `endif`). Registration says so in both cases rather than rendering a blank.

The other liquid tags a markdown template can hold are walked the same way: the condition and both branches of `{% unless %}`, the value, every `{% when %}` option and every branch of `{% case %}`, the values and the group of `{% cycle %}`, and the body of `{% capture %}` and `{% ifchanged %}`. A variable assigned inside any of them is known after it. A counter is not a variable: liquid keeps `{% increment n %}` and `{% decrement n %}` apart from `{% assign %}`, so a later `{{ n }}` renders blank and is rejected as an unknown member.

`{% tablerow row in Rows %}` is validated as a loop: `row` is bound to the element type for the body, `tablerowloop` is accepted inside it, and the source and the `cols:`, `limit:` and `offset:` arguments are checked against the scope around the tag. Liquid writes the rows as html (`<tr>` and `<td>`) with nothing around them, so the tag belongs inside a raw `<table>` block, where the rows become a Word table. Outside one there is no table for the rows to belong to.

```handlebars
<table>
{% tablerow line in Lines cols: 3 %}{{ line.Name }}{% endtablerow %}
</table>
```

Whitespace control is transparent to validation: `{%- for row in Rows %}` and `{% for row in Rows -%}` behave the same as the plain form. This matters for markdown templates, where `{%-` is often needed to keep a raw-html block free of the blank line that would otherwise end it.


## Source generator (recommended)

The source generator is the recommended way to register templates. Decorate the model class itself with `[ParchmentModel]` and Parchment's source generator (a) finds the template by convention — the `AdditionalFiles` entry named after the type, `Invoice.parchment.docx` or `Invoice.parchment.md`, which the package globs in on its own — (b) validates the template tokens against the model at compile time, and (c) embeds the template into the generated source together with pre-compiled member accessors — Fluid accessors per reachable type, plus the per-template maps for `[ExcelsiorTable]`, `[Html]` / `[Markdown]`, and `IEnumerable<string>` properties.

**Nothing to register, nothing to deploy.** The generated code carries the template's bytes and registers them from a module initializer when the model's assembly loads; a `TemplateStore` picks the definition up on the model's first render. There is no registration call to write, no template file to copy beside the assembly, and no path to resolve at runtime.

**No reflection to read the model.** The generator emits every member accessor and per-template map at compile time, and there is no reflection fallback: a model that never went through the generator is rejected at registration with a pointer to `[ParchmentModel]` / `[ParchmentBindable]`. This matches the modern .NET pattern set by `System.Text.Json`'s `JsonSerializerContext`, EF Core's compiled models, and the regex source generator.

**NativeAOT is not supported, and trimming is not guaranteed.** Generated accessors read the model's values, but three places still work from a runtime `Type`: registration checks each template token against the model's member types through reflection, an `[ExcelsiorTable]` member reaches Excelsior through a generic method constructed at runtime (and Excelsior reflects over the element type for its columns), and `ParchmentExtractor` constructs the `List<T>` or array of an editable collection. Published with `PublishAot`, registration throws `Identifier 'Name' is not a member of 'Letter'` for a member that exists, and an `[ExcelsiorTable]` renders with an empty header row and empty cells. A trimmed publish without AOT (`PublishTrimmed`, `TrimMode=full`) of a generated-registration model, a hand-registered `[ParchmentBindable]` model and an `[ExcelsiorTable]` rendered correctly when measured, with trim warning IL2104 reported for Parchment, Excelsior, Fluid and Parlot — an observation for that one consumer, not a guarantee, and the assembly is not marked `IsTrimmable`. The `TemplateStore` registration and render methods carry `[RequiresUnreferencedCode]` and `[RequiresDynamicCode]`, and `ParchmentExtractor.Extract` carries `[RequiresDynamicCode]`, so a project that publishes trimmed or AOT is warned (IL2026 / IL3050) at each call. A project that does neither sees no warning.

**C# 14 or later.** The generated code is compiled with the project's own `LangVersion`, and is written for C# 14. A project compiled as anything older gets [`PARCH038`](#parch038--c-14-or-later-is-required) on each model and no generated code. Parchment targets `net11.0`, and a project targeting that defaults to C# 14 or later, so this only matters where `LangVersion` is set by hand.

The model must be `partial` — the generator emits the embedded template and its module initializer onto the same class. Both docx and markdown templates are supported — the generator branches on the matched file's extension (`.docx` → docx flow, `.md` → markdown flow):

<!-- snippet: GeneratorDocxModel -->
<a id='snippet-GeneratorDocxModel'></a>
```cs
[ParchmentModel]
public partial class Invoice
{
    public required string Number { get; init; }
    public required Date IssueDate { get; init; }
    public required Date DueDate { get; init; }
    public required Customer Customer { get; init; }
    public required IReadOnlyList<LineItem> Lines { get; init; }
    public required string Currency { get; init; }
    public string? Notes { get; init; }
    public IReadOnlyList<string> Tags { get; init; } = [];

    public decimal Subtotal =>
        Lines.Sum(_ => _.LineTotal);

    public decimal Tax =>
        Math.Round(Subtotal * 0.1m, 2);

    public decimal Total =>
        Subtotal + Tax;
}
```
<sup><a href='/src/ParchmentModel/Invoice.cs#L4-L26' title='Snippet source file'>snippet source</a> | <a href='#snippet-GeneratorDocxModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

and for the markdown flow:

<!-- snippet: GeneratorMarkdownModel -->
<a id='snippet-GeneratorMarkdownModel'></a>
```cs
[ParchmentModel]
public partial class ReportContext
{
    public required Report Report;
}
```
<sup><a href='/src/ParchmentModel/Report.cs#L5-L11' title='Snippet source file'>snippet source</a> | <a href='#snippet-GeneratorMarkdownModel' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

The attribute is applied directly to the binding model — there is no separate marker / "template" class. Models almost always need Parchment-aware code on them anyway (`[Html]` / `[Markdown]` / `[ExcelsiorTable]` annotations, helper properties shaping values for binding), so the `partial` + Parchment-dependency tax is already paid. See `CLAUDE.md` → "Design decisions" for the full rationale.

The runtime `TemplateStore.RegisterDocxTemplate<T>(path)` / `RegisterMarkdownTemplate<T>(markdown)` overloads still exist as an **escape hatch for the template side** — use them when the template isn't known at compile time. The model side always goes through the generator: mark a hand-registered model `[ParchmentBindable]` (see [One template per model](#one-template-per-model)) so its accessors are pre-compiled without binding a template. A model that can't carry the attribute — a third-party or generated type — isn't registrable; wrap it in a thin `partial` model class instead.

With the module initializer in place, rendering needs no setup at all:

<!-- snippet: GeneratorRender -->
<a id='snippet-GeneratorRender'></a>
```cs
// No registration call: the generated module initializer stored each model's embedded
// template when the model assembly loaded, and the store picks it up on first render.
var store = new TemplateStore();

using var invoice = new MemoryStream();
await store.Render(SampleData.Invoice(), invoice);
```
<sup><a href='/src/Parchment.Tests/GeneratedRegistrationTests.cs#L9-L18' title='Snippet source file'>snippet source</a> | <a href='#snippet-GeneratorRender' title='Start of snippet'>anchor</a></sup>
<!-- endSnippet -->

### Declaring templates

Nothing to declare. A template names itself — `Invoice.parchment.docx`, `ReportContext.parchment.md`, `Invoice.parchment.dotx` — and the package globs those names into `AdditionalFiles`, which is the only channel Roslyn offers a generator. Adding a template to a project is adding the file.

The marker is what makes that safe. A glob for `*.md` would sweep up every readme, changelog, and design note in the project; a glob for `*.parchment.md` sweeps up templates. So the name is required, not a shorthand — an unmarked file is not a template however it is named or declared.

Discovery covers the project folder. A template outside it, or under a path the SDK's default excludes cover, still needs an entry, and Parchment ships a `ParchmentTemplate` item type for saying so:

```xml
<ItemGroup>
  <ParchmentTemplate Include="..\Shared\Invoice.parchment.docx" />
</ItemGroup>
```

`ParchmentTemplate` expands to `AdditionalFiles` and nothing else. `<AdditionalFiles>` directly works the same way; the dedicated item type is there so a file listing says what the files are for. Set `EnableDefaultParchmentTemplates` to `false` to take the globs off entirely and declare every template by hand.

A discovered template is an ordinary `ParchmentTemplate` item by the time the project file is read, so `Remove` takes a file or a folder out of discovery — a drafts folder, say, whose templates would otherwise collide with the real ones as [`PARCH020`](#parch020--model-matches-more-than-one-template-file):

```xml
<ItemGroup>
  <ParchmentTemplate Remove="Drafts\**" />
</ItemGroup>
```

The item to remove from is `ParchmentTemplate`, not `AdditionalFiles`: the package copies the templates across only after the project file has been read, so an `<AdditionalFiles Remove="..." />` written there finds nothing to remove.

**A template should carry exactly one item type.** Listing the same file as an `<AdditionalFiles>` entry and also as `<EmbeddedResource>` or `<Content>` satisfies MSBuild, but an IDE that models one build action per file can resolve it to the other identity and hand the generator nothing — surfacing as a [`PARCH004`](#parch004--no-template-found-for-model) that a command-line build cannot reproduce. Since the template is embedded into the generated source, the second item type is never needed. A hand-written second identity is reported as `PARCH100`; the `None` item the SDK's default glob adds to every template is the exception and is left in place: `None` is never handed to the compiler, so it cannot shadow the template, and it is what keeps the file listed in the IDE's solution explorer.

#### How a template is found

There is no path to write. A model named `Invoice` binds the `AdditionalFiles` entry named `Invoice.parchment.docx` or `Invoice.parchment.md`, wherever it sits in the project. No match is [`PARCH004`](#parch004--no-template-found-for-model); more than one — a docx and an md, or namesakes in different folders — is [`PARCH020`](#parch020--model-matches-more-than-one-template-file). An `Invoice.md` with no marker is neither: it is not a candidate, so it cannot bind and cannot collide.

#### How a style document is found

A markdown template's style source is a marked `.dotx`, resolved in order:

1. **`Invoice.parchment.dotx`** — a style document named after the model type, for a template that needs its own look. More than one is [`PARCH021`](#parch021--model-matches-more-than-one-style-document).
2. **`parchment.dotx`** — the nearest one walking up the directory tree from the template. A folder of templates shares one look by placing a single `parchment.dotx` beside them (or in any ancestor folder). The shared document is the marker on its own, with no model name in front of it, which is also what keeps it distinct from the style document of a model actually named `Parchment`.
3. Neither — the markdown renders against a built-in blank document.

The resolved `.dotx` is embedded alongside the markdown and carried through registration as the style source. Docx templates ignore style documents — a docx carries its own styles.

The generator emits the following diagnostics. Unless noted, each applies to both flows.


### `PARCH001` — unknown model member

A `{{ }}` token references a property that doesn't exist on the model type.

```
// Model
public class Letter
{
    public Customer Customer { get; set; }
}

public class Customer
{
    public string Name { get; set; }
}

// Template paragraph — "Missing" does not exist on Customer
{{ Customer.Missing }}
```

A constant of an enum is reported the same way, with a message naming the enum: `{{ Status.Final }}` reads a member off a value that reaches the template as text. See [Registration-time validation](#registration-time-validation).


### `PARCH002` — loop source is not enumerable

A `{% for %}` tag targets a property that doesn't implement `IEnumerable<T>`. Note that `string` is explicitly rejected even though it implements `IEnumerable<char>`.

```
// Model — Customer is not a collection
public class Letter
{
    public Customer Customer { get; set; }
}

// Template paragraphs
{% for item in Customer %}
...
{% endfor %}
```


### `PARCH003` — unsupported block tag

Only `for`/`endfor`/`if`/`elsif`/`else`/`endif` are supported as block tags.

Also raised for a supported tag written in a form liquid does not have. `else`, `endif` and `endfor` take no arguments, so `{% else if Flag %}` is refused instead of being read as a plain `{% else %}`; the liquid spelling is `{% elsif Flag %}`. `{% elseif Flag %}` is refused for the same reason. A markdown template with any of these fails to parse, which is `PARCH006` carrying the same explanation.

```
// Template paragraph — "foobar" is not a recognised tag
{% foobar %}
```

A markdown template accepts liquid's other tags (`assign`, `capture`, `unless`, `case`, `echo` and so on), with two exceptions. `{% render %}` and `{% include %}` load a partial from a file, and a template is a single file with nowhere to load one from. The statements inside `{% liquid %}` do not run; write each statement as its own tag. All three are reported here, and rejected by `RegisterMarkdownTemplate`.


### `PARCH004` — no template found for model

No `AdditionalFiles` entry named after the `[ParchmentModel]` type was found — a model named `Invoice` needs an `Invoice.parchment.docx` or `Invoice.parchment.md`. A file with that name anywhere in the project folder is picked up on its own, so the usual cause is a missing marker: an `Invoice.md` is a markdown file, not a template. Rename it.

**The message lists every template the generator did see**, which is what says whether this is a naming problem or a plumbing one:

```
Model 'Invoice' has no template: nothing is named 'Invoice.parchment.docx' or
'Invoice.parchment.md'. Templates seen: Templates/Order.parchment.docx,
Templates/Reprot.parchment.md. ...
```

Names in that list mean the files arrived and one of them is a near-miss — the typo above is the whole diagnosis. `No templates reached the generator at all.` means no template got through, so renaming will not help; look at the item types and the IDE instead.

A template outside the project folder is never discovered and has to be declared — see [Declaring templates](#declaring-templates):

```xml
<ItemGroup>
  <ParchmentTemplate Include="..\Shared\Invoice.parchment.docx" />
</ItemGroup>
```

**Reported by an IDE while `dotnet build` stays clean?** Then the file is there and the IDE is not seeing it, which happens when the template carries a second item type — see [Declaring templates](#declaring-templates), where the fix is to drop the second item type. A project reload can flip which identity wins, so the error may clear on reload and return later; that, rather than a stale cache, is the tell.

To confirm which side is at fault:

```
dotnet msbuild MyProject.csproj -getItem:AdditionalFiles
```

A correct `FullPath` in that output means the build is right and the IDE's project model is the problem.


### `PARCH005` — block tag shares a paragraph

**Docx only.** Block tags (`{% for %}`, `{% if %}`, etc.) must sit alone in their own paragraph. Mixing a block tag with other text, a `{{ ... }}` token or another block tag in the same paragraph is rejected. Markdown templates are exempt — Fluid parses the whole file as one template, so inline block tags like `Hello {% if x %}World{% endif %}` are legal.

```
// Template paragraphs — "prefix" is on the same line as the for tag
prefix {% for line in Lines %}
{{ line.Description }}
{% endfor %}
```


### `PARCH006` — template file unreadable

The template at the path exists in `<AdditionalFiles>` but couldn't be opened. For docx, typically a corrupt or truncated file, or a zip that is not a Word package. For markdown, this also fires when Fluid fails to parse the file (e.g. an unclosed `{% for %}` block) — the diagnostic message includes the parser error — and for a tag liquid does not allow that Fluid would read anyway: an argument on `{% else %}` or a closing tag (`{% else if X %}`, `{% endif extra %}`), or an empty `{{ }}`. For docx, it also fires for a `{{ ... }}` token Fluid cannot parse, such as method-call syntax (`{{ Name.ToUpper() }}`), and for an empty `{{ }}`; the message carries the reason and the token.

A markdown template's [style document](#how-a-style-document-is-found) is held to the same standard as a docx template: it must be a readable Word package with a main document part. One that is not is reported at the `.dotx` file, once, however many models inherit it.


### `PARCH007` — `[ExcelsiorTable]` token not alone in its block

An `[ExcelsiorTable]` substitution replaces its whole block with a Word table. If the block contains other text, that text would be discarded, so the token must be the only content in it — its own paragraph in a docx template, its own line in a markdown one. Whitespace around the token (spaces, tabs, non-breaking spaces) does not count as content; a second token does.

```
// Model
public class Invoice
{
    [ExcelsiorTable]
    public List<Line> Lines { get; set; }
}

// Template paragraph — "Prefix" shares the paragraph with {{ Lines }}
Prefix {{ Lines }}
```


### `PARCH008` — `[ExcelsiorTable]` token with filters or complex expression

The Excelsior render path walks the CLR model directly and bypasses Fluid evaluation, so filters and complex expressions would be silently ignored. Only plain member-access (`{{ Lines }}` or `{{ Customer.Lines }}`) is allowed. Applies to both flows.

```
// Template paragraph — the | reverse filter would be silently dropped
{{ Lines | reverse }}
```


### `PARCH009` — retired

Previously emitted when an `[Html]` / `[Markdown]` token shared its paragraph with other content. The runtime now splices inline content in place and splits the host paragraph for block-level content, so non-solo tokens are valid. The id is intentionally not reused.


### `PARCH010` — `[Html]` / `[Markdown]` token with filters or complex expression

**Docx only.** Formatted rendering is selected by the property attribute rather than via Fluid, so filter chains are not applied. Use plain member access (`{{ Body }}` or `{{ Customer.Bio }}`). The `[Html]` / `[Markdown]` attributes are ignored in the markdown flow — markdown templates have no concept of structural property substitution.


### `PARCH011` — enclosing type of `[ParchmentModel]` target must be partial

The decorated model is nested inside another type that is not declared `partial`. The generator emits the registration helper as `partial class { ... }` and every enclosing type in the chain must be partial too, otherwise the C# compiler rejects the declaration as conflicting with the user's existing one (CS0260). Make every enclosing type partial:

```cs
public partial class Outer  // <-- partial
{
    [ParchmentModel]
    public partial class Letter
    {
        public Customer Customer { get; set; } = new();
    }
}
```


### `PARCH012` — template missing 'Remove personal information on save' setting

**Docx only. Warning, not error.** The template's `word/settings.xml` does not include the `<w:removePersonalInformation/>` element, which corresponds to Word's "Remove personal information from file properties on save" privacy option. Renders inherit the template's `settings.xml`, so any author / lastModifiedBy / revision metadata on the template propagates to every generated docx. To silence the warning, open the template in Word, go to File → Options → Trust Center → Trust Center Settings → Privacy Options, tick "Remove personal information from file properties on save", and re-save.


### `PARCH013` — `[EditableField]` member has an unsupported type

**Docx only.** Supported types: `string`, `bool`, `DateOnly`, `DateTime`, `DateTimeOffset`, `TimeOnly`, enums, and the numeric primitives / `decimal` — plus nullable variants, except `bool?` (a checkbox cannot represent null). A `[Flags]` enum is rejected: a dropdown selects one item, so a combined value such as `Read | Write` has no item to show or to read back. An enum without the attribute is a dropdown of its named members, including any member that names a combination.

```cs
public partial class Order
{
    [EditableField]
    public List<string> Items { get; set; }   // collections are not editable fields
}
```


### `PARCH014` — `[EditableField]` member has no usable setter

**Docx only.** Extraction writes values back onto the model, so the member needs a public non-init setter (or a non-readonly field). `{ get; }`, `{ get; init; }`, expression-bodied getters, and readonly fields are rejected.


### `PARCH015` — `[EditableField]` combined with a conflicting attribute

**Docx only.** `[Html]` (or `[StringSyntax("html")]`) is supported and selects the [rich-text kind](#rich-text-html). Combining `[EditableField]` with `[ExcelsiorTable]`, `[Markdown]`, or `[StringSyntax("markdown")]` on the same member is rejected — editable round-trip is HTML-only (extraction has no OpenXML-to-Markdown serializer).


### `PARCH016` — `[EditableField]` token with filters or complex expression

**Docx only.** The editable render path is selected by attribute rather than via Fluid, so filter chains would be silently ignored. Use plain member access (`{{ PurchaseOrder }}` or `{{ Customer.Notes }}`). The rule covers every token that renders as a control, including an item member reached through the loop variable of an [editable collection](#editable-collections) loop; a header, a footer or a read-only loop body renders through Fluid and takes filters.

The same id is reported for an `[EditableField]` token placed inside a content control of the template's own that holds a single value: plain text, date picker, drop-down list, combo box, checkbox or picture. The token renders as a content control where it sits, and Word refuses to open a document with a control nested in one of those. Move the token out of the control or make the control rich text; a rich-text control, a hyperlink and a tracked insertion can all hold the token.


### `PARCH017` — `[EditableField]` member referenced more than once in the body

**Docx only.** The dotted path is the content control's tag, and extraction requires tags to be unique. Reference each editable member once in the document body. (A header or footer occurrence is fine — it renders as a plain read-only mirror and doesn't count, and neither does one inside a read-only loop body.) Inside an [editable collection](#editable-collections) loop the same holds per item: each item member may be bound once within the loop. A token typed once into a text box is one reference, although Word stores the box twice.

The same holds for an [editable collection](#editable-collections): the token for an item's editable member may appear once in the loop, and only one loop may hold such tokens. Extraction reads one control per member in a row and one repeating section per collection, so the edits made in a second would be discarded.

```
{% for b in Budgets %}
{{ b.Year }} {{ b.Year }}     ← the same member twice in a row
{% endfor %}

{% for b in Budgets %}
{{ b.Amount }}                ← a second loop binding the collection
{% endfor %}
```

A loop that holds no editable member of the item is not a binding, and neither is a use that is not a loop, such as `{% if Budgets.size > 0 %}`.


### `PARCH018` — `[EditableField]` token inside a loop

**Docx only. Warning, not error.** Loop iterations would stamp one control per iteration and produce duplicate tags, so editable tokens inside `{% for %}` bodies render as plain read-only text instead of editable fields.

```
{% for line in Lines %}
{{ PurchaseOrder }}   ← renders read-only inside the loop
{% endfor %}
```

### `PARCH019` — render attribute on a static member has no effect

**Warning, not error.** The per-template maps that dispatch `[ExcelsiorTable]`, `[Html]`, `[Markdown]` and `[EditableField]` walk instance members only, so the attribute is dropped. The value still binds and renders as plain text, which makes this silent at render time. A markdown template ignores `[EditableField]` on every member, so a static member carrying only that attribute is not reported there.

```cs
public partial class Report
{
    [Html]
    public static string Banner { get; set; }   // renders as plain text, [Html] does nothing
}
```

Make the member non-static, or drop the attribute. See the [static-member caveat](#model-binding-limitations).


### `PARCH020` — model matches more than one template file

More than one `AdditionalFiles` entry is [named after the model type](#how-a-template-is-found) — a docx and an md, or namesakes in different folders. Rather than pick one, the generator says so — silently preferring one would bind the model to a template its author was not looking at.

```
// Model Invoice, with AdditionalFiles
//   Templates/Invoice.parchment.docx
//   Drafts/Invoice.parchment.md
[ParchmentModel]
```

Remove or rename the extras until one file carries the type's name. Dropping the `.parchment` marker is enough — an unmarked file is not a candidate.


### `PARCH021` — model matches more than one style document

More than one `.dotx` `AdditionalFiles` entry is named after the model type — an `Invoice.parchment.dotx` in two folders. A markdown template takes at most one [style document](#how-a-style-document-is-found) — remove or rename the others. (Shared `parchment.dotx` files are exempt: the nearest one up the directory tree wins by design.)


### `PARCH022` — `[EditableField]` collection has an unsupported shape

**Docx only.** An `[EditableField]` collection renders as a repeating section and extraction rebuilds the list from the repeated items, so the element type must be a class with a public parameterless constructor, must carry at least one `[EditableField]` member, and must not itself contain an editable collection (one level only). The rebuilt collection is a `List<T>`, or a `T[]` for an array member, so the member must be declared as `List<T>`, `T[]`, or an interface `List<T>` implements (`IList<T>`, `ICollection<T>`, `IEnumerable<T>`, `IReadOnlyList<T>`, `IReadOnlyCollection<T>`); a `HashSet<T>`, `Collection<T>`, `ObservableCollection<T>`, immutable collection or class deriving from `List<T>` is rejected. The message names which constraint failed.


### `PARCH023` — member carries conflicting format markers

`[Html]` and `[Markdown]` on the same member, or either contradicted by `[StringSyntax]`, is rejected — the markers select the member's rendering, so they have to agree. Pick one.


### `PARCH024` — `[Html]` / `[Markdown]` member reached through a loop variable

The marker selects a member's rendering, and the runtime resolves one by walking the model from its root — which has no way to address the item a loop is currently on. So `{{ item.Body }}` inside `{% for item in Items %}` would render `Body` as text with its markup visible, whatever the member is annotated with — which is why it fails the build rather than reaching the document.

Two alternatives survive the loop, because both carry the format with the value instead of looking it up by path:

- return an [`HtmlToken` or `MarkdownToken`](#token-override-hatches) from the member
- apply [`| html` or `| markdown`](#html-filter) at the token

The annotation still works for a member addressed from the root, including a nested one such as `{{ Bill.Purpose }}`.


### `PARCH025` — format marker on a member already typed as a token

A member typed `HtmlToken` or `MarkdownToken` already declares its rendering, so an `[Html]` / `[Markdown]` / `[StringSyntax]` marker on the same member says it twice — and both are applied. The type turns the value into a placeholder for conversion after the parse, and the marker then converts that placeholder's own text, so the placeholder is what reaches the document.

Drop one. Keep the type, or keep the marker and leave the member a plain `string`. The marker is the better choice when the format never varies, since it leaves the model a plain DTO — see [Html and Markdown properties](#html-and-markdown-properties).

The marker is fine on the *stored* value beside it. Only the member the template binds carries the rendering.


### `PARCH026` — `[ExcelsiorTable]` Configure method not found

`Configure` names a static method on the type declaring the member, and the name resolved to nothing there. The generated registration calls the method directly, so left alone this would fail as a compile error inside a generated file — correct, but pointing at code nobody wrote. Reported on the member that named it instead.

Declare the method beside the member and reference it with `nameof`:

```cs
[ExcelsiorTable(Configure = nameof(ConfigureLines))]
public List<Line> Lines { get; set; } = new();

static void ConfigureLines(WordTableBuilder<Line> builder) =>
    ...
```

The same id is reported when the method exists but the generated code cannot call it. The registration is generated into the model, so it sees a private method of the model and of nothing else. For a member on any other type — a class the model reaches through a property, or a base class — the generator adds a forwarding method to a `partial` part of that type, which needs the type, and every type enclosing it, to be declared `partial`. Where it is not, either make it `partial` or make the method `internal`. A type in another assembly cannot be given a part, so its method has to be accessible from the model's assembly.


### `PARCH027` — loop over an `[EditableField]` collection carries a modifier

**Docx only.** A loop over an [editable collection](#editable-collections) renders as a repeating section, and extraction replaces the whole collection with the rows the document holds. With `limit:`, `offset:` or `reversed` on that loop, the rows rendered would be a window of the collection or its reverse, and that is what extraction would write back.

```
{% for b in Budgets limit:3 %}   ← Budgets is [EditableField]
Year: {{ b.Year }} Amount: {{ b.Amount }}
{% endfor %}
```

Remove the modifier, or drop `[EditableField]` from the member to render it read-only. A loop nested inside another loop already renders read-only, so a modifier there is applied and not reported.


### `PARCH028` — block tags in different containers

**Docx only.** The paragraphs holding the tags of one block — `{% for %}` and `{% endfor %}`, or `{% if %}`, every `{% elsif %}` / `{% else %}`, and `{% endif %}` — must be siblings: in the same table cell, the same text box, or at the same level of the body. A block's content is everything between its tag paragraphs inside that one container, so a tag stranded elsewhere leaves nothing well-defined to repeat or remove.

```
[table row 1, cell]  {% for line in Lines %}
[table row 2, cell]  {{ line.Description }}
[table row 3, cell]  {% endfor %}     ← a different cell from the opening tag
```

Move the tags into one container. To repeat a whole table, put both tags in body paragraphs around it; to repeat content within a cell, put both tags inside that cell. See [Loops](#loops).


### `PARCH029` — format marker on a member that is not a string

An `[Html]` / `[Markdown]` / `[StringSyntax]` marker converts a string, so it belongs on a `string` or `string?` member. On anything else — an `int`, a `decimal?`, an `object`, a class — there is no string to convert, and the member would render as nothing while the rest of the document looked complete.

```cs
[Html]
public int Count { get; set; }   ← not a string
```

Type the member as a `string`, or remove the marker. Reported for docx models, markdown models and `[ParchmentBindable]` types alike. A member typed `HtmlToken` or `MarkdownToken` is [`PARCH025`](#parch025--format-marker-on-a-member-already-typed-as-a-token) instead.

### `PARCH034` — `[ExcelsiorTable]` member is not a collection of rows

`[ExcelsiorTable]` renders one row per element and one column per public property (or field) of the element type, so it needs a member that is an array, a list or another `IEnumerable<T>` of such a type. On anything else there is nothing to tabulate. Before this diagnostic the attribute was dropped without a word and the token printed whatever the plain value prints.

```cs
[ExcelsiorTable]
public Customer Owner { get; set; }        // a single object, not a collection

[ExcelsiorTable]
public List<string> Tags { get; set; }     // strings, numbers and enums have no columns

[ExcelsiorTable]
public Line[,] Grid { get; set; }          // a multi-dimensional array is not an IEnumerable<T>
```

Also reported for a `string`, an untyped `IEnumerable`, and a collection of `object` or `dynamic`. Change the member to a collection of a type with the columns to show, or remove the attribute; a collection of strings renders as a [bullet list](#enumerable-string-properties) without it. A static member is reported as [`PARCH019`](#parch019--render-attribute-on-a-static-member-has-no-effect) only.

### `PARCH037` — filter after a format filter

A filter that turns a value into Word content has to be the last filter of its token. What it hands on is that content rather than text, so a filter placed after it has no text to work on.

In a docx template the filters concerned are `markdown`, `html`, `bullet_list` and `numbered_list`. A filter after one would be handed the content object, and the token would print that object's type name.

```
// Template paragraph — upcase would be handed the rendered markdown, not the text
{{ Notes | markdown | upcase }}
```

In a markdown template it is `html` alone: the value is held aside for conversion, and a filter after it would be handed the placeholder standing in for it. `markdown`, `bullet_list` and `numbered_list` write markdown source there, which is still text, so a filter after one of those is accepted and transforms that source. A header or footer taken from the style source follows the docx rule.

Put the filters that work on the text first, and the format filter last:

```
{{ Notes | upcase | markdown }}
```

The runtime throws `ParchmentRegistrationException` for the same token at registration.

### `PARCH032` — `[EditableField]` member is reached through a struct

**Docx only.** Extraction writes a value back by walking the member path from the model and assigning at the end of it. A struct on that path is copied when it is read, so the assignment would change the copy and the model would keep its old value. The member is rejected where it is declared: in the struct itself, or in a class the struct holds.

```cs
public struct Address
{
    [EditableField]
    public string City { get; set; }   // PARCH032: written through a copy of Address
}

public partial class Order
{
    public Address Address { get; set; }
}
```

Make the struct a class, or drop `[EditableField]` to render the member read-only. A struct as the element type of an editable collection is [`PARCH022`](#parch022--editablefield-collection-has-an-unsupported-shape).

### `PARCH031` — model declaration cannot be registered

The `[ParchmentModel]` or `[ParchmentBindable]` type is declared in a way no generated partial can register, so nothing is emitted for it. The message names which:

 * **Generic**, or nested inside a generic type. A template binds to one closed type, and the module initializer that registers the model cannot sit inside a generic type. Declare a closed, non-generic model and give it the members the template needs.
 * **File-local** (`file partial class`), or nested inside a file-local type. The generated partial lives in another file, where the same name declares a different type. Drop the `file` modifier; `internal` or a `private` nested model keeps the type out of the public surface.

```cs
[ParchmentModel]
public partial class Report<T>  // PARCH031: generic
{
    public T? Value { get; set; }
}
```

See [Nested, generic and file-local models](#nested-generic-and-file-local-models).

### `PARCH035` — block tags are not balanced

**Docx only.** Every `{% for %}` needs its `{% endfor %}` and every `{% if %}` its `{% endif %}`, blocks must nest and not cross, `{% elsif %}` / `{% else %}` belong inside an `{% if %}`, and nothing but `{% endif %}` follows an `{% else %}`. Tags pair within one part: a block opened in a header cannot be closed in the body. The message is the one registration would otherwise throw at run time, and names the first tag that does not fit; the tags after it cannot be paired reliably, so each part is reported once.

```
{% for line in Lines %}
{% if line.Description %}
{{ line.Description }}
{% endfor %}                 ← closes the loop while the if is still open
{% endif %}
```

A markdown template reports the same mistakes through [`PARCH006`](#parch006--template-file-unreadable), with the Fluid parser's wording.

### `PARCH036` — protection is not a defined ProtectionMode value

`[ParchmentModel(Protection = ...)]` was given a value that `ProtectionMode` does not name. The compiler accepts any integer cast to an enum as an attribute argument, so this is legal C# that means nothing:

```cs
[ParchmentModel(Protection = (ProtectionMode)5)]   // <-- neither WhenEditable nor None
public partial class OrderForm
```

Use `ProtectionMode.WhenEditable` (the default) or `ProtectionMode.None`. Reported for docx and markdown templates alike, although a markdown template ignores the setting. See [Protection is cooperative, not security](#protection-is-cooperative-not-security).


### `PARCH038` — C# 14 or later is required

The project is compiled as a C# version older than 14. The code the generator emits is compiled with the project's own `LangVersion`, and is only written for C# 14 and later, so nothing is generated and no other Parchment diagnostic is reported for the model until the version is raised.

```xml
<LangVersion>12</LangVersion>   <!-- too old -->
```

Remove the `LangVersion` setting or set it to `14` or above (`latest` and `preview` qualify). A project with no setting takes the default for its target framework, and a project that can reference Parchment targets `net11.0` or later, which defaults to C# 14 or later. Reported once for each `[ParchmentModel]` and `[ParchmentBindable]` type.


### `PARCH100` — template carries a second item type

**Build warning, raised by MSBuild rather than the generator.** A template listed as an `<AdditionalFiles>` entry is also an `<EmbeddedResource>` or `<Content>` item. The build is unaffected, which is the problem: an IDE that models one build action per file can resolve it to the other identity, hide it from the generator, and report [`PARCH004`](#parch004--no-template-found-for-model) against a csproj entry that is plainly present.

The template is embedded into the generated source, so the second item type serves no purpose — declare the file once, as an `AdditionalFiles` (or `ParchmentTemplate`) entry only.

Suppress with `<NoWarn>$(NoWarn);PARCH100</NoWarn>` if a template genuinely needs both, accepting that the IDE may stop inspecting it.


## Model binding limitations

Parchment binds tokens by reflecting on the model type. Public properties and public fields — both **instance** and **static** — are bindable at every depth, including nested traversal like `{{ Customer.Address.City }}` whether each hop is a property or a field. The source generator's `ShapeBuilder` mirrors the same rules. The following kinds of members are **not** bound — a token referencing them fails registration (`ParchmentRegistrationException`) or compile-time validation (`PARCH001`).

**Static-member caveat**: static members participate in Fluid substitution (`{{ Logo }}` against `public static string Logo`) but **do not** participate in the per-template maps. `[ExcelsiorTable]` on a static collection, `[Html]` / `[Markdown]` on a static string, `[EditableField]` on a static member, and auto-bullet-list dispatch on a static `IEnumerable<string>` are all no-ops — the runtime map walkers and the SG dotted-path walker both skip static members. The value still binds and renders as plain text; only the attribute is dropped. Mark the member instance, or wrap it in an instance computed property, when attribute-driven dispatch is required. A hand-written attribute in this position is reported at compile time, as [`PARCH019`](#parch019--render-attribute-on-a-static-member-has-no-effect); nothing is reported when the template is registered or rendered, and nothing is written to the `ILogger` passed to `TemplateStore`. Auto-bullet-list dispatch is reported by neither, since it is inferred from the member's type rather than written, so a static `IEnumerable<string>` is not evidence of a mistake.

### Interfaces as the binding model

`RegisterDocxTemplate<IFoo>(...)` / `RegisterMarkdownTemplate<IFoo>(...)` is rejected at registration time with a `ParchmentRegistrationException` ("Model type 'IFoo' is an interface. Parchment binds against a concrete type's properties via reflection — register against a class, record, or struct instead."). Reflection on an interface returns only members declared directly on that interface, missing inherited base-interface members. The source-generator path is blocked at the language level — `[ParchmentModel]` is declared with `AttributeUsage(AttributeTargets.Class)`, so applying it to an interface is a CS0592 compile error. Abstract classes **are** supported and work as a polymorphic binding surface: register against the abstract type and pass any concrete subclass to `Render`.

### Nested, generic and file-local models

A model can be nested inside a class, record, struct, record struct or interface, at any depth and with any accessibility — including `private` and `protected` — provided every enclosing type is `partial` ([PARCH011](#parch011--enclosing-type-of-parchmentmodel-target-must-be-partial)). A generic model, a model nested inside a generic type, and a file-local model cannot be registered and are reported as [PARCH031](#parch031--model-declaration-cannot-be-registered).

### A collection as the binding model

A model that is itself a collection — `class Order : List<Line>`, or a class implementing `IEnumerable<T>` or deriving from `Dictionary<K, V>` — binds the members it declares, like any other model: `{{ Name }}` reads `Order.Name`. The model has no name inside a template, so it cannot be a loop source, and neither the members of its collection base (`Count`, `Keys`) nor liquid's `size` / `first` / `last` are available on it; a token naming one fails registration, or compile-time validation with `PARCH001`. Expose the items through a member (`public IEnumerable<Line> Items => this;`) to loop over or measure them. Where the same type is reached as a member or a loop element it is a liquid array: `size`, `first` and `last` bind, it can be looped over, and a token naming a member its class declares fails registration. Fluid would bind that member on a type that is not a list, but every collection is validated the same way, whatever interfaces its type has.

### Default implementations on interfaces

A property declared with a body on an interface — e.g. `interface IDocument { string Title { get; } string Header => $"=== {Title} ==="; }` — is **not** bound on classes that implement the interface unless the class re-declares it as a regular instance property. `typeof(Foo).GetProperties(...)` does not surface interface-default members; they're only reachable via the interface type. The SG-side walker visits `BaseType` but not implemented interfaces, so it behaves the same. Workaround: declare the property on the model class itself.

### C# 14 extension properties

Extension properties compile to static methods on the extension container class, not as instance properties of the target type. `typeof(Customer).GetProperties(...)` does not return them, and `ITypeSymbol.GetMembers()` on the target returns only members declared on the type symbol. Neither the runtime walkers nor `ShapeBuilder` see them. Workaround: declare the property on the model class itself — the model already pays the partial-class / Parchment-reference cost, so helper / computed properties belong there.

### Obsolete and experimental members

The source generator writes an accessor for every bindable member, so the generated file names members the consumer has marked as deprecated or experimental. What happens depends on whether the compiler allows the reference at all:

- **`[Obsolete]` as a warning** (the default): the member stays bindable. The generated file disables `CS0612` and `CS0618` for itself, or the attribute's own `DiagnosticId` when one is set, so a deprecated member does not warn from generated code or break a build that treats warnings as errors. The same applies to a member whose type is obsolete.
- **`[Obsolete(..., error: true)]`**: no reference to the member compiles and the error cannot be suppressed, so the generator leaves it out, along with any member whose type is obsolete as an error. A token naming it is `PARCH001`. Runtime registration without the generator binds by reflection and is unaffected.
- **`[Experimental("ID")]`** on a member, its type, a base class it is inherited from, or the declaring assembly: the member stays bindable and the generated file disables that id.
- **`[RequiresUnreferencedCode]`, `[RequiresDynamicCode]`, `[RequiresAssemblyFiles]`** on a property accessor: the member stays bindable and the generated file disables `IL2026`, `IL3050` or `IL3002`.

The `#pragma warning disable` line is only emitted for a model that has such a member, lists only the ids that model needs, and covers the generated file alone.

### Members of system types

Accessors are generated for the types a model is built from, not for a type in the `System` namespace or one beneath it, so the CLR members of such a type are not bound: `{{ When.Year }}` on a `DateTime`, `{{ Maybe.Value }}` and `{{ Maybe.HasValue }}` on an `int?`, `{{ Pair.Item1 }}` on a tuple. A nullable struct is a `Nullable<T>` as well, so the members of the struct are not reached through it. The value itself binds as usual (`{{ When }}`, `{{ Maybe }}`). The exceptions are liquid's own `size`, `first` and `last` on a string or a collection (see [Registration-time validation](#registration-time-validation)), and `Key` and `Value` on a `KeyValuePair`. Workaround: expose the value as a computed property on the model, such as `public int Year => When.Year;`.

The model has no name of its own inside a template either. Its members are the root identifiers, so `{{ model.Name }}` and `{{ Invoice.Name }}` are unknown members; the form that binds is `{{ Name }}`.


## Benchmarks

``` ini
BenchmarkDotNet v0.15.8, Windows 11 (10.0.26300.10253)
AMD Ryzen 9 5900X 3.70GHz, 1 CPU, 24 logical and 12 physical cores
.NET SDK 11.0.101
  [Host] : .NET 11.0.1 (11.0.1, 11.0.126.57004), X64 RyuJIT x86-64-v3
```


### Registration

| Method | Mean | Allocated |
|---|---|---|
| RegisterFromMemoryStream | 0.18 ms | 161 KB |
| RegisterFromBufferedStream | 0.18 ms | 161 KB |
| RegisterFromFilePath | 0.35 ms | 162 KB |


### Rendering

ItemCount varies the number of loop iterations (line items for docx, findings/actions for markdown).

| Method | ItemCount | Mean | Allocated |
|---|---|---|---|
| DocxTemplate | 3 | 0.13 ms | 139 KB |
| MarkdownTemplate | 3 | 0.32 ms | 233 KB |
| DocxTemplate | 50 | 0.25 ms | 234 KB |
| MarkdownTemplate | 50 | 0.62 ms | 529 KB |
| DocxTemplate | 500 | 1.37 ms | 1,202 KB |
| MarkdownTemplate | 500 | 3.62 ms | 3,225 KB |


### Loops

A pure-loop docx template (`{% for line in Lines %}{{ line.Description }}: {{ line.Quantity }} x {{ line.UnitPrice }}{% endfor %}`) rendered against varying iteration counts.

| Method | LoopItems | Mean | Allocated |
|---|---|---|---|
| RenderLoop | 10 | 0.13 ms | 146 KB |
| RenderLoop | 100 | 0.33 ms | 337 KB |
| RenderLoop | 1000 | 2.53 ms | 2,252 KB |

Run benchmarks with:

```
dotnet run --project src/Parchment.Benchmarks --configuration Release
```


## Determinism

Rendering the same template with the same model produces a byte-identical output. Useful for hash-based caching, dedup, and legal sign-off workflows.

Zip entry timestamps are pinned to a stable date (2020-01-01) rather than taken from the clock. Entries cloned from the registration snapshot keep their stamps through a save, but a part added during the render — the settings part, a numbering part for a list, an image — would otherwise carry the wall-clock time at the zip format's 2-second resolution. Without the pin, byte-identity held only for renders landing inside the same 2-second window, and never across days.

Relationship ids are assigned rather than random: a part or relationship added during registration or render (settings, numbering, document properties, an image from `AddImagePart`, a markdown link) gets a fixed or sequential id that steps past the ids the template already uses. Markdown links to the same target share one relationship. A hyperlink inside `[Html]` content is covered too: OfficeOpenXml.Html assigns its relationship a deterministic id. One exception remains: a hyperlink to a url inside an Excelsior table cell is given a random relationship id by Excelsior, so a document containing one is not byte-identical between renders.

Date tokens do not read the rendering machine's time zone. A bare date token prints the way liquid prints a Ruby `Time`, with its wall clock and offset. A `DateTime` of `Kind` `Unspecified` prints its own wall-clock value at offset zero: `new DateTime(2026, 3, 1, 13, 5, 9)` in `{{ When }}` is `2026-03-01 13:05:09 +0000` on every machine, and `%z` in a `date` filter format reports `+0000`. A `Utc` one prints the same wall clock as `2026-03-01 13:05:09 UTC`. A `DateTimeOffset` prints its own wall clock and offset (`2026-03-01 13:05:09 +0500`), as a bare token and through `date` with a format. A `DateOnly` prints as `2026-03-01`. A string or a unix timestamp handed to the `date` filter is read as UTC. Two inputs remain machine-dependent by nature and fall outside the guarantee: a `DateTime` of `Kind` `Local` is an instant on the machine that built it, so it prints with that machine's offset, bare or through a `date` format; and `"now"` / `"today"` passed to the `date` filter read the machine's clock at render time, in UTC. Convert a `Local` value with `ToUniversalTime()` or `DateTime.SpecifyKind` before binding, and put the render time on the model, where the output has to be reproducible.

[Editable fields](#editable-fields-two-way-binding) preserve the guarantee: content-control and editable-range ids are assigned sequentially in processing order, and document protection is passwordless by design — a password would require a random salt, breaking byte-identical output while adding no real security. A password the template already carries is copied through unchanged, which is equally deterministic.


## Icon

[Parchment](https://thenounproject.com/icon/parchment-6992235/) icon designed by Alum Design from [The Noun Project](https://thenounproject.com).
