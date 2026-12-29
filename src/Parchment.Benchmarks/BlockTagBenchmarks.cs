// A long body of block tags, where every block takes paragraphs out of the document: its tags, the
// branch that was not chosen, the body a loop was expanded from. The time should double with
// Blocks. Taking a paragraph out needs the one before it, which OpenXML has to search for, so the
// order the runner removes them in decides whether that search is short. NestedConditionals grows
// a little faster: the tags of an outer block go after what is in it, so each search starts over.
[Config(typeof(BenchmarkConfig))]
public class BlockTagBenchmarks
{
    TemplateStore conditionals = null!;
    TemplateStore nested = null!;
    TemplateStore loops = null!;
    TemplateStore tables = null!;
    Invoice model = null!;

    [Params(100, 1000, 2000)]
    public int Blocks { get; set; }

    [GlobalSetup]
    public void Setup()
    {
        model = new()
        {
            Number = "INV-001",
            IssueDate = new(2026, 1, 1),
            DueDate = new(2026, 2, 1),
            Currency = "USD",
            Customer = new()
            {
                Name = "Test",
                Email = "t@t",
                Address = "1 Main St"
            },
            Lines =
            [
                new()
                {
                    Description = "Item",
                    Quantity = 1,
                    UnitPrice = 10m
                }
            ]
        };

        conditionals = Register(index =>
        [
            Para(index % 2 == 0 ? "{% if Currency == 'USD' %}" : "{% if Currency == 'EUR' %}"),
            Para("then"),
            Para("{% else %}"),
            Para("otherwise"),
            Para("{% endif %}")
        ]);
        nested = Register(_ =>
        [
            Para("{% if Currency == 'USD' %}"),
            Para("outer"),
            Para("{% if Currency == 'EUR' %}"),
            Para("inner"),
            Para("{% endif %}"),
            Para("{% endif %}")
        ]);
        loops = Register(_ =>
        [
            Para("{% for line in Lines %}"),
            Para("first"),
            Para("second"),
            Para("{% endfor %}")
        ]);
        tables = Register(_ =>
        [
            Para("{% if Currency == 'USD' %}"),
            new Table(new TableRow(new TableCell(Para("cell")))),
            Para("{% endif %}")
        ]);
    }

    [Benchmark]
    public Task Conditionals() =>
        Render(conditionals);

    [Benchmark]
    public Task NestedConditionals() =>
        Render(nested);

    [Benchmark]
    public Task Loops() =>
        Render(loops);

    [Benchmark]
    public Task Tables() =>
        Render(tables);

    async Task Render(TemplateStore store)
    {
        using var output = new MemoryStream();
        await store.Render(model, output);
    }

    TemplateStore Register(Func<int, IEnumerable<OpenXmlElement>> build)
    {
        using var template = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(template, WordprocessingDocumentType.Document))
        {
            var body = new Body();
            foreach (var element in Enumerable.Range(0, Blocks).SelectMany(build))
            {
                body.AppendChild(element);
            }

            doc.AddMainDocumentPart().Document = new(body);
        }

        template.Position = 0;
        var store = new TemplateStore();
        store.RegisterDocxTemplate<Invoice>(template);
        return store;
    }

    static Paragraph Para(string text) =>
        new(
            new Run(
                new Text(text)
                {
                    Space = SpaceProcessingModeValues.Preserve
                }));
}
