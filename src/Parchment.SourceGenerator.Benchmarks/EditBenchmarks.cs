/// <summary>
/// What the generator costs on each edit the IDE makes, over a project of <see cref="ModelCount"/>
/// models, each with its own docx template. Every iteration replaces one file and runs a warm driver,
/// alternating between two versions of the file so that each run follows a real edit.
/// </summary>
[MemoryDiagnoser]
public class EditBenchmarks
{
    [Params(1, 10, 50)]
    public int ModelCount { get; set; }

    // A domain of this many types that every model reaches, besides its own few. The generator
    // walks every type a model reaches, whether or not the template names it.
    [Params(0, 300)]
    public int GraphTypes { get; set; }

    string directory = null!;
    CSharpCompilation compilation = null!;
    GeneratorDriver? driver;

    // Two versions of a file no model reaches, and two of the first model's file: the second adds a
    // property, which changes that model's shape and nothing else
    SyntaxTree[] noise = null!;
    SyntaxTree[] model = null!;
    int version;

    static readonly CSharpParseOptions parseOptions = new(LanguageVersion.Latest);

    static readonly string[] paragraphs =
    [
        "Invoice {{ Number }}",
        "Billed to {{ Customer.Name }} ({{ Customer.Email }})",
        "Issued {{ IssuedOn }}",
        "{% for line in Lines %}",
        "{{ line.Description }}: {{ line.Quantity }} at {{ line.Price }}",
        "{% endfor %}",
        "{% if Paid %}",
        "Paid in full. Thank you, {{ Customer.Name }}.",
        "{% else %}",
        "Payment for invoice {{ Number }} is due within 30 days.",
        "{% endif %}",
        "Notes: {{ Notes }}",
        .. Enumerable.Range(1, 18)
            .Select(_ => $"Clause {_}. The goods remain the property of the seller until paid for in full, and any dispute is settled under the law of the seller's place of business.")
    ];

    [GlobalSetup]
    public void Setup()
    {
        version = 0;
        directory = Path.Combine(Path.GetTempPath(), "parchment-sg-benchmarks", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);

        var templateParagraphs = paragraphs;
        if (GraphTypes > 0)
        {
            templateParagraphs = [.. paragraphs, "Graph: {{ Graph.Name }}, then {{ Graph.Next.Name }}"];
        }

        var template = BuildTemplate(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "WordTemplate.docx")), templateParagraphs);
        var texts = new List<AdditionalText>();
        var trees = new List<SyntaxTree>
        {
            Parse(sharedSource, "Shared.cs")
        };
        if (GraphTypes > 0)
        {
            trees.Add(Parse(GraphSource(GraphTypes), "Graph.cs"));
        }

        for (var index = 0; index < ModelCount; index++)
        {
            var path = Path.Combine(directory, $"Model{index}.parchment.docx");
            File.WriteAllBytes(path, template);
            texts.Add(new FileText(path));
            if (index > 0)
            {
                trees.Add(Parse(ModelSource(index, GraphMember(index)), $"Model{index}.cs"));
            }
        }

        model =
        [
            Parse(ModelSource(0, GraphMember(0)), "Model0.cs"),
            Parse(ModelSource(0, GraphMember(0) + " public string Extra { get; init; } = \"\";"), "Model0.cs")
        ];
        noise =
        [
            Parse(NoiseSource(1), "Noise.cs"),
            Parse(NoiseSource(2), "Noise.cs")
        ];
        trees.Add(model[0]);
        trees.Add(noise[0]);

        compilation = CSharpCompilation.Create(
            "Benchmark",
            trees,
            References(),
            new(OutputKind.DynamicallyLinkedLibrary, nullableContextOptions: NullableContextOptions.Enable));
        driver = CSharpGeneratorDriver
            .Create(
                [new ParchmentTemplateGenerator().AsSourceGenerator()],
                texts,
                parseOptions)
            .RunGenerators(compilation);

        // A template the generator refused would leave Process with nothing to do
        var result = driver.GetRunResult();
        var reported = result.Diagnostics.Where(_ => _.Severity >= DiagnosticSeverity.Warning).ToList();
        if (reported.Count > 0)
        {
            throw new(string.Join(Environment.NewLine, reported));
        }

        if (result.GeneratedTrees.Length < ModelCount)
        {
            throw new($"Expected a file per model, got {result.GeneratedTrees.Length}");
        }
    }

    [GlobalCleanup]
    public void Cleanup()
    {
        driver = null;
        compilation = null!;
        Directory.Delete(directory, true);
        GC.Collect();
        GC.WaitForPendingFinalizers();
    }

    // The edit alone, so the cases below can be read as what the generator adds to it
    [Benchmark]
    public Compilation EditOnly() =>
        Edit(noise);

    // Any edit that leaves every model's shape alone: a method body, another type
    [Benchmark]
    public GeneratorDriver UnrelatedEdit() =>
        driver = driver!.RunGenerators(Edit(noise));

    // A property added to one model, or removed again
    [Benchmark]
    public GeneratorDriver ModelEdit() =>
        driver = driver!.RunGenerators(Edit(model));

    // For scale: what the compiler itself spends on the edited project
    [Benchmark]
    public int CompileDiagnostics() =>
        Edit(noise).GetDiagnostics().Length;

    Compilation Edit(SyntaxTree[] versions)
    {
        var from = versions[version];
        version ^= 1;
        compilation = compilation.ReplaceSyntaxTree(from, versions[version]);
        return compilation;
    }

    SyntaxTree Parse(string source, string name) =>
        CSharpSyntaxTree.ParseText(source, parseOptions, Path.Combine(directory, name));

    static IEnumerable<MetadataReference> References() =>
        ((string) AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!)
        .Split(Path.PathSeparator)
        .Select(_ => MetadataReference.CreateFromFile(_));

    const string sharedSource =
        """
        namespace Bench;

        public class Customer
        {
            public required string Name { get; init; }
            public string? Email { get; init; }
        }

        public class Line
        {
            public required string Description { get; init; }
            public int Quantity { get; init; }
            public decimal Price { get; init; }
        }
        """;

    static string ModelSource(int index, string extra) =>
        $$"""
          using System;
          using System.Collections.Generic;

          namespace Bench;

          [Parchment.ParchmentModel]
          public partial class Model{{index}}
          {
              public required string Number { get; init; }
              public required Customer Customer { get; init; }
              public DateTime IssuedOn { get; init; }
              public string? Notes { get; init; }
              public bool Paid { get; init; }
              public required IReadOnlyList<Line> Lines { get; init; }
              {{extra}}
          }
          """;

    // Models start in different places in the graph, as models of one domain do
    string GraphMember(int index)
    {
        if (GraphTypes == 0)
        {
            return "";
        }

        return $"public required Node{index * 7 % GraphTypes} Graph {{ get; init; }}";
    }

    // Every type reaches the next, so a model reaches all of them wherever it starts, and two
    // others, so the walk meets them out of order
    static string GraphSource(int count)
    {
        var builder = new StringBuilder(
            """
            using System;
            using System.Collections.Generic;

            namespace Bench;

            """);
        for (var index = 0; index < count; index++)
        {
            builder.Append(
                $$"""

                  public class Node{{index}}
                  {
                      public string Name { get; init; } = "";
                      public int Count { get; init; }
                      public decimal Amount { get; init; }
                      public DateTime When { get; init; }
                      public Node{{(index + 1) % count}}? Next { get; init; }
                      public Node{{(index * 7 + 3) % count}}? Related { get; init; }
                      public List<Node{{(index * 13 + 5) % count}}> Items { get; init; } = [];
                  }

                  """);
        }

        return builder.ToString();
    }

    static string NoiseSource(int value) =>
        $$"""
          namespace Bench;

          public static class Noise
          {
              public static int Value() => {{value}};
          }
          """;

    // The Word document's body replaced by the template's paragraphs, keeping its section properties
    static byte[] BuildTemplate(byte[] word, string[] lines)
    {
        using var stream = new MemoryStream();
        stream.Write(word);
        using (var document = WordprocessingDocument.Open(stream, true))
        {
            var body = document.MainDocumentPart!.Document!.Body!;
            foreach (var paragraph in body.Elements<Paragraph>().ToList())
            {
                paragraph.Remove();
            }

            var section = body.GetFirstChild<SectionProperties>();
            foreach (var text in lines)
            {
                var paragraph = new Paragraph(
                    new Run(
                        new Text(text)
                        {
                            Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve
                        }));
                if (section == null)
                {
                    body.Append(paragraph);
                    continue;
                }

                body.InsertBefore(paragraph, section);
            }
        }

        return stream.ToArray();
    }

    sealed class FileText(string path) :
        AdditionalText
    {
        public override string Path { get; } = path;

        public override SourceText GetText(CancellationToken cancel = default) =>
            SourceText.From(File.ReadAllText(Path));
    }
}
