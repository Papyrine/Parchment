static class GeneratorDriver
{
    const string attributeSource =
        """
        namespace Parchment
        {
            [System.AttributeUsage(System.AttributeTargets.Class, AllowMultiple = false, Inherited = false)]
            public sealed class ParchmentModelAttribute : System.Attribute
            {
                public ProtectionMode Protection { get; set; }
            }

            [System.AttributeUsage(System.AttributeTargets.Class, AllowMultiple = false, Inherited = false)]
            public sealed class ParchmentBindableAttribute : System.Attribute
            {
            }

            public enum ProtectionMode
            {
                WhenEditable,
                None
            }

            public sealed class TemplateStore { }

            public abstract class TokenValue
            {
                public static implicit operator TokenValue(string text) => null!;
            }

            // The public members are the real ones: a token type without them would hide a generator
            // that reads members off a token.
            public class HtmlToken : TokenValue
            {
                public HtmlToken(string html) { }

                public string Source { get; } = "";
            }

            public class MarkdownToken : TokenValue
            {
                public MarkdownToken(string markdown) { }

                public string Source { get; } = "";
            }

            public class OpenXmlToken : TokenValue
            {
                public System.Func<object, System.Collections.Generic.IEnumerable<object>> Render { get; } = null!;
            }

            public class MutateToken : TokenValue
            {
                public System.Action<object, object> Apply { get; } = null!;
            }

            [System.AttributeUsage(System.AttributeTargets.Property | System.AttributeTargets.Field)]
            public sealed class ExcelsiorTableAttribute : System.Attribute
            {
                public string? HeadingParagraphStyle { get; set; }

                public string? BodyParagraphStyle { get; set; }

                public string? TableStyle { get; set; }

                public string? Configure { get; set; }
            }

            [System.AttributeUsage(System.AttributeTargets.Property | System.AttributeTargets.Field)]
            public sealed class EditableFieldAttribute : System.Attribute
            {
                public bool MultiLine { get; set; }

                public string? DateFormat { get; set; }
            }
        }
        """;

    public static GeneratorDriverRunResult Run(string userSource, params string[] templateParagraphs)
    {
        var setup = CreateDriver(userSource, templateParagraphs);
        return setup.Driver.RunGenerators(setup.Compilation).GetRunResult();
    }

    // The convention names the template after the model type, plus the .parchment marker, so the
    // default file name is read off the [ParchmentModel] target in the source under test.
    public static DriverSetup CreateDriver(string userSource, params string[] templateParagraphs) =>
        CreateDriverWithDocxes(userSource, new TemplateFile($"{ModelTypeName(userSource)}.parchment.docx", BuildDocx(templateParagraphs)));

    /// <summary>
    /// The name of the first <c>[ParchmentModel]</c>-decorated type in the source under test —
    /// what the convention will look for a template file to match.
    /// </summary>
    public static string ModelTypeName(string userSource)
    {
        var match = Regex.Match(
            userSource,
            @"\[ParchmentModel[^\]]*\]\s*(?:\[[^\]]*\]\s*)*(?:public\s+|internal\s+)*partial\s+(?:record\s+struct|class|record|struct)\s+(\w+)");
        if (!match.Success)
        {
            throw new InvalidOperationException("No [ParchmentModel] partial type found in the source under test.");
        }

        return match.Groups[1].Value;
    }

    public static DriverSetup CreateDriverWithDocxes(
        string userSource,
        params TemplateFile[] docxes) =>
        CreateDriverWithDocxes(userSource, docxes, modelFileName: null);

    /// <summary>
    /// Runs the generator as a real build does — the files under a project directory the compiler
    /// can see — so diagnostic messages carry project-relative paths.
    /// </summary>
    public static GeneratorDriverRunResult RunInProject(
        string userSource,
        params TemplateFile[] files)
    {
        var setup = CreateDriverWithDocxes(
            userSource,
            files,
            modelFileName: "Model.cs",
            withProjectDir: true);
        return setup.Driver.RunGenerators(setup.Compilation).GetRunResult();
    }

    /// <summary>
    /// Strips CR from a markdown template before it is written.
    /// </summary>
    /// <remarks>
    /// A markdown template's text is embedded verbatim into the generated source, newlines escaped,
    /// so a CRLF template produces "\r\n" in the snapshot — as the two literal characters, which
    /// git's eol=lf normalization cannot touch. These templates come from raw string literals in
    /// the test sources, so their newlines are whatever the checkout used, and a working copy that
    /// picked up CRLF would rewrite every markdown snapshot into a form CI can never match.
    /// Normalizing here keeps the snapshots a property of the template rather than of the clone.
    /// </remarks>
    static byte[] NormalizeNewlines(string name, byte[] bytes)
    {
        // Markdown only. A docx is a zip, and stripping bytes out of one would corrupt it.
        if (!name.EndsWith(".md", StringComparison.OrdinalIgnoreCase))
        {
            return bytes;
        }

        return Encoding.UTF8.GetBytes(
            Encoding.UTF8.GetString(bytes).Replace("\r\n", "\n"));
    }

    public static DriverSetup CreateDriverWithDocxes(
        string userSource,
        TemplateFile[] docxes,
        string? modelFileName,
        bool withProjectDir = false,
        bool realParchment = false,
        LanguageVersion languageVersion = LanguageVersion.Default)
    {
        var directory = Path.Combine(Path.GetTempPath(), "parchment-sg-tests", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);

        var texts = ImmutableArray.CreateBuilder<AdditionalText>();
        var paths = ImmutableArray.CreateBuilder<string>();
        foreach (var (name, bytes) in docxes)
        {
            var path = Path.Combine(directory, name);
            // A template may be given a nested path, so its folder has to exist first.
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllBytes(path, NormalizeNewlines(name, bytes));
            texts.Add(new PathAdditionalText(path));
            paths.Add(path);
        }

        // What <LangVersion> becomes: the one set of parse options every tree in the project
        // shares, the generated ones included.
        var parseOptions = new CSharpParseOptions(languageVersion);
        var modelTree = modelFileName == null
            ? CSharpSyntaxTree.ParseText(userSource, parseOptions)
            : CSharpSyntaxTree.ParseText(userSource, parseOptions, path: CreateModelPath(directory, modelFileName));

        // The stand-in attributes and the real assembly declare the same types, so a compilation
        // gets one or the other.
        SyntaxTree[] syntaxTrees = realParchment
            ? [modelTree]
            : [CSharpSyntaxTree.ParseText(attributeSource, parseOptions), modelTree];

        var compilation = CSharpCompilation.Create(
            "GeneratorTest",
            syntaxTrees,
            BuildReferences(realParchment),
            // Nullable context on so `string?` members carry NullableAnnotation.Annotated —
            // ShapeBuilder reads it to decide editable-field nullability.
            new(OutputKind.DynamicallyLinkedLibrary, nullableContextOptions: NullableContextOptions.Enable));

        var additionalTexts = texts.ToImmutable();
        var driver = CSharpGeneratorDriver.Create(
            generators: [new ParchmentTemplateGenerator().AsSourceGenerator()],
            additionalTexts: additionalTexts,
            parseOptions: parseOptions,
            optionsProvider: withProjectDir ? new TestOptionsProvider(directory + Path.DirectorySeparatorChar) : null,
            driverOptions: new(IncrementalGeneratorOutputKind.None, trackIncrementalGeneratorSteps: true));

        return new(driver, compilation, additionalTexts, paths.ToImmutable());
    }

    /// <summary>
    /// Runs the generator and then compiles what it emitted, together with the model, against the
    /// real Parchment, Fluid and Excelsior assemblies. <see cref="Run"/> stops at the generator, so
    /// generated source that does not compile, or that warns, goes unnoticed there.
    /// </summary>
    public static CompileResult Compile(string userSource, params TemplateFile[] files)
    {
        var setup = CreateDriverWithDocxes(userSource, files, modelFileName: null, realParchment: true);
        var driver = setup.Driver.RunGeneratorsAndUpdateCompilation(setup.Compilation, out var output, out _);
        var result = driver.GetRunResult();
        var diagnostics = output.GetDiagnostics()
            .Where(_ => _.Severity >= DiagnosticSeverity.Warning &&
                        IsGenerated(_.Location.SourceTree))
            .ToImmutableArray();
        return new(
            result.Diagnostics,
            diagnostics,
            output,
            string.Join('\n', output.SyntaxTrees.Where(IsGenerated).Select(_ => _.ToString())));
    }

    public static bool IsGenerated(SyntaxTree? tree) =>
        tree != null &&
        tree.FilePath.EndsWith(".g.cs", StringComparison.Ordinal);

    /// <param name="Generator">What the generator itself reported.</param>
    /// <param name="Generated">
    /// What the compiler reported, warnings included, inside the generated files. The model's own
    /// source is left out: declaring a member of a deprecated type warns there by design.
    /// </param>
    /// <param name="Output">The compilation with the generated files added.</param>
    /// <param name="Source">The generated files, concatenated.</param>
    public sealed record CompileResult(
        ImmutableArray<Diagnostic> Generator,
        ImmutableArray<Diagnostic> Generated,
        Compilation Output,
        string Source);

    static string CreateModelPath(string directory, string modelFileName)
    {
        var path = Path.Combine(directory, modelFileName);
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        return path;
    }

    public static byte[] BuildDocxBytes(params string[] paragraphs) => BuildDocx(paragraphs);

    /// <summary>
    /// A docx whose body and default header both carry paragraphs — for validating that
    /// body-scoped editable rules ignore header occurrences (the read-only mirror pattern).
    /// </summary>
    public static byte[] BuildDocxBytesWithHeader(string[] bodyParagraphs, string[] headerParagraphs)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new(new Body());
            var body = mainPart.Document.Body!;

            var headerPart = mainPart.AddNewPart<HeaderPart>("rIdHeader");
            var header = new Header();
            foreach (var text in headerParagraphs)
            {
                header.Append(BuildParagraph(text));
            }

            headerPart.Header = header;

            foreach (var text in bodyParagraphs)
            {
                body.Append(BuildParagraph(text));
            }

            body.Append(
                new SectionProperties(
                    new HeaderReference
                    {
                        Type = HeaderFooterValues.Default,
                        Id = "rIdHeader"
                    }));

            var settingsPart = mainPart.AddNewPart<DocumentSettingsPart>();
            settingsPart.Settings = new(
                new RemovePersonalInformation(),
                new RemoveDateAndTime());
        }

        return stream.ToArray();
    }

    /// <summary>
    /// A docx whose body is the given blocks as-is — for templates where it matters which element
    /// a paragraph sits in (a table cell as opposed to the body).
    /// </summary>
    public static byte[] BuildDocxBytesFromBlocks(params OpenXmlElement[] blocks)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new(new Body(blocks));

            var settingsPart = mainPart.AddNewPart<DocumentSettingsPart>();
            settingsPart.Settings = new(
                new RemovePersonalInformation(),
                new RemoveDateAndTime());
        }

        return stream.ToArray();
    }

    public static Paragraph BuildParagraph(string text) =>
        new(
            new Run(
                new Text(text)
                {
                    Space = SpaceProcessingModeValues.Preserve
                }));

    public static byte[] BuildDocxBytesWithoutPrivacyFlag(params string[] paragraphs) =>
        BuildDocx(paragraphs, removePersonalInformation: false);

    public static AdditionalText RewriteDocx(string path, params string[] paragraphs)
    {
        File.WriteAllBytes(path, BuildDocx(paragraphs));
        return new PathAdditionalText(path);
    }

    /// <summary>
    /// Saves the docx again with a title in its package metadata, which changes its bytes and
    /// nothing else the generator reads from it.
    /// </summary>
    public static AdditionalText ResaveDocxWithTitle(string path, string title)
    {
        using (var doc = WordprocessingDocument.Open(path, true))
        {
            doc.PackageProperties.Title = title;
        }

        return new PathAdditionalText(path);
    }

    public static GeneratorDriverRunResult RunMarkdown(string userSource, string markdown, string? fileName = null)
    {
        var setup = CreateDriverWithFiles(
            userSource,
            new TemplateFile(fileName ?? $"{ModelTypeName(userSource)}.parchment.md", Encoding.UTF8.GetBytes(markdown)));
        return setup.Driver.RunGenerators(setup.Compilation).GetRunResult();
    }

    public static DriverSetup CreateDriverWithFiles(
        string userSource,
        params TemplateFile[] files) =>
        CreateDriverWithDocxes(userSource, files);

    public sealed record DriverSetup(
        CSharpGeneratorDriver Driver,
        CSharpCompilation Compilation,
        ImmutableArray<AdditionalText> AdditionalTexts,
        ImmutableArray<string> DocxPaths)
    {
        public AdditionalText DocxAdditionalText => AdditionalTexts[0];
        public string DocxPath => DocxPaths[0];
    }


    static byte[] BuildDocx(string[] paragraphs, bool removePersonalInformation = true)
    {
        using var stream = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new(new Body());
            var body = mainPart.Document.Body!;
            foreach (var text in paragraphs)
            {
                body.Append(
                    new Paragraph(
                        new Run(new Text(text)
                        {
                            Space = SpaceProcessingModeValues.Preserve
                        })));
            }

            if (removePersonalInformation)
            {
                var settingsPart = mainPart.AddNewPart<DocumentSettingsPart>();
                settingsPart.Settings = new(
                    new RemovePersonalInformation(),
                    new RemoveDateAndTime());
            }
        }

        return stream.ToArray();
    }

    // The assemblies the stand-in sources declare types of. A compilation that uses the stand-ins
    // must not see the real ones as well, or every name is declared twice (CS0436).
    static readonly HashSet<string> stoodInFor = new(StringComparer.OrdinalIgnoreCase)
    {
        "Parchment.dll",
        "Fluid.dll"
    };

    static MetadataReference[] BuildReferences(bool realParchment)
    {
        var tpa = (string?) AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES") ?? "";
        return tpa
            .Split(Path.PathSeparator)
            .Where(_ => !string.IsNullOrEmpty(_))
            .Where(_ => realParchment || !stoodInFor.Contains(Path.GetFileName(_)))
            .Select(MetadataReference (_) => MetadataReference.CreateFromFile(_))
            .ToArray();
    }

    // Stands in for what the SDK writes into the generated editorconfig: the project directory as
    // a compiler-visible property.
    sealed class TestOptionsProvider(string? projectDir) :
        AnalyzerConfigOptionsProvider
    {
        public override AnalyzerConfigOptions GlobalOptions { get; } = new Options(projectDir);

        public override AnalyzerConfigOptions GetOptions(SyntaxTree tree) => new Options(null);

        public override AnalyzerConfigOptions GetOptions(AdditionalText textFile) => new Options(null);

        sealed class Options(string? projectDir) :
            AnalyzerConfigOptions
        {
            public override bool TryGetValue(string key, [NotNullWhen(true)] out string? value)
            {
                if (projectDir != null &&
                    key == "build_property.ProjectDir")
                {
                    value = projectDir;
                    return true;
                }

                value = null;
                return false;
            }
        }
    }

    public sealed class PathAdditionalText(string path) :
        AdditionalText
    {
        public override string Path { get; } = path;

        public override SourceText? GetText(Cancel cancel = default)
        {
            // Mirror Roslyn: text-based AdditionalFiles (.md) are exposed as SourceText so the
            // SG can use the canonical GetText path. Binary files (.docx / .dotx) return null and
            // the SG must read them via Path with stream-based APIs.
            if (Path.EndsWith(".md", StringComparison.OrdinalIgnoreCase))
            {
                return SourceText.From(File.ReadAllText(Path));
            }

            return null;
        }
    }
}
