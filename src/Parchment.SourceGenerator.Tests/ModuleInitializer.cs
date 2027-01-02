public static partial class ModuleInitializer
{
    [ModuleInitializer]
    public static void Init()
    {
        VerifierSettings.AddExtraSettings(_ => _.OmitTrailingIndentSpace = true);
        VerifySourceGenerators.Initialize();
        VerifierSettings.Inline(maxLines: 10, applyMaxLinesToExisting: true);
        VerifierSettings.InitializePlugins();
        // The generator embeds template bytes as base64. The test docxes are rebuilt per run, and an
        // OfficeOpenXml update that changes what it writes would change every one of them, so the
        // literal is scrubbed — what the emission looks like is snapshotted, what the bytes were
        // is asserted by the convention tests within a single run.
        VerifierSettings.AddScrubber(builder =>
        {
            var scrubbed = Base64Literal().Replace(builder.ToString(), "EmbeddedBytes(\"scrubbed\")");
            builder.Clear();
            builder.Append(scrubbed);
        });
    }

    [GeneratedRegex("""EmbeddedBytes\("[A-Za-z0-9+/=]+"\)""")]
    private static partial Regex Base64Literal();
}
