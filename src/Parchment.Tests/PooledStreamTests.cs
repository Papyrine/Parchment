// ReSharper disable PartialTypeWithSinglePart

public partial class PooledStreamTests
{
    [ParchmentBindable]
    public partial class Model
    {
        public required string Title { get; init; }
    }

    // The package layer was written against MemoryStream, so whatever it does to one has to come
    // out the same here. The pool is filled with dirty arrays first: a MemoryStream's gaps are zero.
    [Test]
    [Arguments(1)]
    [Arguments(2)]
    [Arguments(3)]
    [Arguments(4)]
    public async Task BehavesAsMemoryStream(int seed)
    {
        var random = new Random(seed);
        var content = new byte[random.Next(0, 300)];
        random.NextBytes(content);
        DirtyThePool();

        using var expected = new MemoryStream();
        expected.Write(content);
        expected.Position = 0;
        using var actual = new PooledStream(content);

        for (var i = 0; i < 2000; i++)
        {
            var operation = random.Next(7);
            var size = random.Next(0, 200);
            var results = new[] { expected, (Stream) actual }
                .Select(_ => Apply(_, operation, size, seed + i))
                .ToList();

            await Assert.That(results[1]).IsEqualTo(results[0]);
            await Assert.That(actual.Position).IsEqualTo(expected.Position);
            await Assert.That(actual.Length).IsEqualTo(expected.Length);
            if (!actual.Written.SequenceEqual(expected.GetBuffer().AsSpan(0, (int) expected.Length)))
            {
                Assert.Fail($"Content differs after step {i}, operation {operation}, size {size}");
            }
        }
    }

    static string Apply(Stream stream, int operation, int size, int seed)
    {
        var bytes = new byte[size];
        switch (operation)
        {
            case 0:
                new Random(seed).NextBytes(bytes);
                stream.Write(bytes, 0, size);
                return "";
            case 1:
                new Random(seed).NextBytes(bytes);
                stream.Write(bytes.AsSpan());
                return "";
            case 2:
                stream.WriteByte((byte) size);
                return "";
            case 3:
                return $"{stream.Read(bytes, 0, size)}:{Convert.ToHexString(bytes)}";
            case 4:
                return stream.ReadByte().ToString();
            case 5:
                // Past the end about as often as inside it, so that a write leaves a gap
                return stream.Seek(size * 20, SeekOrigin.Begin).ToString();
            default:
                stream.SetLength(size * 15);
                return "";
        }
    }

    static void DirtyThePool()
    {
        var pool = System.Buffers.ArrayPool<byte>.Shared;
        for (var size = 16; size <= 65536; size *= 2)
        {
            var array = pool.Rent(size);
            Array.Fill(array, (byte) 0xAB);
            pool.Return(array);
        }
    }

    [Test]
    public async Task CopiesWhatIsLeft()
    {
        using var stream = new PooledStream([1, 2, 3, 4]);
        stream.Position = 1;
        using var output = new MemoryStream();
        await stream.CopyToAsync(output);

        await Assert.That(output.ToArray()).IsEquivalentTo(new byte[] { 2, 3, 4 });
        await Assert.That(stream.Position).IsEqualTo(4);
    }

    // The array belongs to another render by now, so a late write has to fail rather than land
    [Test]
    public async Task RefusesUseAfterDispose()
    {
        var stream = new PooledStream([1, 2, 3, 4]);
        stream.Dispose();
        stream.Dispose();

        await Assert.That(stream.CanWrite).IsFalse();
        await Assert.That(() => stream.Write([1], 0, 1)).Throws<ObjectDisposedException>();
        await Assert.That(() => stream.WriteByte(1)).Throws<ObjectDisposedException>();
        await Assert.That(() => stream.SetLength(1)).Throws<ObjectDisposedException>();
        await Assert.That(() => stream.ReadByte()).Throws<ObjectDisposedException>();
        await Assert.That(() => stream.Written.Length).Throws<ObjectDisposedException>();
    }

    // A render used to allocate four times the template: its working copy, a buffer of twice that
    // when the save outgrew it, and what the zip layer reads back to move the entries that follow
    // an edited one. The last is all that is left. The output is Stream.Null, so none of it is the
    // caller's.
    [Test]
    public async Task RenderDoesNotAllocateCopiesOfTheTemplate()
    {
        const int imageSize = 1024 * 1024;
        using var template = BuildWithImage(imageSize);
        var store = new TemplateStore();
        store.RegisterDocxTemplate<Model>(template);
        var model = new Model
        {
            Title = "Annual Report"
        };
        await store.Render(model, Stream.Null);

        // The least of several, as a collection may empty the pool between two of them
        var least = long.MaxValue;
        for (var i = 0; i < 10; i++)
        {
            var before = GC.GetAllocatedBytesForCurrentThread();
            var render = store.Render(model, Stream.Null);
            var allocated = GC.GetAllocatedBytesForCurrentThread() - before;
            // Otherwise part of it ran on another thread, where it was not counted
            await Assert.That(render.IsCompletedSuccessfully).IsTrue();
            least = Math.Min(least, allocated);
        }

        await Assert.That(least).IsLessThan(imageSize * 2L);
    }

    static MemoryStream BuildWithImage(int size)
    {
        // Random, so that it does not compress
        var image = new byte[size];
        new Random(1).NextBytes(image);
        var stream = DocxTemplateBuilder.Build("{{ Title }}");
        using (var doc = WordprocessingDocument.Open(stream, true))
        {
            doc.MainDocumentPart!
                .AddImagePart(ImagePartType.Png)
                .FeedData(new MemoryStream(image));
        }

        stream.Position = 0;
        return stream;
    }
}
