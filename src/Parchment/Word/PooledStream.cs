/// <summary>
/// The writable copy of a template that one render works in, over an array borrowed from
/// <see cref="ArrayPool{T}.Shared"/> and handed back on dispose.
/// </summary>
/// <remarks>
/// A MemoryStream cost a render three times the template: a copy of it, sized to fit, and then a
/// buffer of twice that as soon as the save wrote one byte more than the template held. For a
/// template carrying images both land on the large object heap, on every render.
///
/// A borrowed array holds whatever its last user left in it, where a MemoryStream's is zeroed. So
/// every byte that comes inside <see cref="Length"/> without being written is cleared here, or
/// another render's content would end up in this one's output.
///
/// The array belongs to another render as soon as this is disposed, so nothing may keep it. That is
/// why each member checks: a late write fails, rather than corrupting a document elsewhere.
/// </remarks>
sealed class PooledStream : Stream
{
    byte[]? buffer;
    int length;
    int position;

    public PooledStream(ReadOnlySpan<byte> content)
    {
        buffer = ArrayPool<byte>.Shared.Rent(content.Length);
        content.CopyTo(buffer);
        length = content.Length;
    }

    /// <summary>
    /// The content, in place. Valid until the next write or the dispose, whichever is first.
    /// </summary>
    public Span<byte> Written => Buffer.AsSpan(0, length);

    byte[] Buffer
    {
        get
        {
            ObjectDisposedException.ThrowIf(buffer == null, this);
            return buffer;
        }
    }

    public override bool CanRead => buffer != null;

    public override bool CanSeek => buffer != null;

    public override bool CanWrite => buffer != null;

    public override long Length
    {
        get
        {
            _ = Buffer;
            return length;
        }
    }

    public override long Position
    {
        get
        {
            _ = Buffer;
            return position;
        }
        set
        {
            _ = Buffer;
            ArgumentOutOfRangeException.ThrowIfNegative(value);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(value, Array.MaxLength);
            position = (int) value;
        }
    }

    public override long Seek(long offset, SeekOrigin origin)
    {
        var start = origin switch
        {
            SeekOrigin.Begin => 0,
            SeekOrigin.Current => position,
            SeekOrigin.End => length,
            _ => throw new ArgumentException($"Unknown origin: {origin}", nameof(origin))
        };
        var target = start + offset;
        if (target < 0)
        {
            throw new IOException("An attempt was made to move the position before the beginning of the stream.");
        }

        Position = target;
        return target;
    }

    public override void SetLength(long value)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(value);
        Extend(value);
        length = (int) value;
        position = Math.Min(position, length);
    }

    public override int Read(byte[] buffer, int offset, int count)
    {
        ValidateBufferArguments(buffer, offset, count);
        return Read(buffer.AsSpan(offset, count));
    }

    public override int Read(Span<byte> destination)
    {
        var source = Buffer;
        var count = Math.Min(destination.Length, length - position);
        if (count <= 0)
        {
            return 0;
        }

        source.AsSpan(position, count).CopyTo(destination);
        position += count;
        return count;
    }

    public override int ReadByte()
    {
        var source = Buffer;
        if (position >= length)
        {
            return -1;
        }

        return source[position++];
    }

    public override void Write(byte[] buffer, int offset, int count)
    {
        ValidateBufferArguments(buffer, offset, count);
        Write(buffer.AsSpan(offset, count));
    }

    public override void Write(ReadOnlySpan<byte> source)
    {
        var end = (long) position + source.Length;
        // Clears what lies between the end of the content and a position past it, which an empty
        // write brings into the content too, as it does for a MemoryStream. What the write itself
        // covers is not cleared first.
        Extend(position);
        Reserve(end);
        source.CopyTo(Buffer.AsSpan(position));
        position = (int) end;
        length = Math.Max(length, position);
    }

    public override void WriteByte(byte value) =>
        Write([value]);

    public override void Flush()
    {
    }

    /// <remarks>
    /// One write of everything left, as MemoryStream does it, rather than the base class's loop
    /// through a second buffer.
    /// </remarks>
    public override async Task CopyToAsync(Stream destination, int bufferSize, Cancel cancel)
    {
        ValidateCopyToArguments(destination, bufferSize);
        cancel.ThrowIfCancellationRequested();
        var source = Buffer;
        var start = Math.Min(position, length);
        position = length;
        await destination.WriteAsync(source.AsMemory(start, length - start), cancel).ConfigureAwait(false);
    }

    protected override void Dispose(bool disposing)
    {
        if (buffer is { } borrowed)
        {
            // Cleared first: returning an array twice hands it to two renders at once
            buffer = null;
            ArrayPool<byte>.Shared.Return(borrowed);
        }

        base.Dispose(disposing);
    }

    // Brings the content up to the given length, with zeros
    void Extend(long value)
    {
        Reserve(value);
        if (value > length)
        {
            Buffer.AsSpan(length, (int) value - length).Clear();
            length = (int) value;
        }
    }

    void Reserve(long capacity)
    {
        var current = Buffer;
        if (capacity <= current.Length)
        {
            return;
        }

        if (capacity > Array.MaxLength)
        {
            throw new IOException("Stream was too long.");
        }

        var larger = ArrayPool<byte>.Shared.Rent((int) Math.Min(Array.MaxLength, Math.Max(capacity, current.Length * 2L)));
        current.AsSpan(0, length).CopyTo(larger);
        buffer = larger;
        ArrayPool<byte>.Shared.Return(current);
    }
}
