namespace DataExportPackage;

// Single-writer, seekable wrapper around a private empty staging file.
// Bounds logical file length, including writes after seeking and explicit SetLength.
// It does not own the underlying stream.
internal sealed class BoundedOutputStream(Stream inner, long limit) : Stream
{
    private bool exceeded;

    internal void EnsureWithinLimit()
    {
        if (exceeded || inner.Length > limit)
            throw new IOException($"Output byte limit of {limit} exceeded.");
    }

    private void CheckEnd(long position, long count)
    {
        EnsureWithinLimit();
        if (position > limit || count > limit - position)
        {
            exceeded = true;
            throw new IOException($"Output byte limit of {limit} exceeded.");
        }
    }

    public override bool CanRead => inner.CanRead;
    public override bool CanSeek => inner.CanSeek;
    public override bool CanWrite => inner.CanWrite;
    public override long Length => inner.Length;
    public override long Position { get => inner.Position; set => inner.Position = value; }
    public override long Seek(long offset, SeekOrigin origin) => inner.Seek(offset, origin);
    public override int Read(byte[] buffer, int offset, int count) => inner.Read(buffer, offset, count);
    public override int Read(Span<byte> buffer) => inner.Read(buffer);
    public override int ReadByte() => inner.ReadByte();
    public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
        inner.ReadAsync(buffer, offset, count, cancellationToken);
    public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) =>
        inner.ReadAsync(buffer, cancellationToken);
    public override void Flush() => inner.Flush();
    public override Task FlushAsync(CancellationToken cancellationToken) => inner.FlushAsync(cancellationToken);

    public override void SetLength(long value)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(value);
        CheckEnd(0, value);
        inner.SetLength(value);
    }

    public override void Write(byte[] buffer, int offset, int count)
    {
        ArgumentNullException.ThrowIfNull(buffer);
        Write(buffer.AsSpan(offset, count));
    }

    public override void Write(ReadOnlySpan<byte> buffer)
    {
        CheckEnd(inner.Position, buffer.Length);
        inner.Write(buffer);
    }

    public override void WriteByte(byte value)
    {
        CheckEnd(inner.Position, 1);
        inner.WriteByte(value);
    }

    public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(buffer);
        return WriteAsync(buffer.AsMemory(offset, count), cancellationToken).AsTask();
    }

    public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        CheckEnd(inner.Position, buffer.Length);
        return inner.WriteAsync(buffer, cancellationToken);
    }
}
