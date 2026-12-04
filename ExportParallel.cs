using System.Runtime.CompilerServices;

namespace DataExportPackage;

/// <summary>Opt-in ordered, bounded parallel transformation of asynchronous records.</summary>
public static class ExportParallel
{
    /// <summary>Transforms up to maxConcurrency records concurrently, emitting results in source order.
    /// Source enumeration is sequential. Selectors must be thread-safe and honor cancellation.</summary>
    public static IAsyncEnumerable<TResult> SelectAsync<TSource, TResult>(
        IAsyncEnumerable<TSource> source, Func<TSource, CancellationToken, ValueTask<TResult>> selector,
        int maxConcurrency = 4, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(selector);
        if (maxConcurrency is < 1 or > 64)
            throw new ArgumentOutOfRangeException(nameof(maxConcurrency));
        return SelectCore(source, selector, maxConcurrency, cancellationToken);
    }

    private static async IAsyncEnumerable<TResult> SelectCore<TSource, TResult>(
        IAsyncEnumerable<TSource> source, Func<TSource, CancellationToken, ValueTask<TResult>> selector,
        int limit, [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        using var stop = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        var token = stop.Token;
        await using var input = source.GetAsyncEnumerator(token);
        var pending = new Queue<Task<TResult>>(limit);
        bool exhausted = false;
        try
        {
            while (true)
            {
                // Refill only when the consumer requests another result. The
                // queue contains both running and completed-but-not-yielded work.
                while (!exhausted && pending.Count < limit)
                {
                    token.ThrowIfCancellationRequested();
                    if (!await input.MoveNextAsync().ConfigureAwait(false))
                    {
                        exhausted = true;
                        break;
                    }
                    token.ThrowIfCancellationRequested();
                    TSource item = input.Current;
                    pending.Enqueue(Task.Run(async () =>
                    {
                        token.ThrowIfCancellationRequested();
                        return await selector(item, token).ConfigureAwait(false);
                    }, token));
                }
                if (pending.Count == 0) yield break;
                // Observe failures in source order, and retain the task until
                // it has been observed even when it fails.
                TResult result = await pending.Peek().ConfigureAwait(false);
                token.ThrowIfCancellationRequested();
                _ = pending.Dequeue();
                yield return result;
            }
        }
        finally
        {
            if (pending.Count != 0 || !exhausted)
            {
                // Cancellation callbacks are trusted code but must not skip
                // draining outstanding tasks or replace the primary failure.
                try { stop.Cancel(); } catch (AggregateException) { }
            }
            while (pending.TryDequeue(out var work))
            {
                try { await work.ConfigureAwait(false); } catch (Exception) { }
            }
        }
    }
}
