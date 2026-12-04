using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class ParallelMappingTests
{
    private static async IAsyncEnumerable<int> Numbers(int count, Action? read = null, Action? disposed = null)
    {
        try
        {
            for (int i = 0; i < count; i++) { read?.Invoke(); yield return i; await Task.Yield(); }
        }
        finally { disposed?.Invoke(); }
    }

    [Fact]
    public async Task BoundedWindowAndOrderedResults()
    {
        int reads = 0, started = 0;
        var allStarted = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var first = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var later = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var source = ExportParallel.SelectAsync(Numbers(5, () => reads++), async (int n, CancellationToken token) =>
        {
            if (Interlocked.Increment(ref started) == 3) allStarted.TrySetResult();
            if (n == 0) await first.Task.WaitAsync(token);
            else if (n < 3) await later.Task.WaitAsync(token);
            return n * 10;
        }, 3);
        await using var rows = source.GetAsyncEnumerator();
        var move = rows.MoveNextAsync().AsTask();
        try
        {
            await allStarted.Task.WaitAsync(TimeSpan.FromSeconds(10));
            Assert.Equal(3, reads);
            later.SetResult();
            Assert.False(move.IsCompleted);
            first.SetResult();
            Assert.True(await move.WaitAsync(TimeSpan.FromSeconds(10)));
            Assert.Equal(0, rows.Current);
            Assert.Equal(3, reads);
            var results = new List<int> { rows.Current };
            while (await rows.MoveNextAsync()) results.Add(rows.Current);
            Assert.Equal(new[] { 0, 10, 20, 30, 40 }, results);
        }
        finally { first.TrySetResult(); later.TrySetResult(); }
    }

    [Fact]
    public async Task EarlyExitCancelsAndDrainsOutstandingWork()
    {
        bool disposed = false;
        var running = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var stopped = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var source = ExportParallel.SelectAsync(Numbers(10, disposed: () => disposed = true),
            async (int n, CancellationToken token) =>
            {
                if (n == 0) { await running.Task.WaitAsync(token); return n; }
                running.TrySetResult();
                try { await Task.Delay(Timeout.Infinite, token); return n; }
                finally { stopped.TrySetResult(); }
            }, 2);
        await using (var rows = source.GetAsyncEnumerator())
            Assert.True(await rows.MoveNextAsync().AsTask().WaitAsync(TimeSpan.FromSeconds(10)));
        Assert.True(disposed);
        Assert.True(stopped.Task.IsCompletedSuccessfully);
    }

    [Fact]
    public async Task WorkerFailurePreservesSafeFileDestination()
    {
        string dir = Directory.CreateTempSubdirectory().FullName;
        try
        {
            string path = Path.Combine(dir, "out.csv"); File.WriteAllText(path, "old");
            var rows = ExportParallel.SelectAsync(Numbers(5), (int n, CancellationToken _) =>
                n == 2 ? throw new InvalidOperationException("worker") : ValueTask.FromResult(new { Id = n }), 2);
            var error = await Assert.ThrowsAsync<InvalidOperationException>(() =>
                DataExporter.WriteDelimitedFileAsync(rows, path, options: new() { Columns = ["Id"] }));
            Assert.Equal("worker", error.Message);
            Assert.Equal("old", File.ReadAllText(path));
            Assert.Empty(Directory.GetDirectories(dir));
        }
        finally { Directory.Delete(dir, true); }
    }

    [Fact]
    public async Task CancellationAndInvalidLimits()
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => ExportParallel.SelectAsync(Numbers(1), (n, _) => ValueTask.FromResult(n), 0));
        Assert.Throws<ArgumentOutOfRangeException>(() => ExportParallel.SelectAsync(Numbers(1), (n, _) => ValueTask.FromResult(n), 65));
        using var cts = new CancellationTokenSource(); cts.Cancel();
        int calls = 0;
        var source = ExportParallel.SelectAsync(Numbers(1), (n, _) => { calls++; return ValueTask.FromResult(n); }, cancellationToken: cts.Token);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
        { await foreach (var row in source) { } });
        Assert.Equal(0, calls);
    }
}
