using System.Collections.Concurrent;

namespace PhotoOrganizer.Core;

// The owning operation must drain its workers before disposing this gate.
internal sealed class DestinationPathGate : IDisposable
{
    private readonly ConcurrentDictionary<string, Lazy<SemaphoreSlim>> _byPath = new(StringComparer.OrdinalIgnoreCase);

    public SemaphoreSlim ForPath(string path) =>
        _byPath.GetOrAdd(Path.GetFullPath(path), static _ => new Lazy<SemaphoreSlim>(() => new SemaphoreSlim(1, 1))).Value;

    public async ValueTask<Lease> EnterAsync(string path, CancellationToken cancellationToken)
    {
        var gate = ForPath(path);
        await gate.WaitAsync(cancellationToken).ConfigureAwait(false);
        return new Lease(gate);
    }

    internal readonly struct Lease(SemaphoreSlim gate) : IDisposable
    {
        public void Dispose() => gate.Release();
    }

    public void Dispose()
    {
        foreach (var proofLock in _byPath.Values)
        {
            if (proofLock.IsValueCreated)
            {
                proofLock.Value.Dispose();
            }
        }
    }
}
