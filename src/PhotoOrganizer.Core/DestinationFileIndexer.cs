using System.Collections.Concurrent;

namespace PhotoOrganizer.Core;

internal sealed record DestinationFileIndex(
    Dictionary<long, List<string>> FilesBySize,
    IReadOnlyList<string> Errors);

internal static class DestinationFileIndexer
{
    private const long ProgressReportInterval = 500;

    // Directory enumeration is latency-bound on network destinations: every entry
    // costs a metadata round trip, so a purely serial walk idles the connection most
    // of the time. Bounded directory-level parallelism overlaps those round trips.
    // The degree stays small because SMB destinations in this environment have a
    // history of EAGAIN/hangs under high request concurrency.
    private const int DefaultMaxDegreeOfParallelism = 4;

    public static DestinationFileIndex Build(
        string destinationRoot,
        IStorageVolumeProvider? volumeProvider,
        bool requireExistingRoot,
        CancellationToken cancellationToken,
        IProgress<long>? progress = null,
        int? maxDegreeOfParallelism = null)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var parallelism = maxDegreeOfParallelism ?? DefaultMaxDegreeOfParallelism;
        if (parallelism <= 0)
        {
            throw new ArgumentOutOfRangeException(
                nameof(maxDegreeOfParallelism),
                parallelism,
                "The maximum degree of parallelism must be positive.");
        }

        if (string.IsNullOrWhiteSpace(destinationRoot))
        {
            return new DestinationFileIndex(
                [],
                [requireExistingRoot
                    ? "Destination root does not exist or is not a directory."
                    : "Destination root is empty."]);
        }

        if (!PathSafety.TryValidateDirectFilesystemPath(destinationRoot, out var pathError))
        {
            return new DestinationFileIndex(
                [],
                [$"Destination root is not a direct filesystem path: {pathError}"]);
        }

        if (!Directory.Exists(destinationRoot))
        {
            return new DestinationFileIndex(
                [],
                requireExistingRoot
                    ? ["Destination root does not exist or is not a directory."]
                    : []);
        }

        var root = Path.GetFullPath(destinationRoot);
        VolumeTraversalGuard guard;
        try
        {
            guard = VolumeTraversalGuard.Create(root, volumeProvider);
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            return new DestinationFileIndex(
                [],
                [$"Unable to establish destination volume boundary: {ex.Message}"]);
        }

        var workerCount = Math.Min(parallelism, Environment.ProcessorCount);
        var queue = new BlockingCollection<string>(new ConcurrentQueue<string>());
        queue.Add(root, cancellationToken);

        long observedEntries = 0;
        long reportedEntries = 0;
        long pendingDirectories = 1;
        var progressLock = new object();
        var workers = new WorkerResult[workerCount];

        void ReportProgress()
        {
            if (progress is null) return;
            lock (progressLock)
            {
                var observed = Interlocked.Read(ref observedEntries);
                if (observed - reportedEntries >= ProgressReportInterval)
                {
                    reportedEntries = observed;
                    progress.Report(observed);
                }
            }
        }

        void ScanDirectory(string current, WorkerResult worker)
        {
            FileSystemInfo[] entries;
            try
            {
                entries = new DirectoryInfo(current).EnumerateFileSystemInfos().ToArray();
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                worker.Errors.Add($"{current}: {ex.Message}");
                return;
            }

            foreach (var entry in entries)
            {
                cancellationToken.ThrowIfCancellationRequested();

                // Report coarse progress only: a network destination can hold hundreds of
                // thousands of entries and every report crosses to the UI thread.
                Interlocked.Increment(ref observedEntries);
                ReportProgress();

                try
                {
                    var attributes = entry.Attributes;
                    if ((attributes & FileAttributes.ReparsePoint) != 0) continue;

                    if ((attributes & FileAttributes.Directory) != 0)
                    {
                        if ((attributes & FileAttributes.Hidden) != 0 || entry.Name.StartsWith('.')) continue;
                        if (guard.IsNestedMountedVolume(entry.FullName)) continue;
                        Interlocked.Increment(ref pendingDirectories);
                        queue.Add(entry.FullName, cancellationToken);
                        continue;
                    }

                    if (entry is not FileInfo file
                        || file.Length <= 0
                        || file.Name.StartsWith(".partial-", StringComparison.Ordinal)
                        || file.Name.Contains(".partial-", StringComparison.Ordinal))
                    {
                        continue;
                    }

                    if (!worker.FilesBySize.TryGetValue(file.Length, out var candidates))
                    {
                        candidates = [];
                        worker.FilesBySize[file.Length] = candidates;
                    }
                    candidates.Add(file.FullName);
                }
                catch (Exception ex) when (ex is not OperationCanceledException)
                {
                    worker.Errors.Add($"{entry.FullName}: {ex.Message}");
                }
            }
        }

        void RunWorker(int workerIndex)
        {
            var worker = new WorkerResult();
            workers[workerIndex] = worker;

            while (true)
            {
                // A bounded wait lets workers observe termination: pendingDirectories
                // reaches zero only when every queued directory has been dequeued and
                // fully processed, so no new work can appear after that point.
                if (!queue.TryTake(out var current, 50, cancellationToken) || current is null)
                {
                    if (Interlocked.Read(ref pendingDirectories) == 0) return;
                    continue;
                }

                ScanDirectory(current, worker);
                Interlocked.Decrement(ref pendingDirectories);
            }
        }

        var tasks = new Task[workerCount];
        for (var i = 0; i < workerCount; i++)
        {
            var workerIndex = i;
            tasks[i] = Task.Run(() => RunWorker(workerIndex), CancellationToken.None);
        }

        try
        {
            Task.WaitAll(tasks);
        }
        catch (AggregateException ex) when (ex.InnerExceptions.All(e => e is OperationCanceledException))
        {
            throw new OperationCanceledException(cancellationToken);
        }

        // Merge per-worker results. Assignment of directories to workers is
        // nondeterministic, so the merged lists are sorted below to keep the index
        // deterministic regardless of scheduling.
        var filesBySize = new Dictionary<long, List<string>>();
        var errors = new List<string>();
        foreach (var worker in workers)
        {
            errors.AddRange(worker.Errors);
            foreach (var (size, paths) in worker.FilesBySize)
            {
                if (!filesBySize.TryGetValue(size, out var candidates))
                {
                    candidates = [];
                    filesBySize[size] = candidates;
                }
                candidates.AddRange(paths);
            }
        }

        foreach (var candidates in filesBySize.Values)
        {
            candidates.Sort(PathComparer.Instance);
        }
        errors.Sort(StringComparer.Ordinal);

        progress?.Report(Interlocked.Read(ref observedEntries));

        return new DestinationFileIndex(filesBySize, errors);
    }

    private sealed class WorkerResult
    {
        public Dictionary<long, List<string>> FilesBySize { get; } = new();
        public List<string> Errors { get; } = [];
    }
}
