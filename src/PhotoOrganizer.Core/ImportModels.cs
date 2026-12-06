namespace PhotoOrganizer.Core;

public enum ImportSafetyStatus
{
    Ready,
    Copying,
    Verifying,
    SafeToReuse,
    Blocked
}

public enum ImportProgressPhase
{
    Scanning,

    /// <summary>
    /// The destination library is being indexed before copying. This phase has no per-file
    /// progress of its own, so it reports how many entries it has scanned so far.
    /// </summary>
    CheckingDestination,

    Copying,
    Rescanning,
    Verifying
}

public enum ScanFailureReason
{
    InvalidCardRoot,
    MissingMountSessionIdentity,
    MissingPhysicalDeviceIdentity,
    StorageChanged,
    IncompleteScan,
    NoSupportedMedia
}

public sealed record ImportProgress(ImportProgressPhase Phase, int Current, int Total, string Message);

public sealed record ImportScanSession(
    string CardRoot,
    StorageSessionIdentity SourceIdentity,
    IReadOnlyList<string> Files)
{
    /// <summary>
    /// True when CardRoot is the application-owned local staging folder for a directly
    /// connected camera rather than a mounted camera card.
    /// </summary>
    public bool IsAppStaging { get; init; }
}

public sealed record ScanSessionResult(
    ImportSafetyStatus Status,
    ImportScanSession? Session,
    string Message,
    IReadOnlyList<string> Errors)
{
    public ScanFailureReason? FailureReason { get; init; }
    public bool IsReady => Status == ImportSafetyStatus.Ready && Session is not null;
    public bool IsNoSupportedMedia => FailureReason == ScanFailureReason.NoSupportedMedia;
}

public sealed record ImportSummary(
    int TotalSupported,
    int Copied,
    int SkippedAlreadyBackedUp,
    int Failed,
    string BasePath,
    IReadOnlyList<string> Warnings,
    IReadOnlyList<string> Errors);

public sealed record ImportRunResult(
    ImportSafetyStatus Status,
    string Message,
    ImportSummary Summary,
    FormatVerificationResult? Verification = null)
{
    /// <summary>
    /// The yyyy-MM-dd event-folder date key this run resolved, present only when the
    /// run had new copy candidates (files not already proven byte-identical in the
    /// destination library). A duplicates-only run leaves this null so a batched
    /// caller can tell that nothing new decided the folder date. Non-positional so
    /// existing constructions keep compiling unchanged.
    /// </summary>
    public string? EventDateKey { get; init; }

    public bool IsSafeToReuse => Status == ImportSafetyStatus.SafeToReuse;
}
