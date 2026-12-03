namespace XlClean.Update;

using System.Diagnostics.CodeAnalysis;

/// <summary>Why an update check or upgrade stopped.</summary>
public enum UpdateErrorKind
{
    /// <summary>This executable is not a published release installation that can replace itself.</summary>
    UnsupportedInstallation,

    /// <summary>The release host could not be reached or did not answer in time.</summary>
    Network,

    /// <summary>The published release is missing a file or describes itself inconsistently.</summary>
    InvalidRelease,

    /// <summary>A downloaded file did not match its published digest or expected contents.</summary>
    VerificationFailed,

    /// <summary>Another upgrade of the same installation is running.</summary>
    Busy,

    /// <summary>The replacement failed and the previous installation was restored.</summary>
    UpgradeFailed,

    /// <summary>The replacement failed and the previous installation could not be fully restored.</summary>
    RecoveryRequired,
}

/// <summary>An update failure with a stable kind and, where useful, the next step.</summary>
[SuppressMessage(
    "Design",
    "CA1032:Implement standard exception constructors",
    Justification = "Every update failure carries a kind; a kindless constructor would allow invalid states.")]
public sealed class UpdateException : Exception
{
    public UpdateException(UpdateErrorKind kind, string message, string? hint = null, Exception? innerException = null)
        : base(message, innerException)
    {
        Kind = kind;
        Hint = hint;
    }

    public UpdateErrorKind Kind { get; }

    /// <summary>What the user can do next, or null when retrying is the only step.</summary>
    public string? Hint { get; }
}
