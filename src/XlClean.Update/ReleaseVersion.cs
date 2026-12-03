namespace XlClean.Update;

using System.Globalization;
using System.Reflection;

/// <summary>A stable release version, the only kind an installation upgrades from or to.</summary>
public readonly record struct ReleaseVersion(int Major, int Minor, int Patch) : IComparable<ReleaseVersion>
{
    public static bool operator <(ReleaseVersion left, ReleaseVersion right) => left.CompareTo(right) < 0;

    public static bool operator >(ReleaseVersion left, ReleaseVersion right) => left.CompareTo(right) > 0;

    public static bool operator <=(ReleaseVersion left, ReleaseVersion right) => left.CompareTo(right) <= 0;

    public static bool operator >=(ReleaseVersion left, ReleaseVersion right) => left.CompareTo(right) >= 0;

    /// <summary>Parses <c>major.minor.patch</c> without leading zeros, prerelease, or build metadata.</summary>
    public static bool TryParse(string? text, out ReleaseVersion version)
    {
        version = default;
        string[] parts = text?.Split('.') ?? [];
        if (parts.Length != 3)
        {
            return false;
        }

        int[] numbers = new int[3];
        for (int index = 0; index < 3; index++)
        {
            string part = parts[index];
            if (part.Length is 0 or > 9 ||
                (part.Length > 1 && part[0] == '0') ||
                !part.All(char.IsAsciiDigit))
            {
                return false;
            }

            numbers[index] = int.Parse(part, NumberStyles.None, CultureInfo.InvariantCulture);
        }

        version = new ReleaseVersion(numbers[0], numbers[1], numbers[2]);
        return true;
    }

    /// <summary>
    /// The version an assembly was built as: its informational version without
    /// the <c>+commit</c> metadata the SDK appends, or "0.0.0" when absent.
    /// </summary>
    public static string ReadBuildVersion(Assembly assembly)
    {
        ArgumentNullException.ThrowIfNull(assembly);
        string? informationalVersion = assembly
            .GetCustomAttribute<AssemblyInformationalVersionAttribute>()?
            .InformationalVersion;
        if (string.IsNullOrWhiteSpace(informationalVersion))
        {
            return "0.0.0";
        }

        int metadataIndex = informationalVersion.IndexOf('+', StringComparison.Ordinal);
        return metadataIndex < 0 ? informationalVersion : informationalVersion[..metadataIndex];
    }

    public int CompareTo(ReleaseVersion other) =>
        Major != other.Major ? Major.CompareTo(other.Major)
        : Minor != other.Minor ? Minor.CompareTo(other.Minor)
        : Patch.CompareTo(other.Patch);

    public override string ToString() =>
        string.Create(CultureInfo.InvariantCulture, $"{Major}.{Minor}.{Patch}");
}
