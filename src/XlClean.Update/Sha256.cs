namespace XlClean.Update;

using System.Security.Cryptography;

internal static class Sha256
{
    /// <summary>Whether text is a lowercase hexadecimal SHA-256 digest, as releases publish them.</summary>
    public static bool IsDigest(string? text) =>
        text is { Length: 64 } && text.All(character => char.IsAsciiDigit(character) || character is >= 'a' and <= 'f');

    public static string OfFile(string path)
    {
        using FileStream stream = new(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
        return Convert.ToHexStringLower(SHA256.HashData(stream));
    }

    /// <summary>
    /// The digest of the line <c>&lt;digest&gt;  &lt;file&gt;</c> for exactly one
    /// file in a <c>SHA256SUMS.txt</c> list, tolerating Windows line endings.
    /// </summary>
    public static string? FindInList(string checksums, string fileName)
    {
        string[] matches =
        [
            .. checksums
                .Split('\n')
                .Select(line => line.TrimEnd('\r'))
                .Where(line => line.Length == 66 + fileName.Length &&
                    line.EndsWith("  " + fileName, StringComparison.Ordinal))
                .Select(line => line[..64]),
        ];
        return matches.Length == 1 && IsDigest(matches[0]) ? matches[0] : null;
    }
}
