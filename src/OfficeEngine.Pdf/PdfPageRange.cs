using System.Globalization;

namespace OfficeEngine.Pdf;

/// <summary>Reads and normalizes the page range of a PDF conversion.</summary>
internal static class PdfPageRange
{
    private const int MaximumLength = 256;

    /// <summary>
    /// Returns the range with single commas and no spaces, or <see langword="null"/> when every
    /// page is wanted.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The text is not a page range.</exception>
    internal static string? Normalize(string? pageRange)
    {
        if (pageRange is null)
        {
            return null;
        }

        string text = pageRange.Trim();
        if (text.Length == 0 || text.Length > MaximumLength)
        {
            throw Invalid(pageRange);
        }

        string[] parts = text.Split([',', ';'], StringSplitOptions.TrimEntries);
        foreach (string part in parts)
        {
            if (!IsValidPart(part))
            {
                throw Invalid(pageRange);
            }
        }

        return string.Join(',', parts);
    }

    private static bool IsValidPart(string part)
    {
        int separator = part.IndexOf('-');
        if (separator < 0)
        {
            return TryParsePage(part, out _);
        }

        if (part.IndexOf('-', separator + 1) >= 0
            || !TryParsePage(part[..separator], out int first)
            || !TryParsePage(part[(separator + 1)..], out int last))
        {
            return false;
        }

        return first <= last;
    }

    private static bool TryParsePage(string text, out int page)
        => int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out page) && page > 0;

    private static ArgumentOutOfRangeException Invalid(string pageRange)
        => new(
            nameof(pageRange),
            pageRange,
            "The page range must be a page or a range of pages separated by commas, for example '1-3, 5'.");
}
