using System.Globalization;

namespace OfficeEngine.Excel;

/// <summary>
/// The 16-bit password verifier that SpreadsheetML stores for sheet and workbook protection.
/// </summary>
/// <remarks>
/// The algorithm is the one described in ECMA-376 Part 4, section 3.2.29: rotate the verifier left
/// one bit, XOR each single-byte character of the password in reverse order, mix the length and
/// finally XOR <c>0xCE4B</c>. It is a hash, not encryption: it has only 65,536 possible values, so
/// it discourages accidental edits but does not protect the data.
/// </remarks>
internal static class ExcelPasswordHash
{
    private const ushort Mix = 0xCE4B;

    /// <summary>Returns the four hexadecimal digits that the <c>password</c> attribute stores.</summary>
    internal static string Format(string password)
        => Hash(password).ToString("X4", CultureInfo.InvariantCulture);

    /// <summary>Computes the legacy verifier of a password. An empty password is not protected.</summary>
    internal static ushort Hash(string password)
    {
        ArgumentNullException.ThrowIfNull(password);
        if (password.Length == 0)
        {
            return 0;
        }

        ushort verifier = 0;
        for (int index = password.Length - 1; index >= 0; index--)
        {
            verifier = Rotate(verifier);
            verifier ^= ToSingleByte(password[index]);
        }

        verifier = Rotate(verifier);
        verifier ^= (ushort)(password.Length & 0x7F);
        return (ushort)(verifier ^ Mix);
    }

    /// <summary>Compares a stored hexadecimal verifier with a password.</summary>
    internal static bool Matches(string? stored, string password)
        => !string.IsNullOrEmpty(stored)
            && ushort.TryParse(stored, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out ushort hash)
            && hash == Hash(password);

    private static ushort Rotate(ushort verifier)
        => (ushort)(((verifier >> 14) & 0x0001) | ((verifier << 1) & 0x7FFF));

    private static byte ToSingleByte(char value)
    {
        byte low = (byte)(value & 0xFF);
        return low != 0 ? low : (byte)((value >> 8) & 0xFF);
    }
}
