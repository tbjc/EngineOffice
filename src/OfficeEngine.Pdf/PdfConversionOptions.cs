namespace OfficeEngine.Pdf;

/// <summary>The limits and the timeout that apply to one conversion.</summary>
public sealed class PdfConversionOptions
{
    /// <summary>The maximum size of the source document, in bytes. The default is 64 MiB.</summary>
    public long MaximumInputBytes { get; init; } = 64L * 1024 * 1024;

    /// <summary>The maximum size of the produced PDF, in bytes. The default is 64 MiB.</summary>
    public long MaximumOutputBytes { get; init; } = 64L * 1024 * 1024;

    /// <summary>How long the conversion may take. The default is two minutes.</summary>
    public TimeSpan Timeout { get; init; } = TimeSpan.FromMinutes(2);

    /// <summary>
    /// Whether the temporary files of the conversion are kept, which is useful to diagnose a
    /// failure. The default is <see langword="false"/>.
    /// </summary>
    public bool KeepTemporaryFiles { get; init; }

    /// <summary>
    /// The pages to export, for example <c>1-3, 5</c>. When it is <see langword="null"/>, every page
    /// is exported.
    /// </summary>
    /// <remarks>
    /// The pages are numbered from one and the range is interpreted by the external engine, so a
    /// page that does not exist is simply absent from the PDF.
    /// </remarks>
    public string? PageRange { get; init; }

    /// <summary>
    /// The password required to open the produced PDF, or <see langword="null"/> to leave it without
    /// encryption.
    /// </summary>
    /// <remarks>
    /// The external engine encrypts the PDF. The password is passed to that engine as part of the
    /// conversion request, so it can be visible to other processes on the same machine while the
    /// conversion runs.
    /// </remarks>
    public string? PdfPassword { get; init; }

    /// <summary>The PDF variant to produce. The default leaves the choice to the engine.</summary>
    public PdfVersion Version { get; init; } = PdfVersion.Default;

    /// <summary>
    /// Watermark text drawn by the external engine on the produced PDF, or <see langword="null"/>
    /// for no watermark.
    /// </summary>
    public string? Watermark { get; init; }

    /// <summary>Checks that the limits and the timeout are usable.</summary>
    /// <exception cref="ArgumentOutOfRangeException">A limit is not positive or the timeout is out of range.</exception>
    public void Validate()
    {
        if (MaximumInputBytes <= 0)
        {
            throw new ArgumentOutOfRangeException(
                nameof(MaximumInputBytes), MaximumInputBytes, "The maximum input size must be greater than zero.");
        }

        if (MaximumOutputBytes <= 0)
        {
            throw new ArgumentOutOfRangeException(
                nameof(MaximumOutputBytes), MaximumOutputBytes, "The maximum output size must be greater than zero.");
        }

        if (Timeout <= TimeSpan.Zero || Timeout > TimeSpan.FromHours(1))
        {
            throw new ArgumentOutOfRangeException(
                nameof(Timeout), Timeout, "The timeout must be greater than zero and at most one hour.");
        }

        PdfPageRange.Normalize(PageRange);

        if (PdfPassword is not null && PdfPassword.Length == 0)
        {
            throw new ArgumentOutOfRangeException(
                nameof(PdfPassword),
                PdfPassword,
                "The PDF password must not be empty. Use null to leave the PDF without encryption.");
        }

        if (!Enum.IsDefined(Version))
        {
            throw new ArgumentOutOfRangeException(
                nameof(Version),
                Version,
                "The PDF version is not defined.");
        }

        if (Watermark is not null && Watermark.Length == 0)
        {
            throw new ArgumentOutOfRangeException(
                nameof(Watermark),
                Watermark,
                "The watermark must not be empty. Use null to leave the PDF without a watermark.");
        }
    }
}
