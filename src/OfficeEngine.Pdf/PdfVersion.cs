namespace OfficeEngine.Pdf;

/// <summary>The PDF variant that the external engine produces.</summary>
public enum PdfVersion
{
    /// <summary>Let the engine use its default PDF version.</summary>
    Default = 0,

    /// <summary>PDF/A-1b, for long-term archiving.</summary>
    PdfA1b = 1,

    /// <summary>PDF/A-2b.</summary>
    PdfA2b = 2,

    /// <summary>PDF/A-3b.</summary>
    PdfA3b = 3,
}
