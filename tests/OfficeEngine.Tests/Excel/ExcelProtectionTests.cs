using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeEngine;
using OfficeEngine.Excel;
using OfficeEngine.Tests.Support;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeEngine.Tests.Excel;

/// <summary>Sheet and workbook protection: the legacy verifier, round-trip and copy.</summary>
public sealed class ExcelProtectionTests
{
    [Fact]
    public void Protect_WithAPassword_WritesTheLegacyVerifier()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];

        sheet.Protect("abc");

        Assert.True(sheet.IsProtected);
        byte[] bytes = SaveBytes.ToBytes(workbook);
        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));

        (bool Sheet, string? Password, bool Modern)? protection = ReadSheetProtection(bytes, "Sheet1");
        Assert.NotNull(protection);
        Assert.True(protection!.Value.Sheet);
        Assert.Equal("CC1A", protection.Value.Password);
        Assert.False(protection.Value.Modern);

        using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
        Assert.True(reopened.Worksheets[0].IsProtected);
    }

    [Fact]
    public void Protect_WithoutAPassword_WritesNoVerifier()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];

        sheet.Protect();

        Assert.True(sheet.IsProtected);
        (bool Sheet, string? Password, bool Modern)? protection =
            ReadSheetProtection(SaveBytes.ToBytes(workbook), "Sheet1");
        Assert.NotNull(protection);
        Assert.True(protection!.Value.Sheet);
        Assert.Null(protection.Value.Password);
    }

    [Fact]
    public void Unprotect_WithTheRightPassword_RemovesTheProtection()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Protect("abc");

        sheet.Unprotect("abc");

        Assert.False(sheet.IsProtected);
        byte[] bytes = SaveBytes.ToBytes(workbook);
        Assert.Null(ReadSheetProtection(bytes, "Sheet1"));

        using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
        Assert.False(reopened.Worksheets[0].IsProtected);
    }

    [Fact]
    public void Unprotect_WithTheWrongPassword_ThrowsAndKeepsTheProtection()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Protect("abc");

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
            () => sheet.Unprotect("wrong"));

        Assert.Contains("does not match", exception.Message);
        Assert.True(sheet.IsProtected);
        Assert.NotNull(ReadSheetProtection(SaveBytes.ToBytes(workbook), "Sheet1"));
    }

    [Fact]
    public void Unprotect_WithoutAPassword_OnAProtectedSheet_Throws()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Protect("abc");

        Assert.Throws<InvalidOperationException>(() => sheet.Unprotect());
        Assert.True(sheet.IsProtected);
    }

    [Fact]
    public void Unprotect_WithoutAPassword_OnASheetProtectedWithoutOne_RemovesIt()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Protect();

        sheet.Unprotect();

        Assert.False(sheet.IsProtected);
    }

    [Fact]
    public void Unprotect_OnAnUnprotectedSheet_DoesNothing()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();

        workbook.Worksheets[0].Unprotect();

        Assert.False(workbook.Worksheets[0].IsProtected);
    }

    [Fact]
    public void Protect_Again_ReplacesThePassword()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Protect("abc");
        sheet.Protect("def");

        Assert.Throws<InvalidOperationException>(() => sheet.Unprotect("abc"));
        sheet.Unprotect("def");

        Assert.False(sheet.IsProtected);
    }

    [Fact]
    public void Copy_KeepsTheProtectionIndependentFromTheSource()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        Worksheet source = workbook.Worksheets[0];
        source.GetCell("A1").Value = "dato";
        source.Protect("abc");

        Worksheet copy = workbook.Worksheets.Copy("Sheet1", "Copia");

        Assert.True(source.IsProtected);
        Assert.True(copy.IsProtected);
        copy.Unprotect("abc");
        Assert.False(copy.IsProtected);
        Assert.True(source.IsProtected);

        byte[] bytes = SaveBytes.ToBytes(workbook);
        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));
        Assert.True(ReadSheetProtection(bytes, "Sheet1")!.Value.Sheet);
        Assert.Null(ReadSheetProtection(bytes, "Copia"));
    }

    [Fact]
    public void Workbook_IsProtected_ReadsTheWorkbookProtection()
    {
        using ExcelWorkbook plain = ExcelWorkbook.Open(
            TestPackage.ToStream(CreateWorkbook(lockStructure: false, lockWindows: false)));
        Assert.False(plain.IsProtected);

        using ExcelWorkbook protectedWorkbook = ExcelWorkbook.Open(
            TestPackage.ToStream(CreateWorkbook(lockStructure: true, lockWindows: false)));
        Assert.True(protectedWorkbook.IsProtected);
    }

    [Fact]
    public void Workbook_Protect_WithPassword_WritesTheLegacyVerifier()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();

        workbook.Protect("abc", lockStructure: true, lockWindows: false);

        Assert.True(workbook.IsProtected);
        byte[] bytes = SaveBytes.ToBytes(workbook);
        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));

        (bool LockStructure, bool LockWindows, string? Password, bool Modern)? protection = ReadWorkbookProtection(bytes);
        Assert.NotNull(protection);
        Assert.True(protection!.Value.LockStructure);
        Assert.False(protection.Value.LockWindows);
        Assert.Equal("CC1A", protection.Value.Password);
        Assert.False(protection.Value.Modern);

        using ExcelWorkbook reopened = ExcelWorkbook.Open(TestPackage.ToStream(bytes));
        Assert.True(reopened.IsProtected);
    }

    [Fact]
    public void Workbook_Unprotect_WithTheRightPassword_RemovesIt()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        workbook.Protect("abc");

        workbook.Unprotect("abc");

        Assert.False(workbook.IsProtected);
        Assert.Null(ReadWorkbookProtection(SaveBytes.ToBytes(workbook)));
    }

    [Fact]
    public void Workbook_Unprotect_WithWrongPassword_ThrowsAndKeepsIt()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();
        workbook.Protect("abc");

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() => workbook.Unprotect("wrong"));

        Assert.Contains("does not match", exception.Message);
        Assert.True(workbook.IsProtected);
    }

    [Fact]
    public void Workbook_Unprotect_WhenNotProtected_DoesNothing()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();

        workbook.Unprotect();

        Assert.False(workbook.IsProtected);
    }

    [Fact]
    public void Workbook_Protect_WithoutLocks_Throws()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Create();

        Assert.Throws<ArgumentException>(() => workbook.Protect("abc", lockStructure: false, lockWindows: false));
    }

    [Fact]
    public void Workbook_Protect_RejectsModernProtectionWithoutChangingIt()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Open(TestPackage.ToStream(CreateWorkbookWithModernWorkbookProtection()));

        Assert.True(workbook.IsProtected);
        Assert.Throws<InvalidOperationException>(() => workbook.Protect("def"));
        Assert.Throws<InvalidOperationException>(() => workbook.Unprotect("abc"));

        (bool LockStructure, bool LockWindows, string? Password, bool Modern)? protection =
            ReadWorkbookProtection(SaveBytes.ToBytes(workbook));
        Assert.NotNull(protection);
        Assert.True(protection!.Value.Modern);
        Assert.Null(protection.Value.Password);
    }

    [Fact]
    public void Protect_AndUnprotect_RejectModernPasswordProtectionWithoutChangingIt()
    {
        using ExcelWorkbook workbook = ExcelWorkbook.Open(TestPackage.ToStream(CreateWorkbookWithModernProtection()));
        Worksheet sheet = workbook.Worksheets[0];

        Assert.True(sheet.IsProtected);
        Assert.Throws<InvalidOperationException>(() => sheet.Unprotect("abc"));
        Assert.Throws<InvalidOperationException>(() => sheet.Protect("def"));

        byte[] bytes = SaveBytes.ToBytes(workbook);
        Assert.Empty(OoxmlValidation.ValidateXlsx(bytes));
        (bool Sheet, string? Password, bool Modern)? protection = ReadSheetProtection(bytes, "Sheet1");
        Assert.NotNull(protection);
        Assert.True(protection!.Value.Modern);
        Assert.Null(protection.Value.Password);
    }

    private static (bool Sheet, string? Password, bool Modern)? ReadSheetProtection(
        byte[] bytes,
        string sheetName)
    {
        using MemoryStream stream = new(bytes, writable: false);
        using SpreadsheetDocument document = SpreadsheetDocument.Open(stream, isEditable: false);
        WorkbookPart workbookPart = document.WorkbookPart!;
        S.Sheet sheet = workbookPart.Workbook!.Sheets!.Elements<S.Sheet>()
            .First(candidate => string.Equals(candidate.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase));
        WorksheetPart part = (WorksheetPart)workbookPart.GetPartById(sheet.Id!.Value!);
        S.SheetProtection? protection = part.Worksheet!.GetFirstChild<S.SheetProtection>();
        return protection is null
            ? null
            : (
                protection.Sheet?.Value ?? true,
                protection.Password?.Value,
                protection.AlgorithmName is not null
                    || protection.HashValue is not null
                    || protection.SaltValue is not null
                    || protection.SpinCount is not null);
    }

    private static byte[] CreateWorkbook(bool lockStructure, bool lockWindows)
    {
        using MemoryStream stream = new();
        using (SpreadsheetDocument document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart workbookPart = document.AddWorkbookPart();
            WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet = new S.Worksheet(new S.SheetData());

            workbookPart.Workbook = new S.Workbook(
                new S.WorkbookProtection { LockStructure = lockStructure, LockWindows = lockWindows },
                new S.Sheets(new S.Sheet
                {
                    Name = "Sheet1",
                    SheetId = 1U,
                    Id = workbookPart.GetIdOfPart(worksheetPart),
                }));
        }

        return stream.ToArray();
    }

    private static (bool LockStructure, bool LockWindows, string? Password, bool Modern)? ReadWorkbookProtection(byte[] bytes)
    {
        using MemoryStream stream = new(bytes, writable: false);
        using SpreadsheetDocument document = SpreadsheetDocument.Open(stream, isEditable: false);
        S.WorkbookProtection? protection = document.WorkbookPart!.Workbook!.GetFirstChild<S.WorkbookProtection>();
        return protection is null
            ? null
            : (
                protection.LockStructure?.Value ?? false,
                protection.LockWindows?.Value ?? false,
                protection.WorkbookPassword?.Value,
                protection.WorkbookAlgorithmName is not null
                    || protection.WorkbookHashValue is not null
                    || protection.WorkbookSaltValue is not null
                    || protection.WorkbookSpinCount is not null);
    }

    private static byte[] CreateWorkbookWithModernWorkbookProtection()
    {
        using MemoryStream stream = new();
        using (SpreadsheetDocument document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart workbookPart = document.AddWorkbookPart();
            WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet = new S.Worksheet(new S.SheetData());

            workbookPart.Workbook = new S.Workbook(
                new S.WorkbookProtection
                {
                    LockStructure = true,
                    WorkbookAlgorithmName = "SHA-512",
                    WorkbookHashValue = new Base64BinaryValue("AAAA"),
                    WorkbookSaltValue = new Base64BinaryValue("AAAA"),
                    WorkbookSpinCount = 100_000U,
                },
                new S.Sheets(new S.Sheet
                {
                    Name = "Sheet1",
                    SheetId = 1U,
                    Id = workbookPart.GetIdOfPart(worksheetPart),
                }));
        }

        return stream.ToArray();
    }

    private static byte[] CreateWorkbookWithModernProtection()
    {
        using MemoryStream stream = new();
        using (SpreadsheetDocument document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
        {
            WorkbookPart workbookPart = document.AddWorkbookPart();
            WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet = new S.Worksheet(
                new S.SheetData(),
                new S.SheetProtection
                {
                    Sheet = true,
                    AlgorithmName = "SHA-512",
                    HashValue = new Base64BinaryValue("AAAA"),
                    SaltValue = new Base64BinaryValue("AAAA"),
                    SpinCount = 100_000U,
                });

            workbookPart.Workbook = new S.Workbook(new S.Sheets(new S.Sheet
            {
                Name = "Sheet1",
                SheetId = 1U,
                Id = workbookPart.GetIdOfPart(worksheetPart),
            }));
        }

        return stream.ToArray();
    }
}
