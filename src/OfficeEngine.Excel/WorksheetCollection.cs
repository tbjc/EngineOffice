using System.Collections;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeEngine.Excel;

/// <summary>
/// The ordered collection of worksheets in an <see cref="ExcelWorkbook"/>.
/// </summary>
/// <remarks>
/// The collection works directly on the workbook: changes are reflected immediately and are
/// persisted on the next <see cref="ExcelWorkbook.Save(string)"/>. It is not independently
/// serializable and it is invalidated when the workbook is disposed.
/// </remarks>
public sealed class WorksheetCollection : IReadOnlyList<Worksheet>
{
    private readonly ExcelWorkbook _workbook;

    internal WorksheetCollection(ExcelWorkbook workbook) => _workbook = workbook;

    /// <inheritdoc />
    public int Count
    {
        get
        {
            _workbook.ThrowIfDisposed();
            return SheetElements().Count;
        }
    }

    /// <summary>Gets the worksheet at the given position.</summary>
    /// <param name="index">The zero-based position of the worksheet.</param>
    /// <returns>The worksheet.</returns>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="index"/> is out of range.</exception>
    public Worksheet this[int index]
    {
        get
        {
            _workbook.ThrowIfDisposed();
            List<S.Sheet> sheets = SheetElements();
            if (index < 0 || index >= sheets.Count)
            {
                throw new ArgumentOutOfRangeException(nameof(index));
            }

            return new Worksheet(_workbook, sheets[index]);
        }
    }

    /// <summary>Gets the worksheet with the given name (case-insensitive).</summary>
    /// <param name="name">The worksheet name.</param>
    /// <returns>The worksheet.</returns>
    /// <exception cref="ArgumentException">No worksheet has the given name.</exception>
    public Worksheet this[string name]
    {
        get
        {
            ArgumentException.ThrowIfNullOrEmpty(name);
            _workbook.ThrowIfDisposed();

            foreach (S.Sheet sheet in SheetElements())
            {
                if (string.Equals(sheet.Name?.Value, name, StringComparison.OrdinalIgnoreCase))
                {
                    return new Worksheet(_workbook, sheet);
                }
            }

            throw new ArgumentException($"The workbook does not contain a worksheet named '{name}'.", nameof(name));
        }
    }

    /// <summary>Adds a new, empty worksheet at the end of the workbook.</summary>
    /// <param name="name">The worksheet name. Must be unique (case-insensitive), at most 31 characters and free of <c>\ / ? * [ ] :</c>.</param>
    /// <returns>The new worksheet.</returns>
    /// <exception cref="ArgumentException"><paramref name="name"/> is empty, too long, contains invalid characters or is not unique.</exception>
    /// <exception cref="ObjectDisposedException">The workbook has been disposed.</exception>
    public Worksheet Add(string name)
    {
        _workbook.ThrowIfDisposed();
        SheetName.Validate(name);
        SheetName.EnsureUnique(_workbook, name);

        WorksheetPart worksheetPart = _workbook.WorkbookPart.AddNewPart<WorksheetPart>();
        worksheetPart.Worksheet = new S.Worksheet(new S.SheetData());

        S.Sheet sheet = new()
        {
            Name = name,
            SheetId = NextSheetId(),
            Id = _workbook.WorkbookPart.GetIdOfPart(worksheetPart),
        };

        _workbook.Sheets().AppendChild(sheet);
        return new Worksheet(_workbook, sheet);
    }

    /// <summary>Moves a worksheet to another position in the workbook.</summary>
    /// <param name="fromIndex">The zero-based position of the worksheet to move.</param>
    /// <param name="toIndex">The zero-based destination position.</param>
    /// <remarks>
    /// The order of <see cref="WorksheetCollection"/> is the tab order of the workbook. Names scoped
    /// to a worksheet and the workbook view keep pointing at the same worksheet after the move.
    /// </remarks>
    /// <exception cref="ArgumentOutOfRangeException">
    /// <paramref name="fromIndex"/> or <paramref name="toIndex"/> is out of range.
    /// </exception>
    /// <exception cref="ObjectDisposedException">The workbook has been disposed.</exception>
    public void Move(int fromIndex, int toIndex)
    {
        _workbook.ThrowIfDisposed();
        List<S.Sheet> before = SheetElements();
        if (fromIndex < 0 || fromIndex >= before.Count)
        {
            throw new ArgumentOutOfRangeException(nameof(fromIndex));
        }

        if (toIndex < 0 || toIndex >= before.Count)
        {
            throw new ArgumentOutOfRangeException(nameof(toIndex));
        }

        if (fromIndex == toIndex)
        {
            return;
        }

        List<S.Sheet> after = new(before);
        S.Sheet moved = after[fromIndex];
        after.RemoveAt(fromIndex);
        after.Insert(toIndex, moved);

        moved.Remove();
        if (toIndex == after.Count - 1)
        {
            _workbook.Sheets().AppendChild(moved);
        }
        else
        {
            _workbook.Sheets().InsertBefore(moved, after[toIndex + 1]);
        }

        _workbook.RemapSheetPositions(before, after);
        ExcelFormula.RequestRecalculation(_workbook);
    }

    /// <summary>Copies a worksheet to a new worksheet at the end of the workbook.</summary>
    /// <param name="sourceName">The name of the worksheet to copy (case-insensitive).</param>
    /// <param name="newName">
    /// The name of the copy. It follows the same rules as <see cref="Add"/> and cannot match the name
    /// of an existing worksheet.
    /// </param>
    /// <returns>The new worksheet.</returns>
    /// <remarks>
    /// <para>
    /// The copy takes the cells (values, formulas, styles and number formats), the row and column
    /// layout, frozen panes, merged cells, filters, validations, print settings, internal hyperlinks
    /// and external hyperlinks of the source. Local defined names are copied and scoped to the copy;
    /// a leading reference to the source sheet is rewritten to the new name.
    /// </para>
    /// <para>
    /// A worksheet that has related parts this version does not duplicate (tables, drawings, images,
    /// charts, comments, controls or a background picture) cannot be copied. The copy is always
    /// visible and is not selected: the active tab does not change.
    /// </para>
    /// </remarks>
    /// <exception cref="ArgumentException">
    /// <paramref name="sourceName"/> is empty or there is no worksheet with that name, or
    /// <paramref name="newName"/> is empty, too long, contains invalid characters or already exists.
    /// </exception>
    /// <exception cref="InvalidOperationException">The source worksheet has parts that cannot be copied.</exception>
    /// <exception cref="InvalidOfficeFileException">The source worksheet part is not readable.</exception>
    /// <exception cref="ObjectDisposedException">The workbook has been disposed.</exception>
    public Worksheet Copy(string sourceName, string newName)
    {
        ArgumentException.ThrowIfNullOrEmpty(sourceName);
        _workbook.ThrowIfDisposed();

        List<S.Sheet> sheets = SheetElements();
        S.Sheet sourceSheet = sheets.FirstOrDefault(
                sheet => string.Equals(sheet.Name?.Value, sourceName, StringComparison.OrdinalIgnoreCase))
            ?? throw new ArgumentException(
                $"The workbook does not contain a worksheet named '{sourceName}'.", nameof(sourceName));

        SheetName.Validate(newName);
        SheetName.EnsureUnique(_workbook, newName);

        Worksheet source = new(_workbook, sourceSheet);
        WorksheetPart sourcePart = source.Part();
        string sourceLabel = sourceSheet.Name?.Value ?? sourceName;
        EnsureCopyable(sourcePart, sourceLabel);

        S.Worksheet clone = (S.Worksheet)(sourcePart.Worksheet
            ?? throw new InvalidOfficeFileException($"Worksheet '{sourceLabel}' has no readable worksheet part."))
            .CloneNode(deep: true);

        WorksheetPart targetPart = _workbook.WorkbookPart.AddNewPart<WorksheetPart>();
        try
        {
            targetPart.Worksheet = clone;
            CopyHyperlinkRelationships(sourcePart, targetPart, clone, sourceLabel);
        }
        catch
        {
            _workbook.WorkbookPart.DeletePart(targetPart);
            throw;
        }

        // A selected tab in the copy would group it with the source sheet in Excel, so the copy is
        // left unselected.
        foreach (S.SheetView view in clone.SheetViews?.Elements<S.SheetView>() ?? [])
        {
            view.TabSelected = null;
        }

        uint sourceIndex = (uint)sheets.IndexOf(sourceSheet);
        uint targetIndex = (uint)sheets.Count;
        S.Sheet copiedSheet = new()
        {
            Name = newName,
            SheetId = NextSheetId(),
            Id = _workbook.WorkbookPart.GetIdOfPart(targetPart),
        };

        _workbook.Sheets().AppendChild(copiedSheet);
        CopyLocalNames(sourceIndex, targetIndex, sourceLabel, newName);
        return new Worksheet(_workbook, copiedSheet);
    }

    /// <summary>Removes a worksheet by name.</summary>
    /// <param name="name">The name of the worksheet to remove (case-insensitive).</param>
    /// <returns><see langword="true"/> when a worksheet was removed.</returns>
    /// <exception cref="InvalidOperationException">Removing the worksheet would leave the workbook without worksheets.</exception>
    /// <exception cref="ObjectDisposedException">The workbook has been disposed.</exception>
    public bool Remove(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        _workbook.ThrowIfDisposed();

        List<S.Sheet> sheets = SheetElements();
        S.Sheet? sheet = sheets.FirstOrDefault(s => string.Equals(s.Name?.Value, name, StringComparison.OrdinalIgnoreCase));
        if (sheet is null)
        {
            return false;
        }

        if (sheets.Count == 1)
        {
            throw new InvalidOperationException("A workbook must contain at least one worksheet.");
        }

        string? relationshipId = sheet.Id?.Value;
        uint index = (uint)sheets.IndexOf(sheet);

        // A name scoped to a worksheet is identified by its position in the sheet collection, so the
        // scope of the remaining names has to be moved when a sheet is removed.
        _workbook.RemoveLocalNamesOfSheet(index);
        sheet.Remove();
        if (relationshipId is not null)
        {
            _workbook.WorkbookPart.DeletePart(relationshipId);
        }

        return true;
    }

    /// <inheritdoc />
    public IEnumerator<Worksheet> GetEnumerator()
    {
        _workbook.ThrowIfDisposed();
        foreach (S.Sheet sheet in SheetElements())
        {
            yield return new Worksheet(_workbook, sheet);
        }
    }

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    private const string HyperlinkRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

    private static void EnsureCopyable(WorksheetPart part, string sheetName)
    {
        if (part.Parts.Any())
        {
            throw new InvalidOperationException(
                $"Worksheet '{sheetName}' cannot be copied because it has related parts that this " +
                "version does not duplicate (tables, drawings, images, charts, comments, controls or " +
                "a background picture).");
        }

        foreach (ExternalRelationship relationship in part.ExternalRelationships)
        {
            if (!string.Equals(relationship.RelationshipType, HyperlinkRelationshipType, StringComparison.Ordinal))
            {
                throw new InvalidOperationException(
                    $"Worksheet '{sheetName}' cannot be copied because it has relationships that this " +
                    "version does not duplicate.");
            }
        }
    }

    private static void CopyHyperlinkRelationships(
        WorksheetPart source,
        WorksheetPart target,
        S.Worksheet clonedWorksheet,
        string sheetName)
    {
        Dictionary<string, string> ids = new(StringComparer.Ordinal);
        foreach (S.Hyperlink hyperlink in clonedWorksheet.Descendants<S.Hyperlink>())
        {
            if (hyperlink.Id?.Value is not string oldId)
            {
                continue;
            }

            if (!ids.TryGetValue(oldId, out string? newId))
            {
                HyperlinkRelationship? relationship = source.HyperlinkRelationships
                    .FirstOrDefault(candidate => string.Equals(candidate.Id, oldId, StringComparison.Ordinal));
                if (relationship is null)
                {
                    throw new InvalidOfficeFileException(
                        $"Worksheet '{sheetName}' has a hyperlink that does not point to an external target.");
                }

                newId = target.AddHyperlinkRelationship(relationship.Uri, isExternal: true).Id;
                ids.Add(oldId, newId);
            }

            hyperlink.Id = newId;
        }
    }

    private void CopyLocalNames(uint sourceIndex, uint targetIndex, string sourceName, string newName)
    {
        S.DefinedNames? names = _workbook.WorkbookPart.Workbook?.GetFirstChild<S.DefinedNames>();
        if (names is null)
        {
            return;
        }

        string targetPrefix = ExcelDefinedNames.QuoteSheetName(newName) + "!";
        string quotedSourcePrefix = "'" + sourceName.Replace("'", "''", StringComparison.Ordinal) + "'!";
        string plainSourcePrefix = sourceName + "!";

        foreach (S.DefinedName element in names.Elements<S.DefinedName>().ToList())
        {
            if (element.LocalSheetId?.Value != sourceIndex)
            {
                continue;
            }

            S.DefinedName copy = (S.DefinedName)element.CloneNode(deep: true);
            copy.LocalSheetId = targetIndex;

            string text = element.Text;
            if (text.StartsWith(quotedSourcePrefix, StringComparison.OrdinalIgnoreCase))
            {
                copy.Text = targetPrefix + text[quotedSourcePrefix.Length..];
            }
            else if (text.StartsWith(plainSourcePrefix, StringComparison.OrdinalIgnoreCase))
            {
                copy.Text = targetPrefix + text[plainSourcePrefix.Length..];
            }

            names.AppendChild(copy);
        }
    }

    private uint NextSheetId()
    {
        uint max = 0;
        foreach (S.Sheet sheet in SheetElements())
        {
            if (sheet.SheetId?.Value > max)
            {
                max = sheet.SheetId.Value;
            }
        }

        return max + 1;
    }

    private List<S.Sheet> SheetElements()
        => _workbook.Sheets().Elements<S.Sheet>().ToList();
}
