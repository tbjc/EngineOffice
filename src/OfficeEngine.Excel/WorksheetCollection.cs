using System.Collections;
using System.Globalization;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using S = DocumentFormat.OpenXml.Spreadsheet;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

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
    /// and external hyperlinks of the source. Structured tables are duplicated with new names and
    /// their structured references in the copy are rewritten; drawings made of images are duplicated.
    /// Charts are duplicated in their own part and the series that point to the source sheet are
    /// rewritten to point to the copy. Comments are duplicated with their authors and their own
    /// legacy drawing. Local defined names are copied and scoped to the copy; a leading reference to
    /// the source sheet is rewritten to the new name.
    /// </para>
    /// <para>
    /// A worksheet that has related parts this version does not duplicate (controls, a background
    /// picture, a drawing with linked images, comments with related parts, or a chart with related
    /// parts such as an embedded workbook or external data) cannot be copied. The copy is always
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
        IReadOnlyDictionary<string, string> tableRenames;
        try
        {
            targetPart.Worksheet = clone;
            CopyHyperlinkRelationships(sourcePart, targetPart, clone, sourceLabel);
            CopyDrawing(sourcePart, targetPart, clone, sourceLabel, newName);
            if (sourcePart.WorksheetCommentsPart is not null)
            {
                CopyComments(sourcePart, targetPart, clone, sourceLabel);
            }

            tableRenames = CopyTables(sourcePart, targetPart, clone, sourceLabel);
            RewriteStructuredReferences(clone, tableRenames);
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
        CopyLocalNames(sourceIndex, targetIndex, sourceLabel, newName, tableRenames);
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
        foreach (IdPartPair pair in part.Parts)
        {
            switch (pair.OpenXmlPart)
            {
                case TableDefinitionPart table:
                    EnsureTableCopyable(table, sheetName);
                    break;
                case DrawingsPart drawing:
                    EnsureDrawingCopyable(drawing, sheetName);
                    break;
                case WorksheetCommentsPart comments:
                    EnsureCommentsCopyable(comments, sheetName);
                    break;
                case VmlDrawingPart drawing:
                    EnsureVmlDrawingCopyable(drawing, sheetName);
                    break;
                default:
                    throw new InvalidOperationException(
                        $"Worksheet '{sheetName}' cannot be copied because it has related parts that this " +
                        "version does not duplicate (charts, controls or a background picture).");
            }
        }

        bool hasComments = part.WorksheetCommentsPart is not null;
        if (hasComments != (part.VmlDrawingParts.Count() == 1))
        {
            throw new InvalidOperationException(
                $"Worksheet '{sheetName}' cannot be copied because its comments part and its legacy " +
                "drawing are not the pair this version duplicates.");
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

    private static void EnsureTableCopyable(TableDefinitionPart table, string sheetName)
    {
        if (table.Table is null)
        {
            throw new InvalidOfficeFileException($"Worksheet '{sheetName}' has a table without a definition part.");
        }

        if (table.Table.ConnectionId is not null)
        {
            throw new InvalidOperationException(
                $"Worksheet '{sheetName}' cannot be copied because one of its tables is connected to an " +
                "external data source.");
        }

        if (table.Parts.Any() || table.ExternalRelationships.Any())
        {
            throw new InvalidOperationException(
                $"Worksheet '{sheetName}' cannot be copied because one of its tables has related parts " +
                "that this version does not duplicate.");
        }
    }

    private static void EnsureDrawingCopyable(DrawingsPart drawing, string sheetName)
    {
        if (drawing.ExternalRelationships.Any())
        {
            throw new InvalidOperationException(
                $"Worksheet '{sheetName}' cannot be copied because its drawing has external relationships " +
                "such as linked images.");
        }

        foreach (IdPartPair pair in drawing.Parts)
        {
            switch (pair.OpenXmlPart)
            {
                case ImagePart:
                    break;
                case ChartPart chart:
                    EnsureChartCopyable(chart, sheetName);
                    break;
                default:
                    throw new InvalidOperationException(
                        $"Worksheet '{sheetName}' cannot be copied because its drawing contains parts that " +
                        "this version does not duplicate.");
            }
        }

        foreach (A.Blip blip in drawing.WorksheetDrawing?.Descendants<A.Blip>() ?? [])
        {
            if (blip.Link is not null || blip.Embed?.Value is not string embed
                || drawing.GetPartById(embed) is not ImagePart)
            {
                throw new InvalidOperationException(
                    $"Worksheet '{sheetName}' cannot be copied because it has an image that this version " +
                    "cannot duplicate.");
            }
        }
    }

    private static void EnsureCommentsCopyable(WorksheetCommentsPart comments, string sheetName)
    {
        if (comments.Comments is null)
        {
            throw new InvalidOfficeFileException(
                $"Worksheet '{sheetName}' has a comments part without readable comments.");
        }

        if (comments.Parts.Any() || comments.ExternalRelationships.Any())
        {
            throw new InvalidOperationException(
                $"Worksheet '{sheetName}' cannot be copied because its comments have related parts that " +
                "this version does not duplicate.");
        }
    }

    private static void EnsureVmlDrawingCopyable(VmlDrawingPart drawing, string sheetName)
    {
        if (drawing.Parts.Any() || drawing.ExternalRelationships.Any())
        {
            throw new InvalidOperationException(
                $"Worksheet '{sheetName}' cannot be copied because its legacy drawing has related parts " +
                "that this version does not duplicate.");
        }
    }

    private static void EnsureChartCopyable(ChartPart chart, string sheetName)
    {
        if (chart.ChartSpace is null)
        {
            throw new InvalidOfficeFileException(
                $"Worksheet '{sheetName}' has a chart part without a readable chart.");
        }

        if (chart.Parts.Any() || chart.ExternalRelationships.Any())
        {
            throw new InvalidOperationException(
                $"Worksheet '{sheetName}' cannot be copied because one of its charts has related parts " +
                "that this version does not duplicate (an embedded workbook, external data or a style).");
        }
    }

    private static void CopyComments(
        WorksheetPart source,
        WorksheetPart target,
        S.Worksheet clonedWorksheet,
        string sheetName)
    {
        WorksheetCommentsPart sourceComments = source.WorksheetCommentsPart
            ?? throw new InvalidOfficeFileException(
                $"Worksheet '{sheetName}' has a legacy drawing without a comments part.");
        if (sourceComments.Comments is null)
        {
            throw new InvalidOfficeFileException(
                $"Worksheet '{sheetName}' has a comments part without readable comments.");
        }

        VmlDrawingPart sourceDrawing = source.VmlDrawingParts.Single();
        S.LegacyDrawing reference = clonedWorksheet.GetFirstChild<S.LegacyDrawing>()
            ?? throw new InvalidOfficeFileException(
                $"Worksheet '{sheetName}' has comments but its worksheet does not reference the legacy drawing.");

        WorksheetCommentsPart targetComments = target.AddNewPart<WorksheetCommentsPart>();
        targetComments.Comments = (S.Comments)sourceComments.Comments.CloneNode(deep: true);

        VmlDrawingPart targetDrawing = target.AddNewPart<VmlDrawingPart>();
        using (Stream input = sourceDrawing.GetStream(FileMode.Open, FileAccess.Read))
        using (Stream output = targetDrawing.GetStream(FileMode.Create, FileAccess.Write))
        {
            input.CopyTo(output);
        }

        reference.Id = target.GetIdOfPart(targetDrawing);
    }

    private static void CopyDrawing(
        WorksheetPart source,
        WorksheetPart target,
        S.Worksheet clonedWorksheet,
        string sheetName,
        string newName)
    {
        DrawingsPart? sourceDrawing = source.DrawingsPart;
        S.Drawing? reference = clonedWorksheet.GetFirstChild<S.Drawing>();
        if (sourceDrawing?.WorksheetDrawing is null)
        {
            return;
        }

        if (reference is null)
        {
            throw new InvalidOfficeFileException($"Worksheet '{sheetName}' has a drawing part that the worksheet does not reference.");
        }

        Xdr.WorksheetDrawing drawingClone =
            (Xdr.WorksheetDrawing)sourceDrawing.WorksheetDrawing.CloneNode(deep: true);
        DrawingsPart targetDrawing = target.AddNewPart<DrawingsPart>();
        targetDrawing.WorksheetDrawing = drawingClone;

        Dictionary<string, string> imageIds = new(StringComparer.Ordinal);
        foreach (A.Blip blip in drawingClone.Descendants<A.Blip>())
        {
            if (blip.Embed?.Value is not string oldId)
            {
                continue;
            }

            if (!imageIds.TryGetValue(oldId, out string? newId))
            {
                ImagePart sourceImage = (ImagePart)sourceDrawing.GetPartById(oldId);
                ImagePart targetImage = targetDrawing.AddNewPart<ImagePart>(sourceImage.ContentType);
                using (Stream input = sourceImage.GetStream(FileMode.Open, FileAccess.Read))
                using (Stream output = targetImage.GetStream(FileMode.Create, FileAccess.Write))
                {
                    input.CopyTo(output);
                }

                newId = targetDrawing.GetIdOfPart(targetImage);
                imageIds.Add(oldId, newId);
            }

            blip.Embed = newId;
        }

        Dictionary<string, ChartPart> charts = new(StringComparer.Ordinal);
        foreach (C.ChartReference chartReference in drawingClone.Descendants<C.ChartReference>())
        {
            if (chartReference.Id?.Value is not string oldId)
            {
                continue;
            }

            if (!charts.TryGetValue(oldId, out ChartPart? targetChart))
            {
                ChartPart sourceChart = (ChartPart)sourceDrawing.GetPartById(oldId);
                targetChart = targetDrawing.AddNewPart<ChartPart>();
                targetChart.ChartSpace =
                    (C.ChartSpace)sourceChart.ChartSpace!.CloneNode(deep: true);
                RewriteChartSheetReferences(targetChart.ChartSpace, sheetName, newName);
                charts.Add(oldId, targetChart);
            }

            chartReference.Id = targetDrawing.GetIdOfPart(targetChart);
        }

        reference.Id = target.GetIdOfPart(targetDrawing);
    }

    private static void RewriteChartSheetReferences(
        C.ChartSpace chartSpace,
        string sourceName,
        string newName)
    {
        string targetPrefix = ExcelDefinedNames.QuoteSheetName(newName) + "!";
        string quotedSourcePrefix = "'" + sourceName.Replace("'", "''", StringComparison.Ordinal) + "'!";
        string plainSourcePrefix = sourceName + "!";

        foreach (C.Formula formula in chartSpace.Descendants<C.Formula>())
        {
            string? text = formula.Text;
            if (text is null)
            {
                continue;
            }

            if (text.StartsWith(quotedSourcePrefix, StringComparison.OrdinalIgnoreCase))
            {
                formula.Text = targetPrefix + text[quotedSourcePrefix.Length..];
            }
            else if (text.StartsWith(plainSourcePrefix, StringComparison.OrdinalIgnoreCase))
            {
                formula.Text = targetPrefix + text[plainSourcePrefix.Length..];
            }
        }
    }

    private Dictionary<string, string> CopyTables(
        WorksheetPart source,
        WorksheetPart target,
        S.Worksheet clonedWorksheet,
        string sheetName)
    {
        S.TableParts? tableParts = clonedWorksheet.GetFirstChild<S.TableParts>();
        if (tableParts is null)
        {
            return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        }

        HashSet<string> taken = ExistingTableNames();
        Dictionary<string, string> renames = new(StringComparer.OrdinalIgnoreCase);
        uint nextId = _workbook.NextTableId();
        foreach (S.TablePart reference in tableParts.Elements<S.TablePart>())
        {
            if (reference.Id?.Value is not string oldId
                || source.GetPartById(oldId) is not TableDefinitionPart sourceTable
                || sourceTable.Table is null)
            {
                throw new InvalidOfficeFileException(
                    $"Worksheet '{sheetName}' has a table reference that does not point to a table definition.");
            }

            S.Table table = (S.Table)sourceTable.Table.CloneNode(deep: true);
            string oldName = table.DisplayName?.Value ?? table.Name?.Value ?? string.Empty;
            string newName = NextTableName(oldName, taken);
            table.Name = newName;
            table.DisplayName = newName;
            table.Id = nextId++;

            TableDefinitionPart targetTable = target.AddNewPart<TableDefinitionPart>();
            targetTable.Table = table;
            reference.Id = target.GetIdOfPart(targetTable);
            renames[oldName] = newName;
        }

        return renames;
    }

    private static string NextTableName(string baseName, HashSet<string> taken)
    {
        for (int suffix = 2; ; suffix++)
        {
            string text = "_" + suffix.ToString(CultureInfo.InvariantCulture);
            int keep = Math.Min(baseName.Length, ExcelTables.MaxNameLength - text.Length);
            string candidate = baseName[..keep] + text;
            if (taken.Add(candidate))
            {
                return candidate;
            }
        }
    }

    private HashSet<string> ExistingTableNames()
    {
        HashSet<string> names = new(StringComparer.OrdinalIgnoreCase);
        foreach (Worksheet sheet in _workbook.Worksheets)
        {
            foreach (ExcelTable table in sheet.Tables)
            {
                names.Add(table.Name);
            }
        }

        return names;
    }

    private static void RewriteStructuredReferences(
        S.Worksheet clonedWorksheet,
        IReadOnlyDictionary<string, string> renames)
    {
        if (renames.Count == 0)
        {
            return;
        }

        foreach (OpenXmlElement element in clonedWorksheet.Descendants())
        {
            switch (element)
            {
                case S.CellFormula formula:
                    formula.Text = RewriteTableNames(formula.Text, renames);
                    break;
                case S.Formula condition:
                    condition.Text = RewriteTableNames(condition.Text, renames);
                    break;
                case S.Formula1 validation:
                    validation.Text = RewriteTableNames(validation.Text, renames);
                    break;
                case S.Formula2 validation:
                    validation.Text = RewriteTableNames(validation.Text, renames);
                    break;
            }
        }
    }

    private static string RewriteTableNames(string text, IReadOnlyDictionary<string, string> renames)
    {
        if (string.IsNullOrEmpty(text))
        {
            return text;
        }

        StringBuilder output = new(text.Length);
        bool quoted = false;
        for (int index = 0; index < text.Length;)
        {
            char current = text[index];
            if (current == '"')
            {
                quoted = !quoted;
                output.Append(current);
                index++;
                continue;
            }

            if (!quoted
                && (index == 0 || (!char.IsLetterOrDigit(text[index - 1]) && text[index - 1] is not ('_' or '.')))
                && TryMatchTableName(text, index, renames, out string? replacement, out int length))
            {
                output.Append(replacement);
                index += length;
                continue;
            }

            output.Append(current);
            index++;
        }

        return output.ToString();
    }

    private static bool TryMatchTableName(
        string text,
        int index,
        IReadOnlyDictionary<string, string> renames,
        out string? replacement,
        out int length)
    {
        foreach (KeyValuePair<string, string> rename in renames)
        {
            string name = rename.Key;
            if (index + name.Length < text.Length
                && text[index + name.Length] == '['
                && string.Compare(text, index, name, 0, name.Length, StringComparison.OrdinalIgnoreCase) == 0)
            {
                replacement = rename.Value;
                length = name.Length;
                return true;
            }
        }

        replacement = null;
        length = 0;
        return false;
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

    private void CopyLocalNames(
        uint sourceIndex,
        uint targetIndex,
        string sourceName,
        string newName,
        IReadOnlyDictionary<string, string> tableRenames)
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

            copy.Text = RewriteTableNames(copy.Text, tableRenames);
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
