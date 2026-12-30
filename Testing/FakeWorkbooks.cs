using System.Globalization;
using System.Net;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace Gears.Connectors.Microsoft365.Testing;

/// <summary>A cell kept by <see cref="FakeMicrosoftGraph"/>: its value (a date's serial number), and its number format.</summary>
/// <param name="Value">Text, a number, true or false, or null.</param>
/// <param name="Format">Its number format.</param>
public sealed record FakeExcelCell(object? Value, string Format = "General");

/// <summary>An Excel table kept by <see cref="FakeMicrosoftGraph"/>.</summary>
public sealed class FakeExcelTable
{
    /// <summary>Its name.</summary>
    public required string Name { get; set; }

    /// <summary>Its sheet.</summary>
    public required FakeWorksheet Sheet { get; init; }

    /// <summary>Its header row, from 0.</summary>
    public required int Row { get; set; }

    /// <summary>Its first column, from 0.</summary>
    public required int Column { get; init; }

    /// <summary>How many rows it has, its header's and totals' among them.</summary>
    public required int Height { get; set; }

    /// <summary>How many columns it has.</summary>
    public required int Width { get; init; }

    /// <summary>Whether its last row has totals.</summary>
    public bool Totals { get; set; }
}

/// <summary>A sheet kept by <see cref="FakeMicrosoftGraph"/>.</summary>
public sealed class FakeWorksheet
{
    /// <summary>Its name.</summary>
    public required string Name { get; init; }

    /// <summary>Its rows from the first, each with its cells from the first column.</summary>
    public List<List<FakeExcelCell>> Rows { get; } = [];

    /// <summary>The values, by row: what a test compares.</summary>
    public object?[][] Values => [.. Rows.Select(r => r.Select(c => c.Value).ToArray())];

    /// <summary>Adds a row of cells, or of values with no format.</summary>
    public FakeWorksheet Row(params object?[] cells)
    {
        Rows.Add([.. cells.Select(c => c as FakeExcelCell ?? new FakeExcelCell(c is int number ? (double)number : c))]);
        return this;
    }

    internal FakeExcelCell this[int row, int column]
    {
        get => row < Rows.Count && column < Rows[row].Count ? Rows[row][column] : new FakeExcelCell(null);
        set
        {
            while (Rows.Count <= row)
                Rows.Add([]);
            while (Rows[row].Count <= column)
                Rows[row].Add(new FakeExcelCell(null));
            Rows[row][column] = value;
        }
    }
}

// Graph's workbook API: the part the connector uses, on sheets kept beside the files.
public sealed partial class FakeMicrosoftGraph
{
    private sealed class Book
    {
        public List<FakeWorksheet> Sheets { get; } = [];
        public List<FakeExcelTable> Tables { get; } = [];
    }

    private readonly Dictionary<string, Book> _books = new(StringComparer.Ordinal);

    /// <summary>Makes a workbook with a sheet, returning its id.</summary>
    public string AddWorkbook(string parentId, string name, string sheet = "Sheet1")
    {
        var id = AddFile(parentId, name, "fake workbook"u8.ToArray(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
        lock (_lock)
        {
            var book = _books[id] = new Book();
            book.Sheets.Add(new FakeWorksheet { Name = sheet });
        }
        return id;
    }

    /// <summary>Adds a sheet to a workbook.</summary>
    public FakeWorksheet AddWorksheet(string workbook, string name)
    {
        lock (_lock)
        {
            var sheet = new FakeWorksheet { Name = name };
            _books[workbook].Sheets.Add(sheet);
            return sheet;
        }
    }

    /// <summary>A workbook's sheet; its first without a name.</summary>
    public FakeWorksheet Worksheet(string workbook, string? name = null)
    {
        lock (_lock)
            return _books[workbook].Sheets.First(s => name is null || s.Name == name);
    }

    /// <summary>A workbook's sheets' names, in order.</summary>
    public IReadOnlyList<string> Worksheets(string workbook)
    {
        lock (_lock)
            return [.. _books[workbook].Sheets.Select(s => s.Name)];
    }

    /// <summary>Makes an Excel table of a sheet's cells (<c>A1:C3</c>).</summary>
    public FakeExcelTable AddExcelTable(string workbook, string sheet, string name, string address, bool totals = false)
    {
        lock (_lock)
        {
            var (row, column, height, width) = Cells(address);
            var table = new FakeExcelTable { Name = name, Sheet = Worksheet(workbook, sheet), Row = row, Column = column, Height = height, Width = width, Totals = totals };
            _books[workbook].Tables.Add(table);
            return table;
        }
    }

    /// <summary>A workbook's Excel tables.</summary>
    public IReadOnlyList<FakeExcelTable> ExcelTables(string workbook)
    {
        lock (_lock)
            return [.. _books[workbook].Tables];
    }

    private HttpResponseMessage Workbook(FakeGraphItem file, string method, string path, byte[] body)
    {
        if (!_books.TryGetValue(file.Id, out var book))
            throw new FakeGraphError(HttpStatusCode.BadRequest, "FileCorruptTryRepair", "We're sorry. We found some content we can't read.");
        var json = body.Length == 0 ? [] : JsonNode.Parse(body)!.AsObject();
        var parts = path.Split('/', 3);
        if (parts[0] == "worksheets")
        {
            if (parts.Length == 1)
                return Json(new JsonObject { ["value"] = new JsonArray([.. book.Sheets.Select((s, i) => (JsonNode)new JsonObject { ["id"] = $"{{{i}}}", ["name"] = s.Name, ["position"] = i })]) });
            if (parts is [_, "add"] && method == "POST")
            {
                var name = json["name"]!.GetValue<string>();
                if (book.Sheets.Any(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)))
                    throw new FakeGraphError(HttpStatusCode.BadRequest, "ItemAlreadyExists", "A resource with the same name or identifier already exists.");
                book.Sheets.Add(new FakeWorksheet { Name = name });
                return Json(new JsonObject { ["name"] = name }, HttpStatusCode.Created);
            }
            var sheet = book.Sheets.FirstOrDefault(s => string.Equals(s.Name, parts[1], StringComparison.OrdinalIgnoreCase)) ?? throw NoItem();
            return OnSheet(book, sheet, method, parts.Length < 3 ? "" : parts[2], json);
        }
        if (parts is ["tables"])
            return Tables(book.Tables);
        if (parts[0] == "tables")
        {
            var table = book.Tables.FirstOrDefault(t => string.Equals(t.Name, parts[1], StringComparison.OrdinalIgnoreCase)) ?? throw NoItem();
            return OnTable(book, table, method, parts.Length < 3 ? "" : parts[2], json);
        }
        throw NotFound(path);
    }

    private static FakeGraphError NoItem() => new(HttpStatusCode.NotFound, "ItemNotFound", "The requested resource doesn't exist.");

    private HttpResponseMessage OnSheet(Book book, FakeWorksheet sheet, string method, string action, JsonObject json)
    {
        switch (action, method)
        {
            case ("", "DELETE"):
                if (book.Sheets.Count == 1)
                    throw new FakeGraphError(HttpStatusCode.BadRequest, "InvalidOperation", "A workbook has to have a sheet.");
                book.Sheets.Remove(sheet);
                book.Tables.RemoveAll(t => t.Sheet == sheet);
                return new HttpResponseMessage(HttpStatusCode.NoContent);
            case ("tables", "GET"):
                return Tables(book.Tables.Where(t => t.Sheet == sheet));
            case ("tables/add", "POST"):
            {
                var (row, column, height, width) = Cells(json["address"]!.GetValue<string>());
                // Excel gives a table of only a header a blank row.
                var table = new FakeExcelTable { Name = $"Table{book.Tables.Count + 1}", Sheet = sheet, Row = row, Column = column, Height = Math.Max(2, height), Width = width };
                book.Tables.Add(table);
                return Json(TableJson(table), HttpStatusCode.Created);
            }
            case ("usedRange(valuesOnly=true)", "GET"):
            {
                var used = (from r in Enumerable.Range(0, sheet.Rows.Count) from c in Enumerable.Range(0, sheet.Rows[r].Count) where sheet[r, c].Value is not null select (r, c)).ToList();
                return used.Count == 0 ? Json(RangeJson(sheet, 0, 0, 1, 1))
                    : Json(RangeJson(sheet, used.Min(u => u.r), used.Min(u => u.c), used.Max(u => u.r) - used.Min(u => u.r) + 1, used.Max(u => u.c) - used.Min(u => u.c) + 1));
            }
        }
        var range = RangeAction().Match(action);
        if (!range.Success)
            throw NotFound(action);
        var address = range.Groups["address"].Value;
        switch (range.Groups["action"].Value, method)
        {
            case ("/delete", "POST") when WholeRows().Match(address) is { Success: true } rows:
            {
                int from = int.Parse(rows.Groups["from"].Value) - 1, to = int.Parse(rows.Groups["to"].Value) - 1;
                if (from < sheet.Rows.Count)
                    sheet.Rows.RemoveRange(from, Math.Min(to + 1, sheet.Rows.Count) - from);
                foreach (var table in book.Tables.Where(t => t.Sheet == sheet && from > t.Row && from < t.Row + t.Height))
                    table.Height -= Math.Min(to + 1, table.Row + table.Height) - from;
                return new HttpResponseMessage(HttpStatusCode.NoContent);
            }
            case ("/clear", "POST"):
            {
                var (row, column, height, width) = Cells(address);
                for (var r = row; r < row + height; r++)
                    for (var c = column; c < column + width; c++)
                        sheet[r, c] = sheet[r, c] with { Value = null };
                return new HttpResponseMessage(HttpStatusCode.NoContent);
            }
            case ("", "PATCH"):
            {
                var (row, column, height, width) = Cells(address);
                foreach (var name in new[] { "values", "numberFormat" })
                    if (json[name] is { } given && (given is not JsonArray lines || lines.Count != height || lines.Any(l => l!.AsArray().Count != width)))
                        throw new FakeGraphError(HttpStatusCode.BadRequest, "InvalidArgument", "The argument is invalid or missing or has an incorrect format.");
                for (var r = 0; r < height; r++)
                    for (var c = 0; c < width; c++)
                    {
                        if (json["numberFormat"]?[r]?[c] is { } format)
                            sheet[row + r, column + c] = sheet[row + r, column + c] with { Format = format.GetValue<string>() };
                        if (json["values"]?[r]?[c] is { } value)
                            sheet[row + r, column + c] = sheet[row + r, column + c] with { Value = Typed(value) };
                    }
                return Json(RangeJson(sheet, row, column, height, width));
            }
        }
        throw NotFound(action);
    }

    private HttpResponseMessage OnTable(Book book, FakeExcelTable table, string method, string action, JsonObject json)
    {
        switch (action, method)
        {
            case ("", "GET"):
                return Json(TableJson(table));
            case ("", "PATCH"):
                table.Name = json["name"]!.GetValue<string>();
                return Json(TableJson(table));
            case ("", "DELETE"):
                for (var r = table.Row; r < table.Row + table.Height; r++)
                    for (var c = table.Column; c < table.Column + table.Width; c++)
                        table.Sheet[r, c] = new FakeExcelCell(null);
                book.Tables.Remove(table);
                return new HttpResponseMessage(HttpStatusCode.NoContent);
            case ("convertToRange", "POST"):
                book.Tables.Remove(table);
                return Json(RangeJson(table.Sheet, table.Row, table.Column, table.Height, table.Width));
            case ("range", "GET"):
                return Json(RangeJson(table.Sheet, table.Row, table.Column, table.Height, table.Width));
            case ("rows", "POST"):
            {
                var at = table.Row + table.Height - (table.Totals ? 1 : 0);
                foreach (var row in json["values"]!.AsArray())
                {
                    if (row!.AsArray().Count != table.Width)
                        throw new FakeGraphError(HttpStatusCode.BadRequest, "InvalidArgument", "The number of rows or columns in the input array doesn't match the size or dimensions of the range.");
                    if (at < table.Sheet.Rows.Count)
                        table.Sheet.Rows.Insert(at, []);
                    for (var c = 0; c < table.Width; c++)
                        // A new row is formatted as the one above it.
                        table.Sheet[at, table.Column + c] = new FakeExcelCell(row[c] is { } value ? Typed(value) : null, table.Sheet[at - 1, table.Column + c].Format);
                    at++;
                    table.Height++;
                }
                return Json(new JsonObject { ["index"] = table.Height - 2 }, HttpStatusCode.Created);
            }
        }
        if (method == "DELETE" && RowAt().Match(action) is { Success: true } item)
        {
            var row = table.Row + 1 + int.Parse(item.Groups["index"].Value);
            if (row >= table.Row + table.Height)
                throw new FakeGraphError(HttpStatusCode.BadRequest, "InvalidArgument", "The argument is invalid or missing or has an incorrect format.");
            // The table's cells move up; the ones beside it don't.
            for (var r = row; r < table.Row + table.Height; r++)
                for (var c = table.Column; c < table.Column + table.Width; c++)
                    table.Sheet[r, c] = r + 1 < table.Row + table.Height ? table.Sheet[r + 1, c] : new FakeExcelCell(null);
            table.Height--;
            return new HttpResponseMessage(HttpStatusCode.NoContent);
        }
        throw NotFound(action);
    }

    /// <summary>A value as Excel reads it: text is read as if it were typed, unless an apostrophe is before it.</summary>
    private static object? Typed(JsonNode value) => value.GetValueKind() switch
    {
        JsonValueKind.True or JsonValueKind.False => value.GetValue<bool>(),
        JsonValueKind.Number => value.GetValue<double>(),
        _ => value.GetValue<string>() switch
        {
            "" => null,
            ['\'', .. var text] => text,
            ['=', ..] formula => $"formula {formula}",
            var text when double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) => number,
            var text when DateTime.TryParse(text, CultureInfo.InvariantCulture, out var date) => (date - new DateTime(1899, 12, 30)).TotalDays,
            var text => text
        }
    };

    private static JsonObject RangeJson(FakeWorksheet sheet, int row, int column, int height, int width)
    {
        JsonArray All(Func<FakeExcelCell, JsonNode?> of) => new([.. Enumerable.Range(row, height).Select(r =>
            (JsonNode)new JsonArray([.. Enumerable.Range(column, width).Select(c => of(sheet[r, c]))]))]);
        var name = sheet.Name.All(char.IsLetterOrDigit) ? sheet.Name : $"'{sheet.Name.Replace("'", "''")}'";
        return new JsonObject
        {
            ["address"] = $"{name}!{Letter(column)}{row + 1}:{Letter(column + width - 1)}{row + height}",
            ["rowIndex"] = row,
            ["columnIndex"] = column,
            ["values"] = All(c => JsonSerializer.SerializeToNode(c.Value ?? "")),
            ["numberFormat"] = All(c => c.Format),
            ["valueTypes"] = All(c => c.Value switch { null => "Empty", double => "Double", bool => "Boolean", string and ['#', ..] => "Error", _ => "String" })
        };
    }

    private static HttpResponseMessage Tables(IEnumerable<FakeExcelTable> tables) => Json(new JsonObject { ["value"] = new JsonArray([.. tables.Select(t => (JsonNode)TableJson(t))]) });

    private static JsonObject TableJson(FakeExcelTable table) => new() { ["id"] = "{" + table.Name + "}", ["name"] = table.Name, ["showHeaders"] = true, ["showTotals"] = table.Totals };

    private static string Letter(int index) => (index >= 26 ? ((char)('A' + index / 26 - 1)).ToString() : "") + (char)('A' + index % 26);

    private static (int Row, int Column, int Height, int Width) Cells(string address)
    {
        var match = CellRange().Match(address);
        if (!match.Success)
            throw new FakeGraphError(HttpStatusCode.BadRequest, "InvalidArgument", $"The fake doesn't read the address {address}.");
        static int Index(string letters) => letters.Aggregate(0, (n, c) => n * 26 + c - 'A' + 1) - 1;
        int row = int.Parse(match.Groups["r1"].Value) - 1, column = Index(match.Groups["c1"].Value);
        return (row, column, int.Parse(match.Groups["r2"].Value) - row, Index(match.Groups["c2"].Value) - column + 1);
    }

    [GeneratedRegex("^(?<c1>[A-Z]+)(?<r1>\\d+):(?<c2>[A-Z]+)(?<r2>\\d+)$")]
    private static partial Regex CellRange();

    [GeneratedRegex("^range\\(address='(?<address>[^']+)'\\)(?<action>/[a-z]+)?$")]
    private static partial Regex RangeAction();

    [GeneratedRegex("^(?<from>\\d+):(?<to>\\d+)$")]
    private static partial Regex WholeRows();

    [GeneratedRegex("^rows/\\$/itemAt\\(index=(?<index>\\d+)\\)$")]
    private static partial Regex RowAt();
}
