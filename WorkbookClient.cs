using System.Globalization;
using System.Net;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using Gears.Data.Tables;

namespace Gears.Connectors.Microsoft365;

/// <summary>An Excel table: a named range of a sheet, with its own header row.</summary>
/// <param name="Name">Its name.</param>
/// <param name="ShowHeaders">Whether its header row is there.</param>
/// <param name="ShowTotals">Whether it has a row of totals at its end.</param>
public sealed record WorkbookTable(string Name, bool ShowHeaders, bool ShowTotals);

/// <summary>
/// An Excel workbook in OneDrive or SharePoint, over Microsoft Graph: its sheets as tables (a row
/// of each names its columns, and the rows under it are its rows), or the Excel tables in it.
/// Graph opens workbooks only for a person with a work or school account.
/// </summary>
/// <remarks>Excel takes one request at a time on a workbook, so nothing here is sent in parallel.</remarks>
public sealed partial class WorkbookClient : ITableClient, IDisposable
{
    /// <summary>The most cells one request writes.</summary>
    private const int MostCells = 20_000;

    private readonly GraphClient _graph;
    private readonly string _workbook;
    private readonly int _header;
    private readonly bool _tables;
    private string? _path;

    /// <summary>A client for a workbook.</summary>
    /// <param name="graph">What calls Graph; it's disposed with this.</param>
    /// <param name="workbook">The workbook: its drive's id and its own with a slash between (as the picker gives it), or its address.</param>
    /// <param name="headerRow">The row with the columns' names, from 1; an Excel table has its own.</param>
    /// <param name="excelTables">Whether names are Excel tables' rather than sheets'.</param>
    /// <exception cref="GearsException">That can't be a workbook, or a row's number.</exception>
    public WorkbookClient(GraphClient graph, string workbook, int headerRow = 1, bool excelTables = false)
    {
        _graph = graph;
        _workbook = workbook.Trim();
        if (!IsWorkbook(_workbook))
            throw new GearsException(GearsError.Validation, _workbook.Length == 0 ? "Pick a workbook."
                : $"{_workbook} isn't a workbook: pick one, or give its address, or its drive's id and its own with a slash between.");
        if (headerRow < 1)
            throw new GearsException(GearsError.Validation, "The header row is a row's number, from 1.");
        _header = headerRow;
        _tables = excelTables;
    }

    /// <summary>Whether a setting can name a workbook: <c>{drive id}/{file id}</c>, or an address.</summary>
    public static bool IsWorkbook(string? workbook)
        => workbook?.Trim() is { Length: > 0 } text && (IsAddress(text) || text.Split('/') is [var drive, var item] && GraphClient.ValidId(drive) && GraphClient.ValidId(item));

    private static bool IsAddress(string text) => Uri.TryCreate(text, UriKind.Absolute, out var address) && address.Scheme == Uri.UriSchemeHttps;

    /// <summary>The workbook's drive and file.</summary>
    /// <exception cref="GraphException">Its address is no file's.</exception>
    public static async Task<(string Drive, string Item)> FindAsync(GraphClient graph, string workbook, CancellationToken token = default)
    {
        if (!IsAddress(workbook))
            return workbook.Split('/') is [var drive, var item] ? (drive, item) : throw new ArgumentException($"{workbook} isn't a workbook.", nameof(workbook));
        var shared = await graph.SharedAsync(workbook, token);
        return shared?.ParentReference?.DriveId is { } on ? (on, shared.Id)
            : throw new GraphException(HttpStatusCode.NotFound, "itemNotFound", "There's no workbook at that address, or the signed-in person can't open it.");
    }

    #region Sheets and tables
    /// <summary>The names of the sheets, in order.</summary>
    public async Task<IReadOnlyList<string>> SheetsAsync(CancellationToken token = default)
        => [.. List(await CallAsync(HttpMethod.Get, "worksheets?$select=id,name,position", null, null, token)).Select(s => s["name"]!.GetValue<string>())];

    /// <summary>The Excel tables, in the workbook or on one sheet.</summary>
    public async Task<IReadOnlyList<WorkbookTable>> TablesAsync(string? sheet = null, CancellationToken token = default)
        => [.. List(await CallAsync(HttpMethod.Get, $"{(sheet is null ? "" : Sheet(sheet) + "/")}tables?$select=id,name,showHeaders,showTotals", null, sheet, token)).Select(TableOf)];

    /// <inheritdoc/>
    public async Task<IReadOnlyList<TableInfo>> ListAsync(CancellationToken token = default)
        => _tables ? [.. (await TablesAsync(null, token)).Select(t => new TableInfo(t.Name))] : [.. (await SheetsAsync(token)).Select(s => new TableInfo(s))];

    /// <summary>Adds a sheet, with its columns' names in the header row.</summary>
    public async Task AddSheetAsync(string name, IReadOnlyList<string> columns, CancellationToken token = default)
    {
        await CallAsync(HttpMethod.Post, "worksheets/add", new JsonObject { ["name"] = name }, name, token);
        if (columns.Count > 0)
            await CallAsync(HttpMethod.Patch, Range(name, _header - 1, 0, 1, columns.Count),
                new JsonObject { ["values"] = new JsonArray(new JsonArray([.. columns.Select(c => Json(c, "")!)])) }, name, token);
    }

    /// <summary>Deletes a sheet, with what's in it.</summary>
    public Task DeleteSheetAsync(string name, CancellationToken token = default) => CallAsync(HttpMethod.Delete, Sheet(name), null, name, token);

    /// <summary>Clears a sheet's cells, leaving how they're formatted.</summary>
    /// <param name="name">The sheet's name.</param>
    /// <param name="keepHeader">Whether the header row, and what's above it, stay.</param>
    /// <param name="token">A token to cancel the call.</param>
    public async Task ClearAsync(string name, bool keepHeader, CancellationToken token = default)
    {
        var grid = await UsedAsync(name, token);
        var first = keepHeader ? Math.Max(grid.Row, _header) : grid.Row;
        if (first < grid.EndRow)
            await CallAsync(HttpMethod.Post, $"{Range(name, first, grid.Column, grid.EndRow - first, grid.Width)}/clear", new JsonObject { ["applyTo"] = "Contents" }, name, token);
    }

    /// <summary>Makes an Excel table of a sheet's cells.</summary>
    /// <param name="sheet">The sheet's name.</param>
    /// <param name="address">The cells (<c>A1:D20</c>); empty for all that are used.</param>
    /// <param name="name">The table's name; empty for Excel's own.</param>
    /// <param name="token">A token to cancel the call.</param>
    /// <returns>The table's name.</returns>
    public async Task<string> AddTableAsync(string sheet, string? address, string? name, CancellationToken token = default)
    {
        if (string.IsNullOrWhiteSpace(address))
        {
            var grid = await UsedAsync(sheet, token);
            if (grid.IsBlank)
                throw new GearsException(GearsError.Validation, $"{sheet} is blank: put the columns' names in it first.");
            address = $"{Letter(grid.Column)}{grid.Row + 1}:{Letter(grid.EndColumn - 1)}{grid.EndRow}";
        }
        var made = TableOf(await CallAsync(HttpMethod.Post, $"{Sheet(sheet)}/tables/add", new JsonObject { ["address"] = address.Trim(), ["hasHeaders"] = true }, sheet, token));
        if (string.IsNullOrWhiteSpace(name) || name == made.Name)
            return made.Name;
        return TableOf(await CallAsync(HttpMethod.Patch, Table(made.Name), new JsonObject { ["name"] = name }, null, token)).Name;
    }

    /// <summary>Deletes an Excel table, with its cells.</summary>
    public Task DeleteTableAsync(string name, CancellationToken token = default) => CallAsync(HttpMethod.Delete, Table(name), null, name, token);

    /// <summary>Makes an Excel table plain cells again; they keep their values.</summary>
    public Task ConvertToRangeAsync(string name, CancellationToken token = default) => CallAsync(HttpMethod.Post, $"{Table(name)}/convertToRange", null, name, token);
    #endregion

    #region Rows
    /// <inheritdoc/>
    public async Task<TableData> ReadAsync(string table, CancellationToken token = default)
    {
        var head = await HeadAsync(table, token);
        List<TableRow> rows = [];
        for (var row = head.HeaderRow + 1; row < head.Grid.EndRow; row++)
        {
            var values = head.Columns.ToDictionary(c => c.Name, c => head.Grid.Read(row, c.Index), StringComparer.OrdinalIgnoreCase);
            if (values.Values.Any(v => !TableSchema.IsEmpty(v)))
                rows.Add(new TableRow(row + 1, values));
        }
        return new TableData([.. head.Columns.Select(c => c.Name)], rows);
    }

    /// <inheritdoc/>
    public async Task<IReadOnlyList<long>> AppendAsync(string table, IReadOnlyList<IReadOnlyDictionary<string, object?>> rows, CancellationToken token = default)
    {
        if (rows.Count == 0)
            return [];
        if (rows.All(r => r.Values.All(TableSchema.IsEmpty)))
            throw new GearsException(GearsError.Validation, $"There's nothing in the row to add to {table}.");
        var head = await HeadAsync(table, token);
        var cells = rows.Select(r => Cells(head, r.Where(v => !TableSchema.IsEmpty(v.Value)))).ToList();
        var name = _tables ? table : null;
        if (!_tables && cells.SelectMany(c => c).ToList() is { Count: > 0 } all)
            // Rows written under an Excel table aren't part of it, so they're added to it when the sheet's rows are one.
            foreach (var candidate in await TablesAsync(table, token))
            {
                var grid = await TableGridAsync(candidate, token);
                if (candidate.ShowHeaders && grid.Row == head.HeaderRow && all.All(c => c.Column.Index >= grid.Column && c.Column.Index < grid.EndColumn))
                {
                    (name, head) = (candidate.Name, head with { Grid = grid });
                    break;
                }
            }
        var first = name is null ? Math.Max(head.Grid.EndRow, head.HeaderRow + 1) : head.Grid.EndRow;
        // A table with no rows yet has a blank one, which the first row goes in.
        var blank = name is not null && first == head.HeaderRow + 2 && Enumerable.Range(head.Grid.Column, head.Grid.Width).All(c => head.Grid.Read(first - 1, c) is null) ? 1 : 0;
        first -= blank;
        var placed = cells.Select((c, i) => (Row: first + i, Cells: c)).ToList();
        if (name is null)
            await WriteAsync(head, placed, token);
        else
        {
            await WriteAsync(head, [.. placed.Take(blank)], token);
            if (placed.Count > blank)
            {
                var added = new JsonArray([.. placed.Skip(blank).Select(p =>
                {
                    var values = new JsonNode?[head.Grid.Width];
                    foreach (var (column, value) in p.Cells)
                        values[column.Index - head.Grid.Column] = Json(value, column.Format);
                    return (JsonNode)new JsonArray(values);
                })]);
                await CallAsync(HttpMethod.Post, $"{Table(name)}/rows", new JsonObject { ["values"] = added, ["index"] = null }, name, token);
                // A new row is formatted as the one above it, which may not show dates as dates.
                await WriteAsync(head, [.. placed.Skip(blank).Select(p => (p.Row, p.Cells.Where(c => Shown(c.Value, c.Column.Format) is not null).ToList())).Where(p => p.Item2.Count > 0)], token);
            }
        }
        return [.. placed.Select(p => p.Row + 1L)];
    }

    /// <inheritdoc/>
    public async Task UpdateAsync(string table, IReadOnlyList<TableRow> rows, CancellationToken token = default)
    {
        var head = await HeadAsync(table, token);
        foreach (var row in rows)
            Check(head, row.Number, table);
        await WriteAsync(head, [.. rows.OrderBy(r => r.Number).Select(r => ((int)r.Number - 1, Cells(head, r.Values)))], token);
    }

    /// <inheritdoc/>
    public async Task DeleteAsync(string table, IReadOnlyList<long> rows, CancellationToken token = default)
    {
        if (rows.Count == 0)
            return;
        var head = await HeadAsync(table, token);
        foreach (var row in rows)
            Check(head, row, table);
        // From the bottom, so the rows still to delete keep their numbers.
        var numbers = rows.Distinct().OrderDescending().ToList();
        if (_tables)
        {
            // Only the table's cells: what's beside it stays where it is.
            foreach (var number in numbers)
                await CallAsync(HttpMethod.Delete, $"{Table(table)}/rows/$/itemAt(index={number - 2 - head.HeaderRow})", null, table, token);
            return;
        }
        for (var i = 0; i < numbers.Count;)
        {
            var end = numbers[i];
            var start = end;
            while (++i < numbers.Count && numbers[i] == start - 1)
                start--;
            await CallAsync(HttpMethod.Post, $"{Sheet(table)}/range(address='{start}:{end}')/delete", new JsonObject { ["shift"] = "Up" }, table, token);
        }
    }

    private static void Check(Head head, long row, string table)
    {
        if (row <= head.HeaderRow + 1 || row > head.Grid.EndRow)
            throw new GearsException(GearsError.Validation, $"Row {row} of {table} isn't one of its rows: they're {head.HeaderRow + 2} to {head.Grid.EndRow}.");
    }

    /// <summary>
    /// Writes cells, those of rows near each other in one request: a cell that isn't written is sent
    /// as null, which leaves it as it is.
    /// </summary>
    private async Task WriteAsync(Head head, List<(int Row, List<(Column Column, object? Value)> Cells)> rows, CancellationToken token)
    {
        rows = [.. rows.Where(r => r.Cells.Count > 0)];
        for (var i = 0; i < rows.Count;)
        {
            var start = i;
            var (left, right) = Bounds(rows[i].Cells);
            while (++i < rows.Count)
            {
                var (l, r) = Bounds(rows[i].Cells);
                var (wide, to) = (Math.Min(left, l), Math.Max(right, r));
                if ((long)(rows[i].Row - rows[start].Row + 1) * (to - wide + 1) > MostCells)
                    break;
                (left, right) = (wide, to);
            }
            var top = rows[start].Row;
            var height = rows[i - 1].Row - top + 1;
            var values = Enumerable.Range(0, height).Select(_ => new JsonNode?[right - left + 1]).ToArray();
            var formats = Enumerable.Range(0, height).Select(_ => new JsonNode?[right - left + 1]).ToArray();
            var formatted = false;
            foreach (var (row, cells) in rows[start..i])
                foreach (var (column, value) in cells)
                {
                    values[row - top][column.Index - left] = Json(value, column.Format);
                    if (Shown(value, column.Format) is not { } format)
                        continue;
                    formats[row - top][column.Index - left] = format;
                    formatted = true;
                }
            var body = new JsonObject { ["values"] = Array(values) };
            if (formatted)
                body["numberFormat"] = Array(formats);
            await CallAsync(HttpMethod.Patch, Range(head.Grid.Sheet, top, left, height, right - left + 1), body, head.Grid.Sheet, token);
        }

        static (int, int) Bounds(List<(Column Column, object? Value)> cells) => (cells.Min(c => c.Column.Index), cells.Max(c => c.Column.Index));
        static JsonArray Array(JsonNode?[][] rows) => new([.. rows.Select(r => (JsonNode)new JsonArray(r))]);
    }
    #endregion

    #region Cells
    /// <summary>A column: its name, where it is on the sheet (from 0), and how its last value is formatted.</summary>
    private sealed record Column(string Name, int Index, string Format);

    /// <summary>A sheet's or an Excel table's columns and cells.</summary>
    /// <param name="Name">Its name.</param>
    /// <param name="Grid">Its cells.</param>
    /// <param name="HeaderRow">The header row, from 0.</param>
    /// <param name="Columns">Its columns.</param>
    private sealed record Head(string Name, Grid Grid, int HeaderRow, IReadOnlyList<Column> Columns)
    {
        public Column Column(string name) => Columns.FirstOrDefault(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase))
            ?? throw new GearsException(GearsError.Validation, Columns.Count == 0 ? $"{Name} has no column names in row {HeaderRow + 1}."
                : $"{Name} has no column {name}. It has {string.Join(", ", Columns.Select(c => c.Name))}.");
    }

    /// <summary>A block of a sheet's cells, by where they are on the sheet (from 0).</summary>
    private sealed record Grid(string Sheet, int Row, int Column, JsonArray Values, JsonArray Formats, JsonArray Types)
    {
        public int Width => (Values.FirstOrDefault() as JsonArray)?.Count ?? 0;
        public int EndRow => Row + Values.Count;
        public int EndColumn => Column + Width;
        public bool IsBlank => Values.All(r => ((JsonArray)r!).All(c => c is null || c.ToString().Length == 0));

        private JsonNode? At(JsonArray cells, int row, int column)
            => row >= Row && row < EndRow && column >= Column && column < EndColumn ? cells.ElementAtOrDefault(row - Row)?[column - Column] : null;

        public string Format(int row, int column) => At(Formats, row, column)?.ToString() ?? "";

        /// <summary>A cell's value: a formula's error is none.</summary>
        public object? Read(int row, int column)
        {
            if (At(Values, row, column) is not JsonValue value || At(Types, row, column)?.ToString() == "Error")
                return null;
            if (value.TryGetValue<string>(out var text))
                return text.Length == 0 ? null : text;
            if (value.GetValueKind() is JsonValueKind.True or JsonValueKind.False)
                return value.GetValue<bool>();
            var number = value.GetValue<double>();
            return Kind(Format(row, column)) switch
            {
                TableValueType.Date => TableValues.FromSerial(number) is { } date ? date : number,
                TableValueType.Time => TimeSpan.FromMilliseconds(Math.Round(number * 86_400_000)),
                _ => value.TryGetValue<decimal>(out var exact) ? exact : number
            };
        }
    }

    private static List<(Column Column, object? Value)> Cells(Head head, IEnumerable<KeyValuePair<string, object?>> values)
        => [.. values.Select(v => (head.Column(v.Key), TableValues.From(v.Value)))];

    private async Task<Head> HeadAsync(string table, CancellationToken token)
    {
        Grid grid;
        var header = _header - 1;
        if (_tables)
        {
            var found = TableOf(await CallAsync(HttpMethod.Get, $"{Table(table)}?$select=id,name,showHeaders,showTotals", null, table, token));
            if (!found.ShowHeaders)
                throw new GearsException(GearsError.Validation, $"The table {table} has its header row turned off, so its columns have no names: turn it on in Excel.");
            grid = await TableGridAsync(found, token);
            header = grid.Row;
        }
        else
            grid = await UsedAsync(table, token);
        var names = TableSchema.Header(Enumerable.Range(0, grid.EndColumn).Select(c => grid.Read(header, c) is { } name ? (object?)TableValues.Text(name) : null));
        return new Head(table, grid, header, [.. names.Select(n => new Column(n.Name, n.Index, FormatOf(n.Index)))]);

        string FormatOf(int column)
        {
            for (var row = grid.EndRow - 1; row > header; row--)
                if (grid.Read(row, column) is not null)
                    return grid.Format(row, column);
            return "";
        }
    }

    private async Task<Grid> UsedAsync(string sheet, CancellationToken token)
        => GridOf(sheet, await CallAsync(HttpMethod.Get, $"{Sheet(sheet)}/usedRange(valuesOnly=true)?{CellFields}", null, sheet, token));

    /// <summary>An Excel table's cells, its header row's among them and its totals' not.</summary>
    private async Task<Grid> TableGridAsync(WorkbookTable table, CancellationToken token)
    {
        var range = await CallAsync(HttpMethod.Get, $"{Table(table.Name)}/range?{CellFields}", null, table.Name, token);
        var address = range["address"]!.GetValue<string>();
        var sheet = address[..address.LastIndexOf('!')].Trim('\'').Replace("''", "'");
        var grid = GridOf(sheet, range);
        if (table.ShowTotals)
            grid.Values.RemoveAt(grid.Values.Count - 1);
        return grid;
    }

    private const string CellFields = "$select=address,rowIndex,columnIndex,values,numberFormat,valueTypes";

    private static Grid GridOf(string sheet, JsonObject range) => new(sheet, range["rowIndex"]!.GetValue<int>(), range["columnIndex"]!.GetValue<int>(),
        range["values"] as JsonArray ?? [], range["numberFormat"] as JsonArray ?? [], range["valueTypes"] as JsonArray ?? []);

    /// <summary>Whether a number format shows a date (with a time or not), only a time, or a number (null).</summary>
    internal static TableValueType? Kind(string format)
    {
        var first = Unshown().Replace(format.Split(';')[0], "").ToLowerInvariant();
        // [h]:mm counts hours past a day.
        if (Elapsed().IsMatch(format))
            return TableValueType.Time;
        first = first.Replace("am/pm", "h").Replace("a/p", "h");
        if (first.Contains("general", StringComparison.Ordinal))
            return null;
        var time = first.Contains('h') || first.Contains('s');
        return first.Contains('y') || first.Contains('d') || first.Contains('m') && !time ? TableValueType.Date : time ? TableValueType.Time : null;
    }

    // Text, escapes, padding, colors, conditions and locales: letters in a format that show nothing of the value.
    [GeneratedRegex("\"[^\"]*\"|\\\\.|_.|\\*.|\\[[^\\]]*\\]")]
    private static partial Regex Unshown();

    [GeneratedRegex(@"\[(h+|m+|s+)\]", RegexOptions.IgnoreCase)]
    private static partial Regex Elapsed();

    /// <summary>The number format a date or time needs in a column that has none for it; null when it's shown already.</summary>
    private static string? Shown(object? value, string format) => value is DateTime or TimeSpan && Kind(format) is null
        ? value switch
        {
            DateTime { TimeOfDay.Ticks: 0 } => "yyyy-mm-dd",
            DateTime => "yyyy-mm-dd hh:mm:ss",
            _ => "hh:mm:ss"
        } : null;

    /// <summary>
    /// A value as Excel takes it. Excel reads text as if it were typed, so text it would make a
    /// number, a date or a formula of has an apostrophe before it, which isn't part of the cell's value.
    /// </summary>
    private static JsonNode? Json(object? value, string format) => value switch
    {
        null or "" => "",
        string text => text.Any(char.IsAsciiDigit) || !char.IsLetter(text[0]) || bool.TryParse(text, out _) ? "'" + text : text,
        bool flag => flag,
        DateTime date => TableValues.ToSerial(date),
        TimeSpan time => time.TotalDays,
        decimal number => number,
        double number => number,
        _ => Convert.ToString(value, CultureInfo.InvariantCulture)
    };

    internal static string Letter(int index)
    {
        var letters = "";
        for (var i = index + 1; i > 0; i = (i - 1) / 26)
            letters = (char)('A' + (i - 1) % 26) + letters;
        return letters;
    }
    #endregion

    #region Requests
    private static string Sheet(string name) => $"worksheets/{Uri.EscapeDataString(name)}";

    private static string Table(string name) => $"tables/{Uri.EscapeDataString(name)}";

    private static string Range(string sheet, int row, int column, int height, int width)
        => $"{Sheet(sheet)}/range(address='{Letter(column)}{row + 1}:{Letter(column + width - 1)}{row + height}')";

    private static IEnumerable<JsonObject> List(JsonObject answer) => (answer["value"] as JsonArray ?? []).OfType<JsonObject>();

    private static WorkbookTable TableOf(JsonObject table)
        => new(table["name"]!.GetValue<string>(), table["showHeaders"]?.GetValue<bool>() ?? true, table["showTotals"]?.GetValue<bool>() ?? false);

    private async Task<JsonObject> CallAsync(HttpMethod method, string address, JsonObject? body, string? name, CancellationToken token)
    {
        if (_path is null)
        {
            var (drive, item) = await FindAsync(_graph, _workbook, token);
            _path = $"drives/{drive}/items/{item}/workbook/";
        }
        try
        {
            return await _graph.CallAsync(method, _path + address, body, token);
        }
        // Excel's own code, where a file that isn't there has the drive's (itemNotFound).
        catch (GraphException e) when (name is not null && e.Code == "ItemNotFound")
        {
            throw new GraphException(e.Status, e.Code, $"The workbook has no {(address.StartsWith("tables/", StringComparison.Ordinal) ? "table" : "sheet")} {name}.");
        }
    }
    #endregion

    /// <inheritdoc/>
    public void Dispose() => _graph.Dispose();
}
