using System.Text.Json.Nodes;
using Gears.Automation;
using Gears.Connectors.Microsoft365.Testing;
using Gears.Connectors.Testing;
using Gears.Data.Tables;
using Gears.Pipelines;
using Gears.Pipelines.Data;
using Gears.Pipelines.Standard;

namespace Gears.Connectors.Microsoft365.Tests;

/// <summary>Excel workbooks as an External Data Source and as nodes, against the fake Graph.</summary>
public class ExcelTests
{
    private static CancellationToken Token => TestContext.Current.CancellationToken;

    /// <summary>A workbook in the signed-in person's OneDrive whose Orders sheet has text, numbers and dates: the file's id, and what a setting holds.</summary>
    private static (string Id, string Workbook) Orders(GraphFixture fixture)
    {
        var graph = fixture.Graph;
        var id = graph.AddWorkbook(graph.Root(graph.MyDrive), "Sales.xlsx", "Orders");
        graph.Worksheet(id)
            .Row("Order ID", "Customer", "Total", "Due", "Paid")
            .Row("A-1", "Acme", new FakeExcelCell(1200.5, "$#,##0.00"), new FakeExcelCell(46082d, "m/d/yyyy"), true)
            .Row()
            .Row("A-2", "O'Neil", new FakeExcelCell(30d, "$#,##0.00"), new FakeExcelCell(46083d, "m/d/yyyy"), false);
        return (id, $"{graph.MyDrive}/{id}");
    }

    private static ITableClient Open(GraphFixture fixture, string workbook, int headerRow = 1)
        => new ExcelCapability().Open(new WorkbookLocation { Workbook = workbook, HeaderRow = headerRow }, fixture.Person, fixture.Services);

    #region Tables
    [Fact]
    public void TheConnector_HasADataSourceKind_ForAWorkOrSchoolSignInOnly()
    {
        var kind = Microsoft365Tests.Registry.DatabaseKind(Microsoft365Connector.ExcelKind)!;

        Assert.True(kind.Capability.Api);
        Assert.Equal("microsoft-sign-in", kind.Credentials);
        Assert.Equal(Microsoft365Connector.Workbooks, kind.Settings.Single(f => f.Name == "workbook").Source);
    }

    [Fact]
    public async Task ASheet_IsRead_WithItsColumnsTypes_AndRowNumbers()
    {
        using var fixture = new GraphFixture();
        var client = Open(fixture, Orders(fixture).Workbook);

        var data = await client.ReadAsync("Orders", Token);

        Assert.Equal(["Order ID", "Customer", "Total", "Due", "Paid"], data.Columns);
        Assert.Equal([2, 4], data.Rows.Select(r => r.Number));
        Assert.Equal(1200.5m, data.Rows[0]["Total"]);
        Assert.Equal(new DateTime(2026, 3, 1), data.Rows[0]["Due"]);
        Assert.Equal([TableValueType.Text, TableValueType.Text, TableValueType.Decimal, TableValueType.Date, TableValueType.Boolean],
            TableSchema.Describe(data).Select(c => c.Type));
    }

    [Fact]
    public async Task AWorkbook_OpensByItsAddress_AndASheetWithASpaceIsRead_FromWhereItStarts()
    {
        using var fixture = new GraphFixture();
        var (id, _) = Orders(fixture);
        fixture.Graph.AddWorksheet(id, "Q1 report").Row().Row().Row(null, "Region", "Total").Row(null, "North", "#DIV/0!").Row(null, "South", 7);
        var client = Open(fixture, $"https://{FakeMicrosoftGraph.SharePointHost}/drives/{fixture.Graph.MyDrive}/{id}", headerRow: 3);

        var sheets = await client.ListAsync(Token);
        var data = await client.ReadAsync("Q1 report", Token);

        Assert.Equal(["Orders", "Q1 report"], sheets.Select(s => s.Name));
        Assert.Equal(["Region", "Total"], data.Columns);
        Assert.Equal([4, 5], data.Rows.Select(r => r.Number));
        Assert.Null(data.Rows[0]["Total"]);
        Assert.Equal(7m, data.Rows[1]["Total"]);
    }

    [Fact]
    public async Task Rows_AreAdded_AsTheValuesTheyAre_AndTheirNumbersComeBack()
    {
        using var fixture = new GraphFixture();
        var (id, workbook) = Orders(fixture);

        var numbers = await Open(fixture, workbook).AppendAsync("Orders",
        [
            new Dictionary<string, object?> { ["order id"] = "007", ["Due"] = new DateTime(2026, 3, 5), ["Customer"] = "=1+1" },
            new Dictionary<string, object?> { ["Order ID"] = "2026-03-05", ["Total"] = 5m }
        ], Token);

        Assert.Equal([5, 6], numbers);
        var sheet = fixture.Graph.Worksheet(id);
        // Excel would make a number, a formula and a date of these.
        Assert.Equal(["007", "=1+1", null, 46086d], sheet.Values[4]);
        Assert.Equal(["2026-03-05", null, 5d], sheet.Values[5]);
    }

    [Fact]
    public async Task ADate_IsShownAsOne_WhereItsColumnHasNone()
    {
        using var fixture = new GraphFixture();
        var graph = fixture.Graph;
        var id = graph.AddWorkbook(graph.Root(graph.MyDrive), "New.xlsx");
        graph.Worksheet(id).Row("Name", "Due", "At");
        var client = Open(fixture, $"{graph.MyDrive}/{id}");

        await client.AppendAsync("Sheet1", [new Dictionary<string, object?> { ["Name"] = "x", ["Due"] = new DateTime(2026, 3, 5), ["At"] = new TimeSpan(9, 30, 0) }], Token);
        var data = await client.ReadAsync("Sheet1", Token);

        Assert.Equal(["General", "yyyy-mm-dd", "hh:mm:ss"], graph.Worksheet(id).Rows[1].Select(c => c.Format));
        Assert.Equal(new DateTime(2026, 3, 5), data.Rows[0]["Due"]);
        Assert.Equal(new TimeSpan(9, 30, 0), data.Rows[0]["At"]);
    }

    [Fact]
    public async Task Cells_AreChanged_InOneRequest_AndTheOthersStay()
    {
        using var fixture = new GraphFixture();
        var (id, workbook) = Orders(fixture);

        await Open(fixture, workbook).UpdateAsync("Orders",
        [
            new TableRow(4, new Dictionary<string, object?> { ["Total"] = 31m, ["Customer"] = null }),
            new TableRow(2, new Dictionary<string, object?> { ["Paid"] = false })
        ], Token);

        var sheet = fixture.Graph.Worksheet(id);
        Assert.Equal(["A-1", "Acme", 1200.5, 46082d, false], sheet.Values[1]);
        Assert.Equal(["A-2", null, 31d, 46083d, false], sheet.Values[3]);
        Assert.Single(fixture.Graph.Requests, r => r.StartsWith("PATCH", StringComparison.Ordinal));
    }

    [Fact]
    public async Task Rows_AreDeleted_FromTheBottom()
    {
        using var fixture = new GraphFixture();
        var (id, workbook) = Orders(fixture);
        fixture.Graph.Worksheet(id).Row("A-3").Row("A-4");
        var client = Open(fixture, workbook);

        await client.DeleteAsync("Orders", [2, 5, 4], Token);

        Assert.Equal(["Order ID", null, "A-4"], fixture.Graph.Worksheet(id).Values.Select(r => r.FirstOrDefault()));
        var header = await Assert.ThrowsAsync<GearsException>(() => client.DeleteAsync("Orders", [1], Token));
        Assert.Equal("Row 1 of Orders isn't one of its rows: they're 2 to 3.", header.Message);
    }

    [Fact]
    public async Task RowsUnderAnExcelTable_AreAddedToIt()
    {
        using var fixture = new GraphFixture();
        var graph = fixture.Graph;
        var id = graph.AddWorkbook(graph.Root(graph.MyDrive), "Tables.xlsx", "Data");
        graph.Worksheet(id).Row("Name", "Total", null, "Beside").Row("a", 1).Row("b", 2).Row("Totals", 3).Row(null, null, null, "below");
        var table = graph.AddExcelTable(id, "Data", "Sums", "A1:B4", totals: true);

        var numbers = await Open(fixture, $"{graph.MyDrive}/{id}").AppendAsync("Data", [new Dictionary<string, object?> { ["Total"] = 9m, ["Name"] = "c" }], Token);

        Assert.Equal([4], numbers);
        Assert.Equal(5, table.Height);
        Assert.Equal(["Name", "a", "b", "c", "Totals"], graph.Worksheet(id).Values.Take(5).Select(r => r[0]));
        Assert.Equal(9d, graph.Worksheet(id).Values[3][1]);
    }

    [Fact]
    public async Task WhatIsntThere_IsSaidPlainly()
    {
        using var fixture = new GraphFixture();
        var (_, workbook) = Orders(fixture);

        var sheet = await Assert.ThrowsAsync<GraphException>(() => Open(fixture, workbook).ReadAsync("Gone", Token));
        var column = await Assert.ThrowsAsync<GearsException>(() => Open(fixture, workbook).AppendAsync("Orders", [new Dictionary<string, object?> { ["Nope"] = 1m }], Token));
        var file = await Assert.ThrowsAsync<GraphException>(() => Open(fixture, $"{fixture.Graph.MyDrive}/missing").ListAsync(Token));
        var address = Assert.Throws<GearsException>(() => Open(fixture, "Sales.xlsx"));

        Assert.Equal("The workbook has no sheet Gone.", sheet.Message);
        Assert.Equal("Orders has no column Nope. It has Order ID, Customer, Total, Due, Paid.", column.Message);
        Assert.StartsWith("OneDrive or SharePoint has no such item, or the credential can't see it", file.Message);
        Assert.StartsWith("Sales.xlsx isn't a workbook: pick one", address.Message);
    }

    [Theory]
    [InlineData("m/d/yyyy", TableValueType.Date)]
    [InlineData("[$-409]mmm d, yyyy h:mm AM/PM;@", TableValueType.Date)]
    [InlineData("mmm-yy", TableValueType.Date)]
    [InlineData("h:mm AM/PM", TableValueType.Time)]
    [InlineData("[h]:mm:ss", TableValueType.Time)]
    [InlineData("General", null)]
    [InlineData("0.00E+00", null)]
    [InlineData("#,##0.00 \"days\"", null)]
    [InlineData("[Red]_($* #,##0.00_)", null)]
    [InlineData("@", null)]
    public void ANumberFormat_SaysWhatANumberIs(string format, TableValueType? kind) => Assert.Equal(kind, WorkbookClient.Kind(format));
    #endregion

    [Fact]
    public async Task ThePickers_ListWorkbooksSheetsAndTables()
    {
        using var fixture = new GraphFixture();
        var graph = fixture.Graph;
        var (id, workbook) = Orders(fixture);
        graph.AddWorksheet(id, "Notes");
        graph.AddExcelTable(id, "Orders", "OrderTable", "A1:E4");
        graph.AddWorkbook(graph.AddFolder(graph.Root(graph.MyDrive), "Old"), "Archive.xlsx");
        graph.AddFile(graph.Root(graph.MyDrive), "notes.txt", "x"u8.ToArray());
        var site = graph.AddSite("Team");
        graph.AddWorkbook(graph.Root(graph.Documents(site)), "Budget.xlsx");

        var mine = await fixture.Options(Microsoft365Connector.Workbooks, new JsonObject { ["credential"] = "person", ["where"] = "oneDrive" });
        var team = await fixture.Options(Microsoft365Connector.Workbooks, new JsonObject { ["credential"] = "person", ["where"] = "sharePoint", ["site"] = site });
        var sheets = await fixture.Options(Microsoft365Connector.Worksheets, new JsonObject { ["credential"] = "person", ["workbook"] = workbook });
        var tables = await fixture.Options(Microsoft365Connector.Tables, new JsonObject { ["credential"] = "person", ["workbook"] = workbook });
        var none = await fixture.Options(Microsoft365Connector.Worksheets, new JsonObject { ["credential"] = "person" });

        Assert.Equal(["Archive.xlsx", "Sales.xlsx"], mine.Items.Select(i => i.Label));
        Assert.Equal(workbook, mine.Items[1].Value);
        Assert.Equal("Budget.xlsx", Assert.Single(team.Items).Label);
        Assert.Equal(["Orders", "Notes"], sheets.Items.Select(i => i.Value));
        Assert.Equal("OrderTable", Assert.Single(tables.Items).Value);
        Assert.Empty(none.Items);
    }

    #region Nodes
    [Fact]
    public async Task TheRowNodes_WorkOnASheet()
    {
        using var fixture = new GraphFixture();
        var (id, workbook) = Orders(fixture);
        var sheet = fixture.Graph.Worksheet(id);

        var got = await ConnectorTestKit.RunNodeAsync<GetExcelRowsNode>(fixture.Services,
            new GetExcelRowsSettings { Credential = "person", Workbook = workbook, Sheet = "Orders", Matching = [new() { Name = "Customer", Value = "acme" }] }, token: Token);
        var upserted = await ConnectorTestKit.RunNodeAsync<UpsertExcelRowNode>(fixture.Services, new UpdateExcelRowSettings
        {
            Credential = "person", Workbook = workbook, Sheet = "Orders", Match = "Order ID", Values = [new() { Name = "Order ID", Value = "A-3" }, new() { Name = "Total", Value = "12.5" }]
        }, token: Token);
        var updated = await ConnectorTestKit.RunNodeAsync<UpdateExcelRowNode>(fixture.Services, new UpdateExcelRowSettings
        {
            Credential = "person", Workbook = workbook, Sheet = "Orders", Match = "Order ID", Values = [new() { Name = "Order ID", Value = "A-2" }, new() { Name = "Total", Value = "31" }]
        }, token: Token);
        var deleted = await ConnectorTestKit.RunNodeAsync<DeleteExcelRowsNode>(fixture.Services,
            new DeleteExcelRowsSettings { Credential = "person", Workbook = workbook, Sheet = "Orders", RowNumber = "{{ rows[0].rowNumber }}" }, got.State, Token);
        var columns = await ConnectorTestKit.RunNodeAsync<GetExcelColumnsNode>(fixture.Services,
            new GetExcelColumnsSettings { Credential = "person", Workbook = workbook, Sheet = "Orders" }, token: Token);

        Assert.Equal("""[{"Order ID":"A-1","Customer":"Acme","Total":1200.5,"Due":"2026-03-01","Paid":true,"rowNumber":2}]""", got.State.Values["rows"]!.ToJsonString());
        Assert.Equal("0 rows changed, 1 added in Orders.", upserted.Result.Message);
        Assert.Equal("1 row changed in Orders.", updated.Result.Message);
        Assert.Equal("Deleted 1 row from Orders.", deleted.Result.Message);
        Assert.Equal(["Order ID", null, "A-2", "A-3"], sheet.Values.Select(r => r.FirstOrDefault()));
        Assert.Equal(31d, sheet.Values[2][2]);
        Assert.Equal("""{"name":"Due","type":"date"}""", columns.State.Values["columns"]![3]!.ToJsonString());
    }

    [Fact]
    public async Task TheRowNodes_WorkOnAnExcelTable_AndLeaveWhatsBesideIt()
    {
        using var fixture = new GraphFixture();
        var graph = fixture.Graph;
        var id = graph.AddWorkbook(graph.Root(graph.MyDrive), "Tables.xlsx", "Data");
        graph.Worksheet(id).Row("Title").Row(null, "Name", "Total", "Beside").Row(null, "a", 1, "x").Row(null, "b", 2, "y");
        graph.AddExcelTable(id, "Data", "Sums", "B2:C4");
        var workbook = $"{graph.MyDrive}/{id}";

        var added = await ConnectorTestKit.RunNodeAsync<AppendExcelRowNode>(fixture.Services, new AppendExcelRowSettings
        {
            Credential = "person", Workbook = workbook, Of = ExcelRowsOf.Table, Table = "Sums", Values = [new() { Name = "Name", Value = "c" }, new() { Name = "Total", Value = "3" }]
        }, token: Token);
        var deleted = await ConnectorTestKit.RunNodeAsync<DeleteExcelRowsNode>(fixture.Services,
            new DeleteExcelRowsSettings { Credential = "person", Workbook = workbook, Of = ExcelRowsOf.Table, Table = "Sums", Matching = [new() { Name = "Name", Value = "a" }] }, token: Token);
        var got = await ConnectorTestKit.RunNodeAsync<GetExcelRowsNode>(fixture.Services,
            new GetExcelRowsSettings { Credential = "person", Workbook = workbook, Of = ExcelRowsOf.Table, Table = "Sums" }, token: Token);

        Assert.Equal("Added 1 row to Sums.", added.Result.Message);
        Assert.Equal("Deleted 1 row from Sums.", deleted.Result.Message);
        Assert.Equal("""[{"Name":"b","Total":2,"rowNumber":3},{"Name":"c","Total":3,"rowNumber":4}]""", got.State.Values["rows"]!.ToJsonString());
        Assert.Equal(["x", "y"], graph.Worksheet(id).Values.Skip(2).Take(2).Select(r => r[3]));
    }

    [Fact]
    public async Task TheNodes_MakeAndDeleteSheetsTablesAndWorkbooks()
    {
        using var fixture = new GraphFixture();
        var graph = fixture.Graph;
        var (id, workbook) = Orders(fixture);

        var found = await ConnectorTestKit.RunNodeAsync<GetWorkbooksNode>(fixture.Services,
            new GetWorkbooksSettings { Credential = "person", Where = MicrosoftDriveSource.OneDrive, NameContains = "sale" }, token: Token);
        var added = await ConnectorTestKit.RunNodeAsync<AddWorksheetNode>(fixture.Services,
            new AddWorksheetSettings { Credential = "person", Workbook = "{{ workbooks[0].workbook }}", Name = "Log", Columns = ["When", "What"] }, found.State, Token);
        var table = await ConnectorTestKit.RunNodeAsync<CreateExcelTableNode>(fixture.Services,
            new CreateExcelTableSettings { Credential = "person", Workbook = workbook, Sheet = "Log", Name = "LogTable" }, token: Token);
        // The new table's blank row is filled rather than left.
        await ConnectorTestKit.RunNodeAsync<AppendExcelRowNode>(fixture.Services, new AppendExcelRowSettings
        {
            Credential = "person", Workbook = workbook, Of = ExcelRowsOf.Table, Table = "{{ table }}", Rows = "log"
        }, With(table.State, "log", """[{"What":"first"},{"What":"second","When":"2026-03-05"}]"""), Token);

        Assert.Equal("Found 1 workbook.", found.Result.Message);
        Assert.Equal("Made Log.", added.Result.Message);
        Assert.Equal("Made the table LogTable in Log.", table.Result.Message);
        var log = graph.Worksheet(id, "Log");
        Assert.Equal([["When", "What"], [null, "first"], [46086d, "second"]], log.Values);
        Assert.Equal("yyyy-mm-dd", log.Rows[2][0].Format);

        var converted = await ConnectorTestKit.RunNodeAsync<ConvertExcelTableNode>(fixture.Services, new ConvertExcelTableSettings { Credential = "person", Workbook = workbook, Table = "LogTable" }, token: Token);
        Assert.Empty(graph.ExcelTables(id));
        await ConnectorTestKit.RunNodeAsync<ClearWorksheetNode>(fixture.Services, new ClearWorksheetSettings { Credential = "person", Workbook = workbook, Sheet = "Log" }, token: Token);
        Assert.Equal([["When", "What"], [null, null], [null, null]], log.Values);
        await ConnectorTestKit.RunNodeAsync<DeleteWorksheetNode>(fixture.Services, new DeleteWorksheetSettings { Credential = "person", Workbook = workbook, Sheet = "Log" }, token: Token);
        var sheets = await ConnectorTestKit.RunNodeAsync<GetWorksheetsNode>(fixture.Services, new GetWorksheetsSettings { Credential = "person", Workbook = workbook }, token: Token);
        var deleted = await ConnectorTestKit.RunNodeAsync<DeleteWorkbookNode>(fixture.Services, new DeleteWorkbookSettings { Credential = "person", Workbook = workbook }, token: Token);
        Assert.Equal("LogTable is plain cells now.", converted.Result.Message);
        Assert.Equal("""["Orders"]""", sheets.State.Values["sheets"]!.ToJsonString());
        Assert.Equal("Moved Sales.xlsx to the recycle bin.", deleted.Result.Message);
        Assert.True(graph.Item(id)!.Recycled);
    }

    private static WorkState With(WorkState state, string name, string json)
    {
        state.Set(name, JsonNode.Parse(json));
        return state;
    }

    [Fact]
    public async Task AnExecuteStep_ChangesNothing_AndAWrongSettingFails()
    {
        using var fixture = new GraphFixture(dryRun: true);
        var (id, workbook) = Orders(fixture);

        var deleted = await ConnectorTestKit.RunNodeAsync<DeleteExcelRowsNode>(fixture.Services,
            new DeleteExcelRowsSettings { Credential = "person", Workbook = workbook, Sheet = "Orders", Matching = [new() { Name = "Order ID", Value = "A-1" }] }, token: Token);
        var file = await ConnectorTestKit.RunNodeAsync<DeleteWorkbookNode>(fixture.Services, new DeleteWorkbookSettings { Credential = "person", Workbook = workbook }, token: Token);
        var none = await ConnectorTestKit.RunNodeAsync<GetExcelRowsNode>(fixture.Services, new GetExcelRowsSettings { Credential = "person", Workbook = workbook, Of = ExcelRowsOf.Table }, token: Token);

        Assert.Equal("1 row would be deleted from Orders (an Execute step deletes nothing).", deleted.Result.Message);
        Assert.Equal("Sales.xlsx would be moved to the recycle bin (an Execute step deletes nothing).", file.Result.Message);
        Assert.Equal(NodeOutcome.Failure, none.Result.Outcome);
        Assert.Equal("Name a table.", none.Result.Message);
        Assert.Equal(4, fixture.Graph.Worksheet(id).Rows.Count);
        Assert.All(fixture.Graph.Requests, r => Assert.StartsWith("GET", r));
    }
    #endregion
}
