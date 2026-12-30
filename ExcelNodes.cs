using System.ComponentModel.DataAnnotations;
using System.Text.Json;
using System.Text.Json.Nodes;
using Gears.Data.Tables;
using Gears.Pipelines;
using Gears.Pipelines.Data;
using Gears.Pipelines.Standard;

namespace Gears.Connectors.Microsoft365;

/// <summary>What every Excel node's settings have: the credential, and where workbooks are.</summary>
public abstract class ExcelNodeSettings
{
    /// <summary>The Microsoft sign-in.</summary>
    [Required, Display(Name = "Credential", Description = "Someone's work or school sign-in: Microsoft opens workbooks for nothing else."),
     Picks(SettingPicks.Credential, Kinds = Microsoft365Connector.ExcelCredentialKinds)]
    public string Credential { get; set; } = "";

    /// <summary>What to look for workbooks in.</summary>
    [Display(Name = "Where", Description = "A SharePoint site, or the signed-in person's OneDrive.")]
    public MicrosoftDriveSource Where { get; set; } = MicrosoftDriveSource.SharePoint;

    /// <summary>The site to look in.</summary>
    [Display(Name = "Site"), Picks(SettingPicks.Option, Source = Microsoft365Connector.Sites), ShownWhen(nameof(Where), MicrosoftDriveSource.SharePoint)]
    public string? Site { get; set; }

    /// <summary>The site's library to look in.</summary>
    [Display(Name = "Library", Description = "The site's document library; empty for its Documents."),
     Picks(SettingPicks.Option, Source = Microsoft365Connector.Drives), ShownWhen(nameof(Where), MicrosoftDriveSource.SharePoint)]
    public string? Drive { get; set; }
}

/// <summary>What the Excel nodes on one workbook have.</summary>
public abstract class WorkbookNodeSettings : ExcelNodeSettings
{
    /// <summary>The workbook.</summary>
    [Required, Display(Name = "Workbook", Description = "An .xlsx file: pick one, or give its address, or the workbook value Get workbooks gives."),
     Picks(SettingPicks.Option, Source = Microsoft365Connector.Workbooks)]
    public string Workbook { get; set; } = "";
}

/// <summary>What the Excel nodes on one sheet have.</summary>
public abstract class WorksheetNodeSettings : WorkbookNodeSettings
{
    /// <summary>The sheet's name.</summary>
    [Required, Display(Name = "Sheet"), Picks(SettingPicks.Option, Source = Microsoft365Connector.Worksheets)]
    public string Sheet { get; set; } = "";
}

/// <summary>What the Excel nodes on one Excel table have.</summary>
public abstract class ExcelTableNodeSettings : WorkbookNodeSettings
{
    /// <summary>The table's name.</summary>
    [Required, Display(Name = "Table"), Picks(SettingPicks.Option, Source = Microsoft365Connector.Tables)]
    public string Table { get; set; } = "";
}

/// <summary>Whose rows an Excel node works on.</summary>
public enum ExcelRowsOf
{
    /// <summary>A sheet's.</summary>
    Sheet,
    /// <summary>An Excel table's: a named range with a header row of its own.</summary>
    Table
}

/// <summary>What the Excel nodes on rows have.</summary>
public abstract class ExcelRowsSettings : WorkbookNodeSettings
{
    /// <summary>Whether the rows are a sheet's or an Excel table's.</summary>
    [Display(Name = "Rows of", Description = "A sheet, or an Excel table in one (Insert > Table).")]
    public ExcelRowsOf Of { get; set; } = ExcelRowsOf.Sheet;

    /// <summary>The sheet's name.</summary>
    [Display(Name = "Sheet"), Picks(SettingPicks.Option, Source = Microsoft365Connector.Worksheets), ShownWhen(nameof(Of), ExcelRowsOf.Sheet)]
    public string? Sheet { get; set; }

    /// <summary>The row with the columns' names.</summary>
    [Range(1, 1000), Display(Name = "Header row", Description = "The row with the columns' names."), ShownWhen(nameof(Of), ExcelRowsOf.Sheet)]
    public int HeaderRow { get; set; } = 1;

    /// <summary>The Excel table's name.</summary>
    [Display(Name = "Table"), Picks(SettingPicks.Option, Source = Microsoft365Connector.Tables), ShownWhen(nameof(Of), ExcelRowsOf.Table)]
    public string? Table { get; set; }
}

/// <summary>What the Excel nodes share: the credential, and clients for the workbook and for the drive it's in.</summary>
public abstract class ExcelNode<TSettings>(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options)
    : TableNode<TSettings>(options) where TSettings : ExcelNodeSettings, new()
{
    /// <summary>The node's credential.</summary>
    protected MicrosoftSignInCredentials Credential => credentials.Get<MicrosoftSignInCredentials>(Settings.Credential);

    /// <summary>A client for the drives workbooks are in.</summary>
    protected GraphClient Graph() => GraphClient.For(Credential, services);

    /// <summary>A workbook, from its setting.</summary>
    /// <exception cref="TableActionException">It isn't one.</exception>
    protected static string WorkbookOf(NodeContext context, string workbook)
        => Render(context, workbook) is var text && WorkbookClient.IsWorkbook(text) ? text
            : throw new TableActionException(text.Length == 0 ? "Pick a workbook." : $"{text} isn't a workbook's address or ids.");

    /// <summary>A client for a workbook.</summary>
    protected WorkbookClient Open(string workbook, int headerRow = 1, bool excelTables = false) => new(Graph(), workbook, headerRow, excelTables);

    /// <summary>A name from its setting.</summary>
    /// <exception cref="TableActionException">There's none.</exception>
    protected static string Named(NodeContext context, string? name, string what)
        => Render(context, name) is { Length: > 0 } text ? text : throw new TableActionException($"Name a {what}.");

    /// <inheritdoc/>
    protected override bool Refused(Exception e) => e is GraphException;
}

/// <summary>What the Excel nodes on rows share: the workbook opened on the sheet or the Excel table the settings name.</summary>
public abstract class ExcelRowsNode<TSettings>(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options)
    : ExcelNode<TSettings>(credentials, services, options) where TSettings : ExcelRowsSettings, new()
{
    /// <inheritdoc/>
    protected sealed override async Task<NodeResult> RunTableAsync(NodeContext context)
    {
        var workbook = WorkbookOf(context, Settings.Workbook);
        var ofTable = Settings.Of == ExcelRowsOf.Table;
        var name = ofTable ? Named(context, Settings.Table, "table") : Named(context, Settings.Sheet, "sheet");
        using var client = Open(workbook, Settings.HeaderRow, ofTable);
        return await RunRowsAsync(context, client, workbook, name);
    }

    /// <summary>What the node does with the rows.</summary>
    /// <param name="context">The item.</param>
    /// <param name="client">The workbook, whose names are sheets' or Excel tables'.</param>
    /// <param name="workbook">The workbook's setting.</param>
    /// <param name="name">The sheet or Excel table.</param>
    protected abstract Task<NodeResult> RunRowsAsync(NodeContext context, ITableClient client, string workbook, string name);
}

#region Workbooks
/// <summary>The Get workbooks node's settings.</summary>
public sealed class GetWorkbooksSettings : ExcelNodeSettings
{
    /// <summary>Text the names have in them.</summary>
    [Display(Name = "Name has", Description = "Only workbooks whose names have this in them."), Picks(SettingPicks.Template)]
    public string? NameContains { get; set; }

    /// <summary>The most workbooks to find.</summary>
    [Range(1, 1000), Display(Name = "At most")]
    public int Limit { get; set; } = 100;

    /// <summary>The value the workbooks go into.</summary>
    [Display(Name = "Into", Description = "The value the list goes into: each with its name, link, when it changed, and workbook, which the other Excel nodes take.")]
    public string Into { get; set; } = "workbooks";
}

/// <summary>Finds workbooks in a drive, by name, into a list on the item.</summary>
[NodeType("Excel: Get workbooks", Key = "excel.get-workbooks", Category = "Excel",
    Description = "Finds the workbooks in a OneDrive or a SharePoint library, into a list on the item.")]
public sealed class GetWorkbooksNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelNode<GetWorkbooksSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override async Task<NodeResult> RunTableAsync(NodeContext context)
    {
        // The same drive the workbook picker looks in.
        var form = new OptionsRequest(new JsonObject { ["where"] = Settings.Where.ToString(), ["site"] = Render(context, Settings.Site), ["drive"] = Render(context, Settings.Drive) });
        using var graph = Graph();
        var drive = await PickerForm.DriveAsync(graph, form, Credential, context.Cancellation);
        var name = Render(context, Settings.NameContains);
        var limit = Math.Clamp(Settings.Limit, 1, 1000);
        var found = new JsonArray();
        string? cursor = null;
        do
        {
            var page = await graph.SearchAsync(drive, name.Length == 0 ? ".xlsx" : name, cursor, context.Cancellation);
            foreach (var file in page.Value.Where(WorkbookOptions.IsWorkbook).Where(f => f.Name.Contains(name, StringComparison.OrdinalIgnoreCase)).Take(limit - found.Count))
                found.Add(new JsonObject
                {
                    ["workbook"] = WorkbookOptions.ValueOf(file, drive),
                    ["id"] = file.Id,
                    ["name"] = file.Name,
                    ["modified"] = file.LastModifiedDateTime,
                    ["webUrl"] = file.WebUrl
                });
            cursor = page.NextLink;
        } while (cursor is not null && found.Count < limit);
        context.State.Set(Settings.Into, found);
        return Success($"Found {found.Count} workbook{(found.Count == 1 ? "" : "s")}.");
    }
}

/// <summary>The Delete workbook node's settings.</summary>
public sealed class DeleteWorkbookSettings : WorkbookNodeSettings;

/// <summary>Moves a workbook to the recycle bin.</summary>
[NodeType("Excel: Delete workbook", Key = "excel.delete-workbook", Category = "Excel",
    Description = "Moves a workbook to the recycle bin.")]
public sealed class DeleteWorkbookNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelNode<DeleteWorkbookSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override async Task<NodeResult> RunTableAsync(NodeContext context)
    {
        using var graph = Graph();
        var (drive, id) = await WorkbookClient.FindAsync(graph, WorkbookOf(context, Settings.Workbook), context.Cancellation);
        var file = await graph.GetAsync(drive, id, context.Cancellation);
        if (file is null)
            return Success("It's gone already.");
        // Ids can be any file's: this node deletes workbooks.
        if (!WorkbookOptions.IsWorkbook(file))
            return Failure($"{file.Name} isn't an Excel workbook, so it wasn't deleted.");
        if (DryRun)
            return Success($"{file.Name} would be moved to the recycle bin (an Execute step deletes nothing).");
        await graph.DeleteAsync(drive, id, context.Cancellation);
        return Success($"Moved {file.Name} to the recycle bin.");
    }
}

#endregion

#region Sheets
/// <summary>The Get sheets node's settings.</summary>
public sealed class GetWorksheetsSettings : WorkbookNodeSettings
{
    /// <summary>The value the sheets' names go into.</summary>
    [Display(Name = "Into", Description = "The value the list of the sheets' names goes into.")]
    public string Into { get; set; } = "sheets";
}

/// <summary>Lists a workbook's sheets.</summary>
[NodeType("Excel: Get sheets", Key = "excel.get-sheets", Category = "Excel",
    Description = "Lists a workbook's sheets by name, into a list on the item.")]
public sealed class GetWorksheetsNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelNode<GetWorksheetsSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override async Task<NodeResult> RunTableAsync(NodeContext context)
    {
        using var client = Open(WorkbookOf(context, Settings.Workbook));
        var names = await client.SheetsAsync(context.Cancellation);
        context.State.Set(Settings.Into, new JsonArray([.. names.Select(n => (JsonNode)n)]));
        return Success($"The workbook has {names.Count} sheet{(names.Count == 1 ? "" : "s")}.");
    }
}

/// <summary>The Add sheet node's settings.</summary>
public sealed class AddWorksheetSettings : WorkbookNodeSettings
{
    /// <summary>The sheet's name.</summary>
    [Required, Display(Name = "Name"), Picks(SettingPicks.Template)]
    public string Name { get; set; } = "";

    /// <summary>Its columns' names.</summary>
    [Display(Name = "Columns", Description = "Its columns' names, in its first row."), Picks(SettingPicks.Names)]
    public List<string> Columns { get; set; } = [];
}

/// <summary>Adds a sheet to a workbook, unless there's one of that name.</summary>
[NodeType("Excel: Add sheet", Key = "excel.add-sheet", Category = "Excel",
    Description = "Adds a sheet with its columns to a workbook, unless there's one of that name already.")]
public sealed class AddWorksheetNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelNode<AddWorksheetSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override async Task<NodeResult> RunTableAsync(NodeContext context)
    {
        var name = Named(context, Settings.Name, "sheet");
        using var client = Open(WorkbookOf(context, Settings.Workbook));
        if ((await client.SheetsAsync(context.Cancellation)).Contains(name, StringComparer.OrdinalIgnoreCase))
            return Success($"{name} is there already.");
        if (DryRun)
            return Success($"{name} would be made (an Execute step makes nothing).");
        await client.AddSheetAsync(name, [.. Settings.Columns.Select(c => Render(context, c)).Where(c => c.Length > 0)], context.Cancellation);
        return Success($"Made {name}.");
    }
}

/// <summary>The Clear sheet node's settings.</summary>
public sealed class ClearWorksheetSettings : WorksheetNodeSettings
{
    /// <summary>Whether the header row stays.</summary>
    [Display(Name = "Keep the header row")]
    public bool KeepHeader { get; set; } = true;

    /// <summary>The row with the columns' names.</summary>
    [Range(1, 1000), Display(Name = "Header row", Description = "The row with the columns' names."), ShownWhen(nameof(KeepHeader), true)]
    public int HeaderRow { get; set; } = 1;
}

/// <summary>Clears a sheet's cells, leaving how they're formatted.</summary>
[NodeType("Excel: Clear sheet", Key = "excel.clear-sheet", Category = "Excel",
    Description = "Clears a sheet's cells, leaving how they're formatted and, unless told otherwise, its columns' names.")]
public sealed class ClearWorksheetNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelNode<ClearWorksheetSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override async Task<NodeResult> RunTableAsync(NodeContext context)
    {
        var name = Named(context, Settings.Sheet, "sheet");
        if (DryRun)
            return Success($"{name} would be cleared (an Execute step clears nothing).");
        using var client = Open(WorkbookOf(context, Settings.Workbook), Settings.HeaderRow);
        await client.ClearAsync(name, Settings.KeepHeader, context.Cancellation);
        return Success($"Cleared {name}.");
    }
}

/// <summary>The Delete sheet node's settings.</summary>
public sealed class DeleteWorksheetSettings : WorksheetNodeSettings;

/// <summary>Deletes a sheet, with what's in it.</summary>
[NodeType("Excel: Delete sheet", Key = "excel.delete-sheet", Category = "Excel",
    Description = "Deletes a sheet from a workbook, with what's in it.")]
public sealed class DeleteWorksheetNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelNode<DeleteWorksheetSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override async Task<NodeResult> RunTableAsync(NodeContext context)
    {
        var name = Named(context, Settings.Sheet, "sheet");
        if (DryRun)
            return Success($"{name} would be deleted (an Execute step deletes nothing).");
        using var client = Open(WorkbookOf(context, Settings.Workbook));
        await client.DeleteSheetAsync(name, context.Cancellation);
        return Success($"Deleted {name}.");
    }
}

#endregion

#region Excel tables
/// <summary>The Create table node's settings.</summary>
public sealed class CreateExcelTableSettings : WorksheetNodeSettings
{
    /// <summary>The cells it's made of.</summary>
    [Display(Name = "Cells", Description = "The cells, their header row first: A1:D20. Empty for all the sheet uses."), Picks(SettingPicks.Template)]
    public string? Address { get; set; }

    /// <summary>The table's name.</summary>
    [Display(Name = "Name", Description = "The table's name; empty for Excel's own (Table1)."), Picks(SettingPicks.Template)]
    public string? Name { get; set; }

    /// <summary>The value the table's name goes into.</summary>
    [Display(Name = "Into", Description = "The value the table's name goes into.")]
    public string Into { get; set; } = "table";
}

/// <summary>Makes an Excel table of a sheet's cells.</summary>
[NodeType("Excel: Create table", Key = "excel.create-table", Category = "Excel",
    Description = "Makes an Excel table of a sheet's cells, whose first row has the columns' names.")]
public sealed class CreateExcelTableNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelNode<CreateExcelTableSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override async Task<NodeResult> RunTableAsync(NodeContext context)
    {
        var sheet = Named(context, Settings.Sheet, "sheet");
        var name = Render(context, Settings.Name);
        if (DryRun)
            return Success($"{(name.Length == 0 ? "A table" : name)} would be made in {sheet} (an Execute step makes nothing).");
        using var client = Open(WorkbookOf(context, Settings.Workbook));
        var made = await client.AddTableAsync(sheet, Render(context, Settings.Address), name, context.Cancellation);
        context.State.Set(Settings.Into, made);
        return Success($"Made the table {made} in {sheet}.");
    }
}

/// <summary>The Convert table to range node's settings.</summary>
public sealed class ConvertExcelTableSettings : ExcelTableNodeSettings;

/// <summary>Makes an Excel table plain cells again.</summary>
[NodeType("Excel: Convert table to range", Key = "excel.convert-table", Category = "Excel",
    Description = "Makes an Excel table plain cells again. They keep their values.")]
public sealed class ConvertExcelTableNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelNode<ConvertExcelTableSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override async Task<NodeResult> RunTableAsync(NodeContext context)
    {
        var name = Named(context, Settings.Table, "table");
        if (DryRun)
            return Success($"{name} would be made plain cells (an Execute step changes nothing).");
        using var client = Open(WorkbookOf(context, Settings.Workbook));
        await client.ConvertToRangeAsync(name, context.Cancellation);
        return Success($"{name} is plain cells now.");
    }
}

/// <summary>The Delete table node's settings.</summary>
public sealed class DeleteExcelTableSettings : ExcelTableNodeSettings;

/// <summary>Deletes an Excel table, with its rows.</summary>
[NodeType("Excel: Delete table", Key = "excel.delete-table", Category = "Excel",
    Description = "Deletes an Excel table, with its rows.")]
public sealed class DeleteExcelTableNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelNode<DeleteExcelTableSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override async Task<NodeResult> RunTableAsync(NodeContext context)
    {
        var name = Named(context, Settings.Table, "table");
        if (DryRun)
            return Success($"{name} would be deleted (an Execute step deletes nothing).");
        using var client = Open(WorkbookOf(context, Settings.Workbook));
        await client.DeleteTableAsync(name, context.Cancellation);
        return Success($"Deleted {name}.");
    }
}

#endregion

#region Rows
/// <summary>The Get columns node's settings.</summary>
public sealed class GetExcelColumnsSettings : ExcelRowsSettings
{
    /// <summary>The value the columns go into.</summary>
    [Display(Name = "Into", Description = "The value the list of columns goes into: each with its name and type.")]
    public string Into { get; set; } = "columns";
}

/// <summary>Lists a sheet's or an Excel table's columns.</summary>
[NodeType("Excel: Get columns", Key = "excel.get-columns", Category = "Excel",
    Description = "Lists a sheet's or an Excel table's columns, and what their values are, into a list on the item.")]
public sealed class GetExcelColumnsNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelRowsNode<GetExcelColumnsSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override async Task<NodeResult> RunRowsAsync(NodeContext context, ITableClient client, string workbook, string name)
    {
        var columns = TableSchema.Describe(await client.ReadAsync(name, context.Cancellation));
        context.State.Set(Settings.Into, new JsonArray([.. columns.Select(c => (JsonNode)new JsonObject { ["name"] = c.Name, ["type"] = JsonNamingPolicy.CamelCase.ConvertName(c.Type.ToString()) })]));
        return Success($"{name} has {columns.Count} column{(columns.Count == 1 ? "" : "s")}.");
    }
}

/// <summary>The Get rows node's settings.</summary>
public sealed class GetExcelRowsSettings : ExcelRowsSettings
{
    /// <summary>The values the rows' columns have.</summary>
    [Display(Name = "Where", Description = "Only rows with these values in these columns; none for every row."), Picks(SettingPicks.Pairs)]
    public List<NamedValue> Matching { get; set; } = [];

    /// <summary>The most rows to get.</summary>
    [Range(1, 100_000), Display(Name = "At most")]
    public int Limit { get; set; } = 1000;

    /// <summary>The value the rows go into.</summary>
    [Display(Name = "Into", Description = "The value the list of rows goes into: each with its columns' values, and rowNumber.")]
    public string Into { get; set; } = "rows";
}

/// <summary>Reads the rows of a sheet or an Excel table into a list on the item.</summary>
[NodeType("Excel: Get rows", Key = "excel.get-rows", Category = "Excel",
    Description = "Reads the rows of a sheet or an Excel table, or those with some values, into a list on the item.")]
public sealed class GetExcelRowsNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelRowsNode<GetExcelRowsSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override Task<NodeResult> RunRowsAsync(NodeContext context, ITableClient client, string workbook, string name)
        => GetRowsAsync(context, client, name, Settings.Matching, Settings.Limit, Settings.Into);
}

/// <summary>What the Excel nodes that write rows have.</summary>
public abstract class WriteExcelRowsSettings : ExcelRowsSettings
{
    /// <summary>The columns' values.</summary>
    [Display(Name = "Values", Description = "Each column's name and value, from text or {{ }}. With none, the item's own values go to the columns of their names."), Picks(SettingPicks.Pairs)]
    public List<NamedValue> Values { get; set; } = [];

    /// <summary>A list of rows on the item, instead of one row.</summary>
    [Display(Name = "Rows", Description = "To write many rows: the item's value with the list of them, each with its values by column. Values isn't used then."), Picks(SettingPicks.Template)]
    public string? Rows { get; set; }
}

/// <summary>The Append row node's settings.</summary>
public sealed class AppendExcelRowSettings : WriteExcelRowsSettings;

/// <summary>Adds rows at the end of a sheet or an Excel table.</summary>
[NodeType("Excel: Append row", Key = "excel.append-row", Category = "Excel",
    Description = "Adds a row, or a list of them, at the end of a sheet or an Excel table.")]
public sealed class AppendExcelRowNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelRowsNode<AppendExcelRowSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override Task<NodeResult> RunRowsAsync(NodeContext context, ITableClient client, string workbook, string name)
        => AppendAsync(context, client, workbook, name, Rows(context, Settings.Rows, Settings.Values));
}

/// <summary>The Update row and Append or update row nodes' settings.</summary>
public sealed class UpdateExcelRowSettings : WriteExcelRowsSettings
{
    /// <summary>The column to match rows by.</summary>
    [Required, Display(Name = "Match by", Description = "The column that says which rows to change: those with the same value there. The value is one of those written."), Picks(SettingPicks.Template)]
    public string Match { get; set; } = "";
}

/// <summary>Changes the rows that have a value in a column.</summary>
[NodeType("Excel: Update row", Key = "excel.update-row", Category = "Excel",
    Description = "Changes the rows of a sheet or an Excel table that have the same value in a column. Columns not given stay as they are.")]
public sealed class UpdateExcelRowNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelRowsNode<UpdateExcelRowSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override Task<NodeResult> RunRowsAsync(NodeContext context, ITableClient client, string workbook, string name)
        => UpdateAsync(context, client, workbook, name, Rows(context, Settings.Rows, Settings.Values), Render(context, Settings.Match), append: false);
}

/// <summary>Changes the rows that have a value in a column, or adds one when there's none.</summary>
[NodeType("Excel: Append or update row", Key = "excel.append-or-update-row", Category = "Excel",
    Description = "Changes the rows of a sheet or an Excel table that have the same value in a column, or adds a row when none has it.")]
public sealed class UpsertExcelRowNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelRowsNode<UpdateExcelRowSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override Task<NodeResult> RunRowsAsync(NodeContext context, ITableClient client, string workbook, string name)
        => UpdateAsync(context, client, workbook, name, Rows(context, Settings.Rows, Settings.Values), Render(context, Settings.Match), append: true);
}

/// <summary>The Delete rows node's settings.</summary>
public sealed class DeleteExcelRowsSettings : ExcelRowsSettings
{
    /// <summary>The values the rows' columns have.</summary>
    [Display(Name = "Where", Description = "Delete the rows with these values in these columns."), Picks(SettingPicks.Pairs)]
    public List<NamedValue> Matching { get; set; } = [];

    /// <summary>One row's number.</summary>
    [Display(Name = "Row number", Description = "Delete one row by its number in the sheet, as Get rows gives it: {{ row.rowNumber }}."), Picks(SettingPicks.Template)]
    public string? RowNumber { get; set; }
}

/// <summary>Deletes rows of a sheet or an Excel table, by their values or by number.</summary>
[NodeType("Excel: Delete rows", Key = "excel.delete-rows", Category = "Excel",
    Description = "Deletes the rows of a sheet or an Excel table with some values, or one by its number. The rows below move up.")]
public sealed class DeleteExcelRowsNode(IConnectorCredentials credentials, IServiceProvider services, NodeRunOptions? options = null)
    : ExcelRowsNode<DeleteExcelRowsSettings>(credentials, services, options)
{
    /// <inheritdoc/>
    protected override Task<NodeResult> RunRowsAsync(NodeContext context, ITableClient client, string workbook, string name)
        => DeleteAsync(context, client, workbook, name, Settings.Matching, Render(context, Settings.RowNumber));
}
#endregion
