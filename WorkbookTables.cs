using System.ComponentModel.DataAnnotations;
using Gears.Data.Tables;
using Gears.Pipelines;

namespace Gears.Connectors.Microsoft365;

/// <summary>Where an Excel data source's tables are: a workbook in OneDrive or SharePoint, and the row its sheets' columns are named in.</summary>
public sealed class WorkbookLocation
{
    /// <summary>What to look for workbooks in.</summary>
    [Display(Name = "Where", Description = "Where to pick the workbook from: a SharePoint site, or the signed-in person's OneDrive.")]
    public MicrosoftDriveSource Where { get; set; } = MicrosoftDriveSource.SharePoint;

    /// <summary>The site to look in.</summary>
    [Display(Name = "Site"), Picks(SettingPicks.Option, Source = Microsoft365Connector.Sites), ShownWhen(nameof(Where), MicrosoftDriveSource.SharePoint)]
    public string Site { get; set; } = "";

    /// <summary>The site's library to look in.</summary>
    [Display(Name = "Library", Description = "The site's document library; empty for its Documents."),
     Picks(SettingPicks.Option, Source = Microsoft365Connector.Drives), ShownWhen(nameof(Where), MicrosoftDriveSource.SharePoint)]
    public string Drive { get; set; } = "";

    /// <summary>The workbook: its drive's id and its own, or its address.</summary>
    [Required, Display(Name = "Workbook", Description = "An .xlsx file. Each of its sheets can be a table."), Picks(SettingPicks.Option, Source = Microsoft365Connector.Workbooks)]
    public string Workbook { get; set; } = "";

    /// <summary>The row with the columns' names, from 1.</summary>
    [Range(1, 1000), Display(Name = "Header row", Description = "The row with the columns' names, in every sheet used. The rows under it are the data.")]
    public int HeaderRow { get; set; } = 1;
}

/// <summary>
/// An Excel workbook in OneDrive or SharePoint as an External Data Source: its sheets are its
/// tables. It takes a person's sign-in only: Microsoft Graph opens no workbook for an app.
/// </summary>
public sealed class ExcelCapability : TableCapability<WorkbookLocation, MicrosoftSignInCredentials>
{
    /// <inheritdoc/>
    public override string Kind => Microsoft365Connector.ExcelKind;

    /// <inheritdoc/>
    public override string Name => "Microsoft Excel";

    /// <inheritdoc/>
    public override string? Description => "A workbook's sheets as tables, in OneDrive or SharePoint, with someone's work or school sign-in.";

    /// <inheritdoc/>
    public override ITableClient Open(WorkbookLocation settings, MicrosoftSignInCredentials credentials, IServiceProvider services)
        => new WorkbookClient(GraphClient.For(credentials, services), settings.Workbook, settings.HeaderRow);
}

/// <summary>The Excel workbooks in the form's drive (its library, else the site's Documents or the signed-in person's OneDrive), or those a search finds.</summary>
public sealed class WorkbookOptions : IConnectorOptions
{
    /// <inheritdoc/>
    public string Key => Microsoft365Connector.Workbooks;

    /// <inheritdoc/>
    public async Task<OptionsPage> ListAsync(OptionsRequest request, IServiceProvider services, CancellationToken token)
    {
        var credentials = PickerForm.Credentials(request, services);
        using var client = GraphClient.For(credentials, services);
        var drive = await PickerForm.DriveAsync(client, request, credentials, token);
        var filter = request.Filter?.Trim();
        var page = await client.SearchAsync(drive, string.IsNullOrEmpty(filter) ? ".xlsx" : filter, request.Cursor, token);
        var found = page.Value;
        // A search doesn't find a file for its first minutes: the top folder's are read as they are.
        if (request.Cursor is null && string.IsNullOrEmpty(filter))
            found = [.. (await client.ChildrenAsync(drive, (await client.RootAsync(drive, token)).Id, null, 200, token)).Value, .. found];
        return new OptionsPage([.. found.Where(IsWorkbook).DistinctBy(i => i.Id).OrderBy(i => i.Name, StringComparer.OrdinalIgnoreCase)
            .Select(i => new OptionItem(ValueOf(i, drive), i.Name, i.WebUrl))], page.NextLink);
    }

    /// <summary>Whether a file is a workbook Graph opens: .xlsx or .xlsm, not the older .xls.</summary>
    internal static bool IsWorkbook(GraphItem item)
        => item.IsFile && (item.Name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) || item.Name.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase));

    /// <summary>What a Workbook setting holds for a file: its drive's id and its own.</summary>
    internal static string ValueOf(GraphItem item, string drive) => $"{item.ParentReference?.DriveId ?? drive}/{item.Id}";
}

/// <summary>What the pickers of what's in the form's <c>workbook</c> share.</summary>
public abstract class InWorkbookOptions : IConnectorOptions
{
    /// <inheritdoc/>
    public abstract string Key { get; }

    /// <summary>The names to pick from.</summary>
    protected abstract Task<IEnumerable<string>> NamesAsync(WorkbookClient client, CancellationToken token);

    /// <inheritdoc/>
    public async Task<OptionsPage> ListAsync(OptionsRequest request, IServiceProvider services, CancellationToken token)
    {
        // Until there's a workbook, or when it's one an item names, there's nothing to list.
        if (PickerForm.Text(request, "workbook") is not { } workbook || !WorkbookClient.IsWorkbook(workbook))
            return new OptionsPage([]);
        using var client = new WorkbookClient(GraphClient.For(PickerForm.Credentials(request, services), services), workbook);
        return new OptionsPage([.. (await NamesAsync(client, token))
            .Where(n => string.IsNullOrWhiteSpace(request.Filter) || n.Contains(request.Filter.Trim(), StringComparison.OrdinalIgnoreCase))
            .Select(n => new OptionItem(n, n))]);
    }
}

/// <summary>The sheets of the form's workbook.</summary>
public sealed class WorksheetOptions : InWorkbookOptions
{
    /// <inheritdoc/>
    public override string Key => Microsoft365Connector.Worksheets;

    /// <inheritdoc/>
    protected override async Task<IEnumerable<string>> NamesAsync(WorkbookClient client, CancellationToken token) => await client.SheetsAsync(token);
}

/// <summary>The Excel tables of the form's workbook.</summary>
public sealed class ExcelTableOptions : InWorkbookOptions
{
    /// <inheritdoc/>
    public override string Key => Microsoft365Connector.Tables;

    /// <inheritdoc/>
    protected override async Task<IEnumerable<string>> NamesAsync(WorkbookClient client, CancellationToken token)
        => (await client.TablesAsync(null, token)).Select(t => t.Name);
}
