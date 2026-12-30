# Gears.Connectors.Microsoft365

Use a OneDrive or a SharePoint document library as connected storage in Gears, and Excel workbooks in them as External Data Sources.

This is the OneDrive and SharePoint connector for Gears, a self-hosted low-code builder for data-driven applications.
Install it from **Administration › Settings › Connectors** in Gears.

> Early and actively evolving, so it may change. It targets `net10.0`.

## What it adds

- **Storage:** a OneDrive or a document library, with Microsoft Graph's delta as its change feed.
- **External Data Source:** an Excel workbook. Each sheet you pick becomes a model, read-only or not.
- **Pickers:** choose sites, libraries, folders, workbooks, sheets and Excel tables from a list.

## Credentials

Add one to the project's Vault:

| Credential | Description |
| --- | --- |
| **Microsoft Entra ID app** | An app registration's client id and secret, with Microsoft Graph application permissions an admin consented to (`Sites.Selected`, or `Sites.ReadWrite.All` / `Files.ReadWrite.All`). |
| **Microsoft sign-in** | Someone signs in once, with Connect. Needs an app registration in Entra ID (a Web platform) with Gears' callback as its redirect URI, and a client secret. |
| **OneDrive personal sign-in** | The same, for a personal Microsoft account's own OneDrive. The app registration must support personal Microsoft accounts. |

Excel needs the **Microsoft sign-in**. Microsoft Graph opens workbooks only for a person with a work or school account, not for an
app or a personal account. The permissions the sign-in asks for already cover it.

## Excel as a data source

One row of each sheet names its columns (the first row, unless you say otherwise), and the rows under it are the records. Dates,
numbers and true or false are read as such, from how the cells are formatted. `.xlsx` and `.xlsm` files work; `.xls` ones don't.

- A column named like an id whose values are all different is the record's key. Without one, the row's number is, and that
  changes when rows above are inserted or deleted.
- Each save changes only the cells it's for, so formulas in other columns stay.
- When a sheet's rows are an Excel table, new rows are added to the table.
- A sheet is read whole, and kept for up to 10 seconds.

## Pipeline nodes

| Node | Description |
| --- | --- |
| **OneDrive and SharePoint: Export as PDF** | Saves a PDF of a Word, Excel, PowerPoint or other file. |
| **OneDrive and SharePoint: Share link** | Makes a link to view or edit a file or folder. |
| **OneDrive and SharePoint: Set columns** | Sets a SharePoint file's or folder's columns. |
| **Excel: Get workbooks** | Finds the workbooks in a OneDrive or a library. |
| **Excel: Delete workbook** | Moves a workbook to the recycle bin. |
| **Excel: Get sheets** | Lists a workbook's sheets. |
| **Excel: Add sheet** | Adds a sheet with its columns, unless there's one of that name already. |
| **Excel: Clear sheet** | Clears a sheet's cells, and keeps its columns' names. |
| **Excel: Delete sheet** | Deletes a sheet, with what's in it. |
| **Excel: Create table** | Makes an Excel table of a sheet's cells. |
| **Excel: Convert table to range** | Makes an Excel table plain cells again. |
| **Excel: Delete table** | Deletes an Excel table, with its rows. |
| **Excel: Get columns** | Lists the columns of a sheet or an Excel table, and their types. |
| **Excel: Get rows** | Reads the rows of a sheet or an Excel table, or those with some values. |
| **Excel: Append row** | Adds a row, or a list of them, at the end. |
| **Excel: Update row** | Changes the rows with the same value in a column. |
| **Excel: Append or update row** | Changes the rows with the same value in a column, or adds one. |
| **Excel: Delete rows** | Deletes rows by their values, or one by its number. |

## Building from source

```bash
dotnet build
dotnet test --project tests/Gears.Connectors.Microsoft365.Tests
```

The tests use a fake service. To run them against the real one too, set `GEARS_MICROSOFT_365`; the comments in `tests/` say what
it holds.

It's built on [Gears.Core](https://github.com/TernaryTech-io/Gears.Core), at the version `GearsCoreVersion` sets in
`Directory.Packages.props`. It calls Microsoft Graph's REST API directly, with no Microsoft SDK.

## License

[Mozilla Public License 2.0](https://github.com/TernaryTech-io/Gears.Connectors.Microsoft365/blob/main/LICENSE). Dependencies keep their own licenses.
