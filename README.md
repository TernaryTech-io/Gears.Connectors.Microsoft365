# Gears.Connectors.Microsoft365

Use a OneDrive or a SharePoint document library as connected storage in Gears.

This is the OneDrive and SharePoint connector for Gears, a self-hosted low-code builder for data-driven applications.
Install it from **Administration › Settings › Connectors** in Gears.

> Early and actively evolving, so it may change. It targets `net10.0`.

## What it adds

- **Storage:** a OneDrive or a document library, with Microsoft Graph's delta as its change feed.
- **Pickers:** choose sites, libraries and folders from a list.

## Credentials

Add one to the project's Vault:

| Credential | Description |
| --- | --- |
| **Microsoft Entra ID app** | An app registration's client id and secret, with Microsoft Graph application permissions an admin consented to (`Sites.Selected`, or `Sites.ReadWrite.All` / `Files.ReadWrite.All`). |
| **Microsoft sign-in** | Someone signs in once, with Connect. Needs an app registration in Entra ID (a Web platform) with Gears' callback as its redirect URI, and a client secret. |
| **OneDrive personal sign-in** | The same, for a personal Microsoft account's own OneDrive. The app registration must support personal Microsoft accounts. |

## Pipeline nodes

| Node | Description |
| --- | --- |
| **OneDrive and SharePoint: Export as PDF** | Saves a PDF of a Word, Excel, PowerPoint or other file. |
| **OneDrive and SharePoint: Share link** | Makes a link to view or edit a file or folder. |
| **OneDrive and SharePoint: Set columns** | Sets a SharePoint file's or folder's columns. |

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
