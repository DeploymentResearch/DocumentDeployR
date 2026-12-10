# DocumentDeployR

A PowerShell script that documents a 2Pint Software DeployR server. Run it on the server, and it collects the configuration of DeployR and the rest of the 2Pint stack into a report you can use to write as-built documentation, hand over a deployment, or troubleshoot a server.

Think of it as the DeployR equivalent of DocumentCMCB for Configuration Manager.

## What it documents

The report has one section per area:

| Section | Contents |
| --- | --- |
| 3.1 Servers and infrastructure | FQDN, IP configuration, OS and build, domain, hardware, volumes and free space |
| 3.2 Service ports | Every DeployR, StifleR, 2PXE, iPXE Anywhere, IIS and SQL Server port, whether it is listening, the owning process, and the matching firewall rules |
| 3.3 Certificates | Every thumbprint referenced by the 2Pint products and HTTP.sys bindings, with subject, SAN, issuer, expiry and private key status |
| 4.1 Roles and features | IIS and BranchCache features, BranchCache status and cache settings |
| 4.2 Supporting software | Windows ADK and WinPE add-on versions, and the ADK folders DeployR uses |
| 4.3 Runtimes | PowerShell 7, .NET Framework, .NET, Desktop and ASP.NET Core runtimes, Visual C++ |
| 4.4 Storage layout | Content store, SQL Server, StifleR database and other key folders, with volume and size |
| 5 SQL Server | Instances, edition and patch level, paths, authentication, protocols, startup type, databases, files, administrators and last backups |
| 6.1 and 6.2 iPXE Anywhere and 2PXE | Services, versions, settings, and the 2Pint root CA |
| 6.3 IIS | Sites, bindings, virtual directories and the MIME types needed for the boot files |
| 6.4 Boot scripts | The iPXE Anywhere scripts folder and the script lines that point to the DeployR server |
| 7 StifleR | Components, services, access groups, database paths, dashboard URLs, BackConnectionHostNames, and infrastructure services from the StifleR API |
| 8 DeployR | Version, edition, settings, database connection, bypass authentication, client runtime downloads and last content sync |
| 9 Deployment content | Content store, image files, logs, and from the DeployR database: content items and versions, driver packs, boot images, task sequences with their steps, and recent runs |
| 10 Cloud integration | Entra ID settings, and optionally the app registration and its API permissions |
| 12 Operational procedures | Log locations, event logs with recent errors, scheduled tasks, and patch level |

The report starts with a summary of checks: warnings for things that differ from the recommended build (certificates close to expiry, SQL Server set to Delayed Start or not patched, missing firewall rules, old Windows updates, and more). It ends with a list of the items that still need to be filled in by hand, and of anything the script could not collect.

## Output

Each run creates a time stamped folder (and a zip of it) with one report, in the format you choose:

| Report format | File | Notes |
| --- | --- | --- |
| HTML (default) | `DeployR_Documentation_<server>.html` | Opens in any browser |
| Word | `DeployR_Documentation_<server>.docx` | Cover page, table of contents and page numbers. Written directly, Microsoft Word is not needed |
| PDF | `DeployR_Documentation_<server>.pdf` | Printed with Microsoft Edge or Google Chrome |

If the chosen format can not be created (for example a PDF on a server without a browser or Microsoft Word), the HTML report is written instead.

The folder also contains:

| File | Contents |
| --- | --- |
| `DeployR_Documentation_<server>.json` | The same data, for use in other tools (optional) |
| `DeployR_Documentation_<server>.log` | Log in CMTrace format: environment, section timings, checks, and full error details |
| `Registry_2PintSoftware.csv` | Every value under `HKLM\SOFTWARE\2Pint Software` |
| `DeployR_Database_Schema.csv` | Tables and columns of the DeployR database |

## Requirements

- Run on the DeployR server, as administrator
- 64-bit Windows PowerShell 5.1 or PowerShell 7
- The options window needs the Desktop Experience. On Server Core, set `$ShowUI = $false`
- PDF report: Microsoft Edge or Google Chrome. Microsoft Word is used instead when neither is found
- Optional: the Graph PowerShell Module (`Microsoft.Graph.Applications`) to document the Entra ID app registration
- Optional: `sqlite3.exe` to list the database tables when DeployR uses SQLite

## Usage

1. Download `DocumentDeployR.ps1` to the DeployR server, and unblock it if needed: `Unblock-File .\DocumentDeployR.ps1`
2. Start PowerShell as administrator and run:

```powershell
.\DocumentDeployR.ps1
```

3. In the options window, enter the customer name, choose the report format (HTML, Word or PDF) and what to collect, and click Start. Hover over an option for details.

When the script is done, it shows where the report is saved, with an Open folder button that opens the output folder in Explorer. Without the options window, the paths are shown in the console.

The window is filled in from the settings at the top of the script, so set your usual values there (for example `$PreparedBy` and `$AdditionalPaths`). To run without the window, for example in a remote session or on Server Core, set `$ShowUI = $false` and the script uses the settings as they are.

## Settings

All settings are variables at the top of the script, and most of them are also in the options window. The most useful ones:

| Setting | Default | Description |
| --- | --- | --- |
| `$ShowUI` | `$true` | Shows the options window at start |
| `$CustomerName` | `CUSTOMER` | Shown in the report header and on the cover page |
| `$PreparedBy` | (empty) | Your name and company, shown on the cover page |
| `$ReportFormat` | `HTML` | `HTML`, `Word` or `PDF`. One report is written, in this format |
| `$ExportJson` | `$true` | Also exports the collected data as JSON |
| `$PaperSize` | `Letter` | `Letter` or `A4`, landscape, for the Word and PDF reports |
| `$OutputRoot` | `Downloads\DeployR_Documentation` | Where the output folders are created |
| `$MeasureFolderSizes` | `$true` | Measures folder sizes. Can take a few minutes on a large content store |
| `$QuerySQL` | `$true` | Queries the local SQL Server instances |
| `$DocumentDeployRObjects` | `$true` | Reads content items, boot images and task sequences from the DeployR database |
| `$IncludeBuiltInObjects` | `$false` | Includes the objects that ship with DeployR |
| `$QueryStifleRApi` | `$true` | Reads the infrastructure services from the StifleR API |
| `$GatherEntraAppPermissions` | `$false` | Signs in to Microsoft Graph to document the DeployR app registration |
| `$WriteLog` | `$true` | Writes the log file |
| `$VerboseLogging` | `$false` | Adds SQL queries, row counts and column types to the log, for troubleshooting the script |

## Read only

The script does not change any setting, service or file outside its output folder. It does open read-only SQL connections, calls the StifleR API with the credentials of the account running the script, and, only when `$GatherEntraAppPermissions` is enabled, signs in to Microsoft Graph.

## Handling the report

Secrets are never exported, and this can not be turned off:

| Information | Handling |
| --- | --- |
| Infrastructure private keys and registration hashes | Redacted |
| DeployR client passcode | Redacted |
| 2PXE, iPXE Anywhere and StifleR license keys | Redacted |
| Passwords, including in connection strings | Redacted |
| Entra ID client secrets | Not read (only the number of secrets is reported) |
| API keys and access tokens | Redacted |
| Certificate private keys | Not read (only whether a certificate has one) |
| Command lines, script lines and scheduled task actions that pass a password, passcode or token | Redacted completely |
| Binary registry values | Not exported |
| Task sequence step settings in the DeployR database | Not read (they can contain domain join passwords) |

Redacted values show as `(redacted)`, so the report still shows that a value is set. The report still contains server names, IP addresses, certificate thumbprints, group names and tenant IDs, so share it the same way you share the final customer documentation.

## Known limitations

- The HTTP.sys certificate bindings are read from `netsh http show sslcert`, which expects English output
- Content items, boot images and task sequences are only read when DeployR uses SQL Server. With SQLite, document them from the dashboard
- Some values do not have fixed names across product versions (StifleR access groups, bypass authentication, Entra ID settings), so the script matches them by pattern. Confirm them in the dashboard
- Numeric values in section 9 (such as content item type and purpose) are DeployR internal values. Compare a few rows with the dashboard to name them
- Word asks to update the fields when the document is opened. Click Yes to build the table of contents. The tables with the most columns (such as content item versions) are dense in Word and PDF, the HTML report is easier to read for those

## Troubleshooting

If a section is listed under "Issues during collection", set `$VerboseLogging = $true`, run the script again, and open the log with CMTrace. Each error is logged with the exception type, the failing statement and line number, and the script stack trace.

## Author

Johan Arwidmark, [deploymentresearch.com](https://deploymentresearch.com)

- [LinkedIn](https://www.linkedin.com/in/jarwidmark)
- [DRFiles on GitHub](https://github.com/DeploymentResearch/DRFiles)

## License

MIT. This script is provided "AS IS" with no warranties, confers no rights and is not supported by the author. It is a community script, not an official 2Pint Software product.
