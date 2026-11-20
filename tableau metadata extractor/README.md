# Tableau Metadata Extractor

A Windows desktop and Python CLI application for extracting Tableau workbook and published-data-source metadata and exporting it to formatted Excel workbooks.

> Security: never commit Tableau PAT secrets, passwords, downloaded Tableau content, or generated reports. The included configuration files are credential-free templates.

## What the application does

The application supports:

- Tableau Cloud / Tableau Server access using a Personal Access Token (PAT)
- Offline processing of `.twb`, `.twbx`, `.tds`, and `.tdsx` files
- Workbook and published-datasource metadata extraction
- Formatted Excel reporting
- Combining multiple metadata workbooks
- A Streamlit web interface embedded in a Windows desktop window
- Command-line processing
- Standalone Windows executable creation with PyInstaller

Generated Excel workbooks can contain:

- `Summary`
- `Data Source`
- `Tables`
- `Columns`
- `Relationships`
- `Worksheets`
- `Sheet Level Filters`
- `Data source level filters`

Generated files are normally written below `Extracted/workbooks`, `Extracted/data source`, or `Extracted/combined`, depending on the workflow.

## Delivery contents

| Path | Purpose |
|---|---|
| `desktop_launcher.py` | Primary Windows desktop entry point; starts Streamlit locally and opens a PyWebView window |
| `tableau_app.py` | Streamlit authentication and online/offline mode-selection entry point |
| `tableau_ui_enhanced.py` | Main extraction and combining interface |
| `Modules/` | Extraction, Tableau API, XML parsing, preparation, Excel, and file-operation modules |
| `Modules/metadata/` | Sheet-specific Excel data preparers |
| `summary_cli.py` | Standalone workbook summary-to-Excel utility |
| `Modules/tableau_metadata_extractor.py` | Reusable Python API and file/directory CLI |
| `tableau_analyzer.py` | Alternate Tableau XML/archive analysis helper |
| `Tableau_Metadata_Extract_New (1).py` | Legacy Tkinter desktop implementation; use the Streamlit/PyWebView application as the supported UI |
| `build_exe.ps1` | PyInstaller Windows build script |
| `TableauMetadataExtractor.spec` | Generated PyInstaller specification |
| `.streamlit/config.toml` | Streamlit host, port, theme, and browser settings |
| `assets/` | Application and brand images |
| `requirements.txt` | UTF-8 pip dependency list |
| `requirements.source.txt` | Original dependency file retained for handover reference |
| `test_excel.py`, `test_combine_direct.py` | Placeholder test files; they currently contain no test cases |

## System requirements

Recommended and build-verified versions:

- Windows 10 or Windows 11
- Python 3.10–3.12
- Microsoft WebView2 Runtime for the desktop window
- 64-bit Python recommended
- Tableau Server or Tableau Cloud account for online mode
- Tableau Personal Access Token enabled for online mode
- Network access to the Tableau REST API
- Microsoft Excel or Excel-compatible software for reports
- Internet access to install Python packages

Package versions of significance:

- `streamlit==1.45.1`
- `tableauserverclient==0.38`
- `pywebview==6.0`
- `pandas==2.3.1`
- `openpyxl==3.1.5`
- `pyinstaller==6.15.0`
- `watchdog==6.0.0`
- `tornado==6.5.1`
- `requests==2.32.4`

The complete dependency list is in `requirements.txt`.

## Initial setup

Open PowerShell in this folder, then run:

```powershell
py -3.11 -m venv .venv
Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

If Python 3.11 is unavailable, use Python 3.10 or 3.12 instead.

## Run the desktop-style application

From the project folder:

```powershell
python desktop_launcher.py
```

The launcher:

1. Starts a local Streamlit server on an available port.
2. Opens a PyWebView desktop window.
3. Uses only `127.0.0.1`, not public host binding.
4. Writes `launcher.log` beside the application or in LocalAppData if the location is not writable.

Alternatively, run the Streamlit UI directly:

```powershell
python -m streamlit run tableau_app.py
```

It normally opens at `http://127.0.0.1:8501`.

## Configure Tableau online mode

Online access is initiated through the UI. Supply:

- Server URL: for Tableau Cloud, use `https://<tenant>.online.tableau.com/`
- Site ID/content URL
- PAT name
- PAT secret

Credentials are not saved by the UI into the shared package. A credential template is available in `Modules/config.json` and the root `config.json`.

Before sharing or deploying, fill `Modules/config.json` only on a trusted machine, or prefer the UI login. The PAT secret should be rotated periodically and must not be sent over email or source-control systems.

## Offline use

Use the UI's offline mode and choose one or more `.twb`, `.twbx`, `.tds`, or `.tdsx` files.

For the core CLI:

```powershell
python Modules/tableau_metadata_extractor.py ".\path\workbook.twbx" -o ".\output"
```

Process a directory:

```powershell
python Modules/tableau_metadata_extractor.py ".\input-folder" -o ".\output" -r
```

CLI arguments:

- positional path: one Tableau file or one directory
- `-o`, `--output`: output directory
- `-r`, `--recursive`: process subdirectories recursively

## Standalone summary CLI

```powershell
python summary_cli.py
```

The script prompts for a folder if no directory is passed. It writes `combined_metadata_summary.xlsx` and analyzes `.twb` and `.twbx` files.

## Build the Windows executable

From the project folder:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
.\build_exe.ps1
```

To clean previous build output first:

```powershell
.\build_exe.ps1 -clean
```

The build script requires:

- Python available as `python` or `py`
- PowerShell
- Internet access for package installation
- `assets/tableau_metadata_extractor_pro_icon.png` or `.ico`

The executable is written to:

```text
dist\TableauMetadataExtractor.exe
```

The executable and the `Modules`, `.streamlit`, and `assets` folders are bundled internally. Run it from a writable directory because downloaded Tableau files and generated Excel reports are stored beside the executable or in the application working directory.

## Extraction flow

1. User selects an online or offline source.
2. For online mode, Tableau Server/Cloud is queried with TSC REST APIs and content is downloaded.
3. `.twbx` and `.tdsx` archives are extracted to temporary folders.
4. Workbook `.twb` or datasource `.tds` XML is parsed.
5. Metadata is normalized into a common in-memory structure.
6. Sheet-specific preparers convert data into the Excel schema.
7. `metadata_excel_generator.py` creates a formatted `.xlsx` workbook.
8. Optional combining reads generated workbooks and creates aggregate reports.

## Main module responsibilities

- `tableau_api.py`: Tableau authentication, REST discovery, download, and stable-file detection
- `workbook_metadata_extraction.py`: Workbook XML parsing
- `published_datasource_extraction.py`: Datasource XML/API parsing
- `published_ds_xml.py`: Archive and XML datasource support
- `metadata_preparer.py`: Shared preparation entry point
- `metadata/`: One preparer for each logical Excel sheet
- `metadata_excel_generator.py`: Unified workbook creation and formatting
- `combine_metadata.py`: Combines generated metadata workbooks
- `file_operations.py`: Validation, archives, temporary directories, and output paths
- `error_handling.py`: Custom exceptions and decorators
- `excel_utils.py`, `excel_populator.py`, `published_ds_excel.py`: Compatibility and Excel helpers
- `utils.py`: Configuration loading and text detection
- `tableau_analyzer.py` and `summary_cli.py`: Alternate/standalone analysis utilities

## Supported Tableau formats

| Format | Meaning | Processing |
|---|---|---|
| `.twb` | Tableau workbook XML | Parsed directly |
| `.twbx` | Packaged Tableau workbook | Extracted, then `.twb` is parsed |
| `.tds` | Tableau datasource XML | Parsed directly |
| `.tdsx` | Packaged Tableau datasource | Extracted, then `.tds` is parsed |

## Outputs and storage

The application uses these default folders:

- `Extracted/workbooks/`: downloaded workbook files
- `Extracted/data source/`: downloaded datasource files
- `Extracted/combined/`: combined report workbooks
- `output/`: CLI-generated reports from `TableauMetadataExtractor` when no custom output directory is supplied

Metadata reports use `.xlsx`. Temporary packaged-file extraction uses OS temporary directories and should be cleaned automatically.

## Authentication behavior

The current Tableau API module prioritizes a configured PAT over username/password credentials. For shared deployments, use PAT authentication and ensure PATs have the minimum required Tableau permissions.

For Tableau Cloud, the site ID is generally the site/content URL value rather than the display name.

## Known limitations

- The project contains legacy Tkinter and alternate analyzer implementations in addition to the primary Streamlit UI.
- Test files are currently empty; automated coverage is not production-ready.
- Broad exception handling in some legacy modules can return incomplete metadata instead of stopping.
- Tableau XML changes across product versions may require parser updates.
- Downloaded or generated file names can collide if two Tableau objects share the same name.
- Internet/firewall/proxy restrictions may prevent Tableau REST access or WebView startup.
- The build script and spec use Windows-specific data mappings and paths.
- The executable is intended for Windows; it is not a cross-platform installer.

## Troubleshooting

### Streamlit does not start

- Activate the virtual environment.
- Reinstall dependencies: `python -m pip install -r requirements.txt`.
- Ensure no process is already using ports `8501`, `8510`, `8520`, `8530`, or `8601`.
- Confirm `.streamlit/config.toml` exists.

### Desktop window is blank or cannot open

- Install or update Microsoft Edge WebView2 Runtime.
- Run `python desktop_launcher.py` from PowerShell to inspect console errors.
- Check `launcher.log`.
- Try direct Streamlit startup with `python -m streamlit run tableau_app.py`.

### Tableau login fails

- Verify server URL, site ID/content URL, PAT name, and PAT secret.
- Confirm PATs are enabled on the Tableau site.
- Use PAT authentication if MFA, SAML, or site policies block username/password login.
- Confirm firewall/proxy access to the Tableau host.

### `config.json` not found

- `Modules/utils.py` expects `Modules/config.json`.
- The legacy Tkinter script also looks for `config.json` in the script directory.
- Do not place credentials in source-control-tracked files.

### Excel file cannot be opened or overwritten

- Close the existing workbook in Excel.
- Confirm the destination folder is writable.
- Run the application outside a protected OneDrive or policy-controlled folder if file locking is occurring.

### A Tableau file is not parsed

- Confirm the extension is supported.
- Try `.twb` or `.tds` directly when using a downloaded packaged file.
- Review `tableau_metadata_extractor.log` or console output.
- Some workbook XML generated by newer Tableau versions may require parser compatibility updates.

## Security and handover checklist

Before any external sharing:

1. Verify `Modules/config.json` contains no PAT or password.
2. Verify root `config.json` contains no PAT or password.
3. Do not include `launcher.log`, `.venv`, `build`, `dist`, `Extracted`, or cached files.
4. Rotate any PAT that was previously committed or shared.
5. Confirm no Tableau exports or workbook XML contain sensitive fields.
6. Add internal proxy, firewall, Tableau tenant, and site details externally if required.
7. Establish a data-retention policy for generated Excel files.
8. Run a basic offline test before distributing the executable.

## Tests

Current tests:

```powershell
python -m pytest -q
```

Both supplied test files are empty. Recommended coverage areas are:

- `.twb`, `.twbx`, `.tds`, and `.tdsx` parsing
- Missing and malformed XML
- Summary counts
- Excel sheet names and headers
- Workbook combining behavior
- Tableau authentication mocks
- Download retry and stable-file detection
- Desktop launcher port and process handling
- PyInstaller packaging

## Maintenance

When changing Tableau XML extraction:

1. Add a small representative fixture.
2. Update the appropriate module under `Modules/metadata/` or `Modules/workbook_metadata_extraction.py`.
3. Add an assertion for the Excel sheet and value.
4. Test direct CLI and Streamlit paths.
5. Rebuild the executable if distribution is required.
