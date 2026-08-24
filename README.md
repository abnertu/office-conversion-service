# Office Conversion Service

Windows-only ASP.NET Core API for converting Word and Excel files with
LibreOffice in headless mode. It does not automate Microsoft Office and does not
require an interactive Windows session.

All conversions run through a bounded queue and one worker. Every job receives
an isolated LibreOffice profile and temporary directory; timeout or cancellation
terminates only that job's process tree.

> [!IMPORTANT]
> LibreOffice cannot guarantee Microsoft Word or Excel layout fidelity. The
> generated multi-page comparison corpus currently detects pagination and
> positioning differences against Microsoft Office output. Treat the comparison
> suite as a deployment gate when exact layout matters.

> [!WARNING]
> The API currently has no authentication, upload allow-list, explicit request
> size limit, or application rate limiter. Do not expose it directly to an
> untrusted network.

## Requirements

- Windows 10/11 or Windows Server
- .NET 10 SDK for development
- .NET 10 ASP.NET Core Runtime for framework-dependent deployment
- LibreOffice with `program\soffice.com`
- Fonts and language packs used by source documents
- IIS and the .NET 10 Hosting Bundle when hosting behind IIS

The application targets `net10.0-windows`. Microsoft Word and Excel are not
runtime dependencies.

## Quick start

From the repository root:

```powershell
Test-Path "C:\Program Files\LibreOffice\program\soffice.com"
dotnet restore .\OfficeConversion.sln

$env:ASPNETCORE_URLS = "http://127.0.0.1:5057"
dotnet run --project .\OfficeConversion.Host\OfficeConversion.Host.csproj
```

Check host liveness:

```powershell
Invoke-RestMethod http://127.0.0.1:5057/health
```

Convert a Word document:

```powershell
curl.exe `
  --fail-with-body `
  -F "file=@C:\Documents\sample.docx" `
  -o sample.pdf `
  http://127.0.0.1:5057/api/word/pdf
```

The first uploaded multipart file is used; its field name is ignored.

## API

| Method | Route | Output |
| --- | --- | --- |
| `GET` | `/health` | JSON host status |
| `POST` | `/api/pdf` | PDF from a Writer-readable document |
| `POST` | `/api/word/pdf` | PDF from a Writer-readable document |
| `POST` | `/api/word/odt` | ODT from a Writer-readable document |
| `POST` | `/api/excel/pdf` | PDF from a Calc-readable workbook |
| `POST` | `/api/excel/ods` | ODS from a Calc-readable workbook |

Requests use `multipart/form-data` and must contain a non-empty file. Common
inputs include DOC, DOCX, RTF, XLS, XLSX, and CSV; actual compatibility depends
on the installed LibreOffice import filters.

| Status | Meaning |
| --- | --- |
| `200` | Conversion succeeded |
| `400` | The upload is missing or empty |
| `404` | The requested output type is unsupported |
| `415` | The request is not multipart form data |
| `499` | The client canceled the request |
| `500` | Conversion failed or produced invalid output |
| `504` | Conversion exceeded its timeout |

`/health` proves only that the ASP.NET Core host is alive. It does not execute a
test conversion.

## Configuration

Defaults are stored in
[`OfficeConversion.Host/appsettings.json`](OfficeConversion.Host/appsettings.json):

| Setting | Valid value | Purpose |
| --- | --- | --- |
| `Hosting:Urls` | ASP.NET Core URL list | Standalone Kestrel addresses |
| `Conversion:QueueCapacity` | `1`–`1000` | Jobs allowed to wait for the worker |
| `Conversion:TimeoutSeconds` | `10`–`3600` | Maximum LibreOffice process duration |
| `Conversion:LibreOfficeExecutablePath` | Non-empty path | Location of `soffice.com` |

Use normal ASP.NET Core environment-variable overrides:

```powershell
$env:Conversion__QueueCapacity = "10"
$env:Conversion__TimeoutSeconds = "180"
$env:Conversion__LibreOfficeExecutablePath = `
  "D:\Apps\LibreOffice\program\soffice.com"
$env:ASPNETCORE_URLS = "http://127.0.0.1:5057"
```

Jobs use `<system temp>\office-conversion\<guid>`. The response is currently
loaded into memory, so add explicit upload limits and streaming before accepting
large documents.

## Hosting

### Console or Windows Service

```powershell
dotnet publish `
  .\OfficeConversion.Host\OfficeConversion.Host.csproj `
  -c Release `
  -r win-x64 `
  --self-contained false `
  -o .\OfficeConversion.Host\bin\publish\win-x64
```

The host registers Windows Service lifetime support. The service identity needs
read/execute access to LibreOffice and create/write/delete access to its system
temporary directory.

### IIS out-of-process

```powershell
dotnet publish `
  .\OfficeConversion.Host\OfficeConversion.Host.csproj `
  -c Release `
  -r win-x64 `
  --self-contained false `
  -p:AspNetCoreHostingModel=OutOfProcess `
  -o .\OfficeConversion.Host\bin\publish\iis
```

Use a dedicated least-privileged application-pool identity. Confirm it can
execute LibreOffice, write temporary files, and access the required fonts.
Publishing does not deploy to IIS or change Windows Services.

## Testing

The default suite requires neither LibreOffice nor network access:

```powershell
dotnet test .\OfficeConversion.sln --no-restore
```

Run real conversions on a prepared Windows machine:

```powershell
$env:Conversion__LibreOfficeExecutablePath = `
  "C:\Program Files\LibreOffice\program\soffice.com"
$env:OFFICECONVERSION_RUN_LIBREOFFICE_TESTS = "1"

dotnet test `
  .\tests\OfficeConversion.Tests\OfficeConversion.Tests.csproj `
  --no-restore `
  --filter "FullyQualifiedName~LibreOfficeSmokeTests"
```

The smoke suite covers all four outputs and generated multi-page Word and Excel
documents. After it finishes, verify that it left no `soffice` or `soffice.bin`
process.

### Microsoft Office layout comparison

The opt-in comparison suite sends generated, non-sensitive multi-page fixtures
to an approved Microsoft Office baseline and the local LibreOffice candidate.
It checks page count, page size, anchor page, anchor position, repeatability, and
ODT/ODS re-rendering.

```powershell
$env:Conversion__LibreOfficeExecutablePath = `
  "C:\Program Files\LibreOffice\program\soffice.com"
$env:OFFICECONVERSION_RUN_LIBREOFFICE_TESTS = "1"
$env:OFFICECONVERSION_BASELINE_URL = "https://approved-baseline.example.com"
$env:OFFICECONVERSION_LAYOUT_ARTIFACTS = "C:\Temp\conversion-layout"

dotnet test `
  .\tests\OfficeConversion.Tests\OfficeConversion.Tests.csproj `
  --no-restore `
  --filter "FullyQualifiedName~BaselineLayoutComparisonTests"
```

Only upload generated fixtures or documents approved for that baseline. A page
count change, page-size difference, anchor crossing a page, clipped content, or
position tolerance failure blocks deployment when exact layout is required.

## Development validation

```powershell
dotnet restore .\OfficeConversion.sln
dotnet build .\OfficeConversion.sln -c Release --no-restore
dotnet test .\OfficeConversion.sln --no-restore
dotnet format .\OfficeConversion.sln --verify-no-changes --no-restore
git diff --check
git status --short
```

## Operations and security

- Pin the LibreOffice, Windows, fonts, locale, and language-pack versions.
- Re-run the layout corpus after changing the renderer or fonts.
- Deny unnecessary outbound network access for the conversion identity.
- Treat macros, external links, embedded objects, formulas, and repair prompts
  as untrusted input.
- Monitor queue pressure, conversion failures, timeouts, process termination,
  and temporary-directory cleanup.
- Never log document contents or return local process diagnostics to clients.
- Scale with isolated instances; do not introduce unbounded process concurrency.

## Troubleshooting

**LibreOffice cannot start:** verify the executable path and the service or
application-pool identity's permissions. Detailed process errors appear only in
server logs.

**Conversion returns `504`:** inspect timeout and process-termination logs before
increasing the limit. The source file may be blocked, malformed, or unusually
expensive to render.

**Pagination differs from Microsoft Office:** confirm fonts, page size, margins,
print areas, headers, and manual page breaks, then run the baseline comparison.
This is normally a rendering-engine compatibility difference, not an API error.

**A LibreOffice process remains:** compare process IDs and start times. Stop only
a process created by the affected conversion; never terminate every LibreOffice
process by name.
