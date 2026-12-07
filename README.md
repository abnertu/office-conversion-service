# Office Conversion Service

Windows-hosted HTTP API that converts Word and Excel documents to PDF, ODT or ODS with headless LibreOffice.

[![.NET 10](https://img.shields.io/badge/.NET-10.0-512BD4?logo=dotnet)](https://dotnet.microsoft.com/download/dotnet/10.0)
[![Windows](https://img.shields.io/badge/platform-Windows-0078D4?logo=windows)](#install)
[![LibreOffice](https://img.shields.io/badge/renderer-LibreOffice-18A303?logo=libreoffice)](https://www.libreoffice.org/download/download-libreoffice/)

## What it does

- Each request uploads one document and gets the converted file back.
- The service runs LibreOffice in headless mode. It needs no Microsoft Office and no interactive Windows session.
- A bounded queue feeds one worker, so one service instance runs one LibreOffice job at a time.
- Each job has its own LibreOffice profile and temporary directory. The service removes both after the job.
- A timeout or a cancellation stops only the process tree of that job.

> [!IMPORTANT]
> LibreOffice does not guarantee pixel-identical output to Microsoft Word or
> Excel. Use the layout comparison suite as a deployment gate when page breaks,
> element positions, or other layout details must match Microsoft Office.

> [!WARNING]
> The API has no authentication, upload allow-list, explicit request-size limit,
> or application rate limiter. Do not expose it directly to an untrusted network.

## Install

Requirements:

- Windows 10/11 or Windows Server
- [.NET 10 SDK](https://dotnet.microsoft.com/download/dotnet/10.0) for development
- .NET 10 ASP.NET Core Runtime for framework-dependent deployment
- [LibreOffice](https://www.libreoffice.org/download/) with `program\soffice.com`
- The fonts and language packs used by source documents
- IIS and the .NET 10 Hosting Bundle only when hosting behind IIS

The application targets `net10.0-windows`.

From the repository root, verify LibreOffice and restore the dependencies:

```powershell
Test-Path "C:\Program Files\LibreOffice\program\soffice.com"
dotnet restore .\OfficeConversion.sln
```

## Usage

Start the API on a loopback address:

```powershell
$env:ASPNETCORE_URLS = "http://127.0.0.1:5057"
$env:Conversion__LibreOfficeExecutablePath = "C:\Program Files\LibreOffice\program\soffice.com"

dotnet run --project .\OfficeConversion.Host\OfficeConversion.Host.csproj
```

In another PowerShell session, check liveness and convert a document:

```powershell
Invoke-RestMethod http://127.0.0.1:5057/health

curl.exe --fail-with-body -F "file=@C:\Documents\sample.docx" -o sample.pdf http://127.0.0.1:5057/api/word/pdf
```

The health response is `{"status":"healthy"}`. It confirms only that the host
is running; it does not start LibreOffice or perform a test conversion.

## API

Conversion requests must use `multipart/form-data` and contain a non-empty file.
The API converts the first uploaded file and ignores its multipart field name.
Input formats are not allow-listed by the API; actual support depends on the
import filters in the installed LibreOffice version.

| Method | Route | Media type | Download name |
| --- | --- | --- | --- |
| `GET` | `/health` | `application/json` | — |
| `POST` | `/api/pdf` | `application/pdf` | `wordtopdf.pdf` |
| `POST` | `/api/word/pdf` | `application/pdf` | `wordtopdf.pdf` |
| `POST` | `/api/word/odt` | `application/vnd.oasis.opendocument.text` | `wordtoodt.odt` |
| `POST` | `/api/excel/pdf` | `application/pdf` | `exceltopdf.pdf` |
| `POST` | `/api/excel/ods` | `application/vnd.oasis.opendocument.spreadsheet` | `exceltoods.ods` |

| Status | Meaning |
| --- | --- |
| `200` | Conversion succeeded |
| `400` | The upload is missing or empty |
| `404` | The requested output type is unsupported |
| `415` | The request is not multipart form data |
| `499` | The client canceled the request |
| `500` | Conversion failed or produced invalid output |
| `504` | Conversion exceeded its configured timeout |

## Configuration

Checked-in defaults live in
[`OfficeConversion.Host/appsettings.json`](OfficeConversion.Host/appsettings.json).

| Setting | Default | Valid value | Purpose |
| --- | --- | --- | --- |
| `Hosting:Urls` | `http://localhost:8085` | ASP.NET Core URL list | Standalone Kestrel addresses |
| `Conversion:QueueCapacity` | `20` | `1`–`1000` | Jobs allowed to wait for the worker |
| `Conversion:TimeoutSeconds` | `120` | `10`–`3600` | Maximum LibreOffice process duration |
| `Conversion:LibreOfficeExecutablePath` | `LibreOffice\program\soffice.com` under the Program Files folder | Non-empty path | Location of `soffice.com` |

`ASPNETCORE_URLS` or `--urls` replaces `Hosting:Urls`.
The code holds the `LibreOfficeExecutablePath` default; `appsettings.json` does not set it.
Use standard ASP.NET Core environment-variable overrides. For example:

```powershell
$env:ASPNETCORE_URLS = "http://127.0.0.1:5057"
$env:Conversion__QueueCapacity = "10"
$env:Conversion__TimeoutSeconds = "180"
$env:Conversion__LibreOfficeExecutablePath = "D:\Apps\LibreOffice\program\soffice.com"
```

Invalid queue capacity or timeout values prevent the application from starting.
Jobs use `<system temp>\office-conversion\<guid>` and clean that directory after
success, failure, timeout, or cancellation. Converted responses are currently
loaded into memory, so configure upstream request limits before accepting large
documents.

## How conversion works

```text
HTTP request
  -> bounded conversion queue
  -> single worker
  -> isolated job directory and LibreOffice profile
  -> soffice.com --headless
  -> output signature/package validation
  -> download response and job cleanup
```

The single worker avoids concurrent LibreOffice jobs within one service
instance. Scale with isolated service instances when more throughput is needed.

## Hosting

### Console or Windows Service

Create a framework-dependent Windows build:

```powershell
dotnet publish .\OfficeConversion.Host\OfficeConversion.Host.csproj -c Release -r win-x64 --self-contained false -o .\OfficeConversion.Host\bin\publish\win-x64
```

The application supports Windows Service lifetime integration. The service
identity needs read/execute access to LibreOffice and create/write/delete access
to its system temporary directory.

### IIS out-of-process

```powershell
dotnet publish .\OfficeConversion.Host\OfficeConversion.Host.csproj -c Release -r win-x64 --self-contained false -p:AspNetCoreHostingModel=OutOfProcess -o .\OfficeConversion.Host\bin\publish\iis
```

Use a dedicated, least-privileged application-pool identity and verify access to
LibreOffice, the system temporary directory, and required fonts. Publishing only
creates artifacts; it does not configure IIS or install a Windows Service.

## Development and testing

The default suite uses a fake renderer and needs neither LibreOffice, Microsoft
Office, nor external network access:

```powershell
dotnet restore .\OfficeConversion.sln
dotnet build .\OfficeConversion.sln -c Release --no-restore
dotnet test .\OfficeConversion.sln --no-restore
dotnet format .\OfficeConversion.sln --verify-no-changes --no-restore
git diff --check
git status --short
```

### LibreOffice smoke tests

Run opt-in real conversions only on a prepared Windows machine:

```powershell
$env:OFFICECONVERSION_RUN_LIBREOFFICE_TESTS = "1"
$env:Conversion__LibreOfficeExecutablePath = "C:\Program Files\LibreOffice\program\soffice.com"

dotnet test .\tests\OfficeConversion.Tests\OfficeConversion.Tests.csproj --no-restore --filter "FullyQualifiedName~LibreOfficeSmokeTests"
```

The smoke suite exercises PDF, ODT, and ODS output with generated multi-page
documents and checked-in fixtures. After it finishes, verify that it left no new
`soffice` or `soffice.bin` process; do not stop a process that existed before the
test.

### Microsoft Office layout comparison

The opt-in comparison suite sends generated, non-sensitive fixtures to an
approved Microsoft Office baseline and compares them with local LibreOffice
output. It checks page count, page size, anchor pages and positions,
repeatability, and ODT/ODS re-rendering.

```powershell
$env:OFFICECONVERSION_RUN_LIBREOFFICE_TESTS = "1"
$env:OFFICECONVERSION_BASELINE_URL = "https://approved-baseline.example.com"
$env:OFFICECONVERSION_LAYOUT_ARTIFACTS = "C:\Temp\conversion-layout"
$env:Conversion__LibreOfficeExecutablePath = "C:\Program Files\LibreOffice\program\soffice.com"

dotnet test .\tests\OfficeConversion.Tests\OfficeConversion.Tests.csproj --no-restore --filter "FullyQualifiedName~BaselineLayoutComparisonTests"
```

Only send generated fixtures or explicitly approved documents to the baseline.
When exact Microsoft Office layout is required, page-count, page-size, clipping,
anchor-page, or position-tolerance failures block deployment.

## Operational guidance

- Pin LibreOffice, Windows, fonts, locale, and language-pack versions.
- Re-run the layout corpus after changing the renderer, filters, or fonts.
- Treat macros, links, embedded objects, formulas, and repair prompts as
  untrusted input.
- Deny unnecessary outbound network access for the conversion identity.
- Monitor queue pressure, failures, timeouts, process termination, and temporary
  directory cleanup.
- Do not log document contents or expose local process diagnostics to clients.

## Troubleshooting

**LibreOffice cannot start:** verify the configured executable path and the
runtime identity's permissions. Process details are written only to server logs.

**Conversion returns `504`:** inspect timeout and process-termination logs before
raising the limit. The source may be blocked, malformed, or expensive to render.

**Output differs from Microsoft Office:** verify fonts, page size, margins,
print areas, headers, and manual page breaks, then run the layout comparison.

**A LibreOffice process remains:** compare process IDs and start times. Stop only
a process created by the affected job; never terminate all LibreOffice processes
by name.
