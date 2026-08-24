# AGENTS Instructions

## Scope and project

These instructions apply to the entire repository. Office Conversion Service is
a Windows-only ASP.NET Core API targeting `net10.0-windows`; it converts Word and
Excel files by launching LibreOffice in headless mode.

Read `README.md` before changing public API behavior, configuration, hosting,
LibreOffice arguments, or layout validation.

## Architecture invariants

The conversion path is:

```text
PDFController
  -> ConversionService
  -> DocumentConversionQueue
  -> DocumentConversionWorker
  -> IDocumentConverter
  -> LibreOfficeDocumentConverter
  -> LibreOfficeProcessRunner
  -> soffice.com --headless
```

Preserve these rules unless the task explicitly changes the design:

1. Controllers do not launch processes or invoke LibreOffice.
2. All jobs pass through the bounded queue and one serial worker.
3. `LibreOfficeDocumentConverter` owns output-filter mapping, per-job profile
   isolation, output discovery, and output validation.
4. Build process arguments with `ProcessStartInfo.ArgumentList`; never invoke a
   shell or interpolate uploaded filenames into a command string.
5. Give each job its own writable `UserInstallation` profile below the job
   directory. Do not use the interactive user's default profile.
6. Timeout and cancellation may terminate only the process tree started for the
   current job. Never kill every `soffice` process by name.
7. Each job uses `<system temp>/office-conversion/<guid>` and cleans it after
   success, failure, timeout, and cancellation.
8. Validate queue capacity and timeout at startup. `/health` remains a host-only
   liveness probe and must not start LibreOffice.
9. Routes, download names, media types, and HTTP status semantics are
   compatibility-sensitive.
10. Keep `Program.cs` top-level statements and the global
    `public partial class Program` test seam.

## Ownership

- `OfficeConversion.Host/Controllers/PDFController.cs` owns the HTTP contract.
- `OfficeConversion.Host/Conversion/ConversionTarget.cs` owns target extension,
  media-type, and download-name mappings.
- `OfficeConversion.Host/Conversion/` owns queueing, conversion orchestration,
  LibreOffice execution, validation, and temporary-job cleanup.
- `OfficeConversion.Host/appsettings.json` owns checked-in configuration
  defaults.
- `tests/OfficeConversion.Tests/ApiTests.cs` protects API behavior without a
  real renderer.
- `LibreOfficeDocumentConverterTests.cs` protects arguments, output validation,
  timeout, and process-tree behavior.
- `LibreOfficeSmokeTests.cs` contains opt-in real-renderer coverage.
- `BaselineLayoutComparisonTests.cs` owns the opt-in multi-page fidelity gate.

Do not edit or commit `bin/`, `obj/`, publish output, test results, layout
artifacts, downloaded installers, extracted LibreOffice distributions, or job
temporary directories.

## Development workflow

Run commands from the repository root:

```powershell
dotnet restore .\OfficeConversion.sln
dotnet build .\OfficeConversion.sln --no-restore
dotnet test .\OfficeConversion.sln --no-restore
dotnet format .\OfficeConversion.sln --verify-no-changes --no-restore
```

The default test suite must not require LibreOffice, Microsoft Office, a signed-in
user, or network access.

Use a loopback URL for local execution when the checked-in address is not
available:

```powershell
$env:ASPNETCORE_URLS = "http://127.0.0.1:5057"
$env:Conversion__LibreOfficeExecutablePath = `
  "C:\Program Files\LibreOffice\program\soffice.com"
dotnet run --project .\OfficeConversion.Host\OfficeConversion.Host.csproj
```

## Renderer and layout validation

Run real smoke tests only on a prepared Windows machine:

```powershell
$env:OFFICECONVERSION_RUN_LIBREOFFICE_TESTS = "1"
$env:Conversion__LibreOfficeExecutablePath = `
  "C:\Program Files\LibreOffice\program\soffice.com"

dotnet test `
  .\tests\OfficeConversion.Tests\OfficeConversion.Tests.csproj `
  --no-restore `
  --filter "FullyQualifiedName~LibreOfficeSmokeTests"
```

Afterward, verify that the test left no new `soffice` or `soffice.bin` process.
Do not stop a pre-existing process.

Changes to LibreOffice versions, filters, arguments, fonts, page settings, or
ODT/ODS handling also require the multi-page comparison suite:

```powershell
$env:OFFICECONVERSION_RUN_LIBREOFFICE_TESTS = "1"
$env:OFFICECONVERSION_BASELINE_URL = "https://approved-baseline.example.com"
$env:OFFICECONVERSION_LAYOUT_ARTIFACTS = "C:\Temp\conversion-layout"

dotnet test `
  .\tests\OfficeConversion.Tests\OfficeConversion.Tests.csproj `
  --no-restore `
  --filter "FullyQualifiedName~BaselineLayoutComparisonTests"
```

Upload only generated fixtures or explicitly approved documents. Treat page
count, page size, anchor page, clipping, or position-tolerance failures as
deployment blockers when exact Microsoft Office layout is required. Do not
weaken the gate to make LibreOffice pass.

## Code and security rules

- Use file-scoped namespaces, nullable reference types, and implicit usings.
- Prefer primary constructors for simple immutable dependencies.
- Use asynchronous HTTP and file I/O; keep process orchestration on the serial
  worker.
- Pass `CancellationToken` across request, queue, process, and file boundaries.
- Use structured `ILogger` messages with named properties.
- Keep implementation types `internal` and public interfaces narrow.
- Prefer exhaustive switch expressions for `ConversionTarget` mappings.
- Do not expose local paths, executable details, stdout/stderr, or stack traces
  in HTTP responses.
- Treat uploaded files, macros, links, embedded objects, and formulas as
  untrusted. Do not log document contents.
- Do not commit credentials, certificates, tokens, machine-specific paths,
  installers, or portable application distributions.
- Preserve unrelated worktree changes and avoid unrelated formatting changes.

## Deployment boundaries

Publishing is validation unless the user explicitly authorizes deployment. Do
not change IIS, production directories, Windows Services, or other machine-wide
hosting configuration without that authorization.

The runtime identity needs read/execute access to LibreOffice and
create/write/delete access to its temporary directory. Keep both locations
inaccessible to untrusted users and deny unnecessary outbound network access.

## Required handoff checks

For normal code changes, run:

```powershell
dotnet build .\OfficeConversion.sln -c Release --no-restore
dotnet format .\OfficeConversion.sln --verify-no-changes --no-restore
dotnet test .\OfficeConversion.sln --no-restore
git diff --check
git status --short
```

For renderer changes, also run the real smoke tests, inspect process and temp
cleanup, and execute the approved layout corpus. Report comparison failures
explicitly; functional conversion does not establish Microsoft Office fidelity.

Before handoff, remove generated artifacts and review staged files so the commit
contains only the requested scope. Update `README.md` when routes, configuration,
hosting, or externally visible behavior changes; update this file when
architecture, ownership, safety, or validation rules change.
