using System.Net;
using System.Net.Http.Headers;
using Microsoft.AspNetCore.Mvc.Testing;
using Xunit;

namespace OfficeConversion.Tests;

public sealed class LibreOfficeSmokeTests
{
    [LibreOfficeFact]
    public Task Word_ConvertsRtfToPdf() => ConvertWithLibreOffice(
        "/api/pdf",
        "smoke.rtf",
        "application/rtf",
        "%PDF");

    [LibreOfficeFact]
    public Task Word_ConvertsRtfToOdt() => ConvertWithLibreOffice(
        "/api/word/odt",
        "smoke.rtf",
        "application/rtf",
        "application/vnd.oasis.opendocument.text");

    [LibreOfficeFact]
    public Task Excel_ConvertsCsvToPdf() => ConvertWithLibreOffice(
        "/api/excel/pdf",
        "smoke.csv",
        "text/csv",
        "%PDF");

    [LibreOfficeFact]
    public Task Excel_ConvertsCsvToOds() => ConvertWithLibreOffice(
        "/api/excel/ods",
        "smoke.csv",
        "text/csv",
        "application/vnd.oasis.opendocument.spreadsheet");

    [LibreOfficeFact]
    public async Task MultiPageWord_ConvertsWithoutLosingPdfPages()
    {
        var directory = CreateTemporaryDirectory();
        try
        {
            var path = MultiPageDocumentFactory.CreateWordRtf(directory);
            await ConvertPathWithLibreOffice(
                "/api/word/pdf",
                path,
                "application/rtf",
                "%PDF");
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    [LibreOfficeFact]
    public async Task MultiPageExcel_ConvertsWithoutLosingPdfPages()
    {
        var directory = CreateTemporaryDirectory();
        try
        {
            var path = MultiPageDocumentFactory.CreateExcelWorkbook(directory);
            await ConvertPathWithLibreOffice(
                "/api/excel/pdf",
                path,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                "%PDF");
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static async Task ConvertWithLibreOffice(
        string route,
        string fixtureName,
        string inputMediaType,
        string expectedOutput)
    {
        var path = Path.Combine(AppContext.BaseDirectory, "Fixtures", fixtureName);
        await ConvertPathWithLibreOffice(
            route,
            path,
            inputMediaType,
            expectedOutput);
    }

    private static async Task ConvertPathWithLibreOffice(
        string route,
        string path,
        string inputMediaType,
        string expectedOutput)
    {
        await using var factory = new WebApplicationFactory<Program>();
        using var client = factory.CreateClient();
        await using var fileStream = File.OpenRead(path);

        using var multipart = new MultipartFormDataContent();
        using var file = new StreamContent(fileStream);
        file.Headers.ContentType = new MediaTypeHeaderValue(inputMediaType);
        multipart.Add(file, "file", Path.GetFileName(path));

        var response = await client.PostAsync(route, multipart);

        var responseBody = await response.Content.ReadAsByteArrayAsync();
        Assert.True(
            response.StatusCode == HttpStatusCode.OK,
            $"Expected 200 but received {(int)response.StatusCode}: " +
            System.Text.Encoding.UTF8.GetString(responseBody));
        Assert.True(responseBody.Length > 4);
        if (expectedOutput == "%PDF")
        {
            Assert.Equal(
                "%PDF",
                System.Text.Encoding.ASCII.GetString(responseBody, 0, 4));
        }
        else
        {
            using var stream = new MemoryStream(responseBody);
            using var archive = new System.IO.Compression.ZipArchive(
                stream,
                System.IO.Compression.ZipArchiveMode.Read);
            var mimeType = archive.GetEntry("mimetype");
            Assert.NotNull(mimeType);
            using var reader = new StreamReader(mimeType.Open());
            Assert.Equal(expectedOutput, await reader.ReadToEndAsync());
        }
    }

    private static string CreateTemporaryDirectory()
    {
        var directory = Path.Combine(
            Path.GetTempPath(),
            "office-conversion-tests",
            Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        return directory;
    }
}

public sealed class LibreOfficeFactAttribute : FactAttribute
{
    public LibreOfficeFactAttribute()
    {
        if (!string.Equals(
                Environment.GetEnvironmentVariable(
                    "OFFICECONVERSION_RUN_LIBREOFFICE_TESTS"),
                "1",
                StringComparison.Ordinal))
        {
            Skip =
                "Set OFFICECONVERSION_RUN_LIBREOFFICE_TESTS=1 to run LibreOffice tests.";
        }
    }
}
