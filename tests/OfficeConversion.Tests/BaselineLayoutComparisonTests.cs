using System.Net;
using System.Net.Http.Headers;
using Microsoft.AspNetCore.Mvc.Testing;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using Xunit;

namespace OfficeConversion.Tests;

public sealed class BaselineLayoutComparisonTests
{
    private static readonly string[] WordAnchors =
        ["WP001", "WP025", "WP050", "WP075", "WP095", "WT01", "WT20", "WT45"];

    private static readonly string[] ExcelAnchors =
        ["XR002", "XR055", "XR110", "XR165", "XR220"];

    [BaselineComparisonFact]
    public async Task MultiPageWord_MatchesMicrosoftOfficePagination()
    {
        await CompareLayout(
            MultiPageDocumentFactory.CreateWordRtf,
            "/api/word/pdf",
            "application/rtf",
            WordAnchors);
    }

    [BaselineComparisonFact]
    public async Task MultiPageExcel_MatchesMicrosoftOfficePagination()
    {
        await CompareLayout(
            MultiPageDocumentFactory.CreateExcelWorkbook,
            "/api/excel/pdf",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            ExcelAnchors);
    }

    [BaselineComparisonFact]
    public async Task MultiPageWordOdt_MatchesMicrosoftOfficePagination()
    {
        await CompareOpenDocumentLayout(
            MultiPageDocumentFactory.CreateWordRtf,
            "/api/word/odt",
            "/api/word/pdf",
            "application/rtf",
            "application/vnd.oasis.opendocument.text",
            ".odt",
            WordAnchors);
    }

    [BaselineComparisonFact]
    public async Task MultiPageExcelOds_MatchesMicrosoftOfficePagination()
    {
        await CompareOpenDocumentLayout(
            MultiPageDocumentFactory.CreateExcelWorkbook,
            "/api/excel/ods",
            "/api/excel/pdf",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "application/vnd.oasis.opendocument.spreadsheet",
            ".ods",
            ExcelAnchors);
    }

    private static async Task CompareLayout(
        Func<string, string> createDocument,
        string route,
        string mediaType,
        IReadOnlyCollection<string> anchors)
    {
        var baselineUrl = Environment.GetEnvironmentVariable(
            "OFFICECONVERSION_BASELINE_URL")!;
        var directory = Path.Combine(
            Path.GetTempPath(),
            "office-conversion-layout-tests",
            Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);

        try
        {
            var documentPath = createDocument(directory);
            var artifactDirectory = CreateArtifactDirectory(documentPath);
            if (artifactDirectory is not null)
            {
                File.Copy(
                    documentPath,
                    Path.Combine(artifactDirectory, Path.GetFileName(documentPath)),
                    overwrite: true);
            }
            using var baselineClient = new HttpClient
            {
                BaseAddress = new Uri(baselineUrl),
                Timeout = TimeSpan.FromMinutes(5)
            };
            await using var factory = new WebApplicationFactory<Program>();
            using var candidateClient = factory.CreateClient();

            var baselinePdf = await Convert(
                baselineClient,
                route,
                documentPath,
                mediaType,
                "%PDF");
            if (artifactDirectory is not null)
            {
                await File.WriteAllBytesAsync(
                    Path.Combine(artifactDirectory, "baseline.pdf"),
                    baselinePdf);
            }
            var baseline = ReadLayout(baselinePdf, anchors);
            Assert.True(
                baseline.PageCount >= 2,
                $"The baseline must contain at least two pages, but had {baseline.PageCount}.");

            for (var attempt = 1; attempt <= 3; attempt++)
            {
                var candidatePdf = await Convert(
                    candidateClient,
                    route,
                    documentPath,
                    mediaType,
                    "%PDF");
                if (artifactDirectory is not null)
                {
                    await File.WriteAllBytesAsync(
                        Path.Combine(artifactDirectory, $"candidate-{attempt}.pdf"),
                        candidatePdf);
                }
                var candidate = ReadLayout(candidatePdf, anchors);
                AssertEquivalent(baseline, candidate, attempt);
            }
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static async Task CompareOpenDocumentLayout(
        Func<string, string> createDocument,
        string openDocumentRoute,
        string pdfRoute,
        string inputMediaType,
        string openDocumentMediaType,
        string openDocumentExtension,
        IReadOnlyCollection<string> anchors)
    {
        var baselineUrl = Environment.GetEnvironmentVariable(
            "OFFICECONVERSION_BASELINE_URL")!;
        var directory = Path.Combine(
            Path.GetTempPath(),
            "office-conversion-layout-tests",
            Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);

        try
        {
            var documentPath = createDocument(directory);
            var artifactDirectory = CreateArtifactDirectory(
                Path.Combine(
                    directory,
                    $"{Path.GetFileNameWithoutExtension(documentPath)}-open-document"));
            using var baselineClient = new HttpClient
            {
                BaseAddress = new Uri(baselineUrl),
                Timeout = TimeSpan.FromMinutes(5)
            };
            await using var factory = new WebApplicationFactory<Program>();
            using var candidateClient = factory.CreateClient();

            var baselineOpenDocument = await Convert(
                baselineClient,
                openDocumentRoute,
                documentPath,
                inputMediaType,
                openDocumentMediaType);
            var candidateOpenDocument = await Convert(
                candidateClient,
                openDocumentRoute,
                documentPath,
                inputMediaType,
                openDocumentMediaType);

            var baselinePdf = await Convert(
                candidateClient,
                pdfRoute,
                baselineOpenDocument,
                $"baseline{openDocumentExtension}",
                openDocumentMediaType,
                "%PDF");
            var candidatePdf = await Convert(
                candidateClient,
                pdfRoute,
                candidateOpenDocument,
                $"candidate{openDocumentExtension}",
                openDocumentMediaType,
                "%PDF");

            if (artifactDirectory is not null)
            {
                await File.WriteAllBytesAsync(
                    Path.Combine(artifactDirectory, $"baseline{openDocumentExtension}"),
                    baselineOpenDocument);
                await File.WriteAllBytesAsync(
                    Path.Combine(artifactDirectory, $"candidate{openDocumentExtension}"),
                    candidateOpenDocument);
                await File.WriteAllBytesAsync(
                    Path.Combine(artifactDirectory, "baseline-rerendered.pdf"),
                    baselinePdf);
                await File.WriteAllBytesAsync(
                    Path.Combine(artifactDirectory, "candidate-rerendered.pdf"),
                    candidatePdf);
            }

            var baseline = ReadLayout(baselinePdf, anchors);
            var candidate = ReadLayout(candidatePdf, anchors);
            Assert.True(baseline.PageCount >= 2);
            AssertEquivalent(baseline, candidate, attempt: 1);
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static string? CreateArtifactDirectory(string documentPath)
    {
        var artifactRoot = Environment.GetEnvironmentVariable(
            "OFFICECONVERSION_LAYOUT_ARTIFACTS");
        if (string.IsNullOrWhiteSpace(artifactRoot))
        {
            return null;
        }

        var directory = Path.Combine(
            Path.GetFullPath(artifactRoot),
            Path.GetFileNameWithoutExtension(documentPath));
        Directory.CreateDirectory(directory);
        return directory;
    }

    private static async Task<byte[]> Convert(
        HttpClient client,
        string route,
        string documentPath,
        string mediaType,
        string expectedOutput)
    {
        await using var input = File.OpenRead(documentPath);
        return await Convert(
            client,
            route,
            input,
            Path.GetFileName(documentPath),
            mediaType,
            expectedOutput);
    }

    private static async Task<byte[]> Convert(
        HttpClient client,
        string route,
        byte[] content,
        string fileName,
        string mediaType,
        string expectedOutput)
    {
        using var input = new MemoryStream(content, writable: false);
        return await Convert(
            client,
            route,
            input,
            fileName,
            mediaType,
            expectedOutput);
    }

    private static async Task<byte[]> Convert(
        HttpClient client,
        string route,
        Stream input,
        string fileName,
        string mediaType,
        string expectedOutput)
    {
        using var multipart = new MultipartFormDataContent();
        using var file = new StreamContent(input);
        file.Headers.ContentType = new MediaTypeHeaderValue(mediaType);
        multipart.Add(file, "file", fileName);

        using var response = await client.PostAsync(route, multipart);
        var content = await response.Content.ReadAsByteArrayAsync();
        Assert.True(
            response.StatusCode == HttpStatusCode.OK,
            $"{client.BaseAddress}{route} returned {(int)response.StatusCode}: " +
            System.Text.Encoding.UTF8.GetString(content));
        if (expectedOutput == "%PDF")
        {
            Assert.True(content.AsSpan().StartsWith("%PDF"u8));
        }
        else
        {
            using var stream = new MemoryStream(content, writable: false);
            using var archive = new System.IO.Compression.ZipArchive(
                stream,
                System.IO.Compression.ZipArchiveMode.Read);
            var mimeType = archive.GetEntry("mimetype");
            Assert.NotNull(mimeType);
            using var reader = new StreamReader(mimeType.Open());
            Assert.Equal(expectedOutput, await reader.ReadToEndAsync());
        }

        return content;
    }

    private static PdfLayout ReadLayout(
        byte[] pdf,
        IReadOnlyCollection<string> anchors)
    {
        using var document = PdfDocument.Open(pdf);
        var pages = document.GetPages().ToArray();
        var pageSizes = pages
            .Select(page => new PageSize(page.Width, page.Height))
            .ToArray();
        var anchorPositions = new Dictionary<string, AnchorPosition>(
            StringComparer.Ordinal);

        foreach (var page in pages)
        {
            var words = page.GetWords().ToArray();
            foreach (var anchor in anchors)
            {
                var word = words.FirstOrDefault(value => value.Text == anchor);
                if (word is not null)
                {
                    anchorPositions.Add(
                        anchor,
                        new AnchorPosition(
                            page.Number,
                            word.BoundingBox.Left,
                            word.BoundingBox.Bottom));
                }
            }
        }

        Assert.Equal(anchors.Count, anchorPositions.Count);
        return new PdfLayout(pages.Length, pageSizes, anchorPositions);
    }

    private static void AssertEquivalent(
        PdfLayout baseline,
        PdfLayout candidate,
        int attempt)
    {
        var differences = new List<string>();
        if (candidate.PageCount != baseline.PageCount)
        {
            differences.Add(
                $"expected {baseline.PageCount} pages, but LibreOffice produced " +
                $"{candidate.PageCount}");
        }

        for (var page = 0; page < Math.Min(baseline.PageCount, candidate.PageCount); page++)
        {
            var widthDifference = Math.Abs(
                candidate.PageSizes[page].Width - baseline.PageSizes[page].Width);
            var heightDifference = Math.Abs(
                candidate.PageSizes[page].Height - baseline.PageSizes[page].Height);
            if (widthDifference > 0.5)
            {
                differences.Add(
                    $"page {page + 1} width differs by {widthDifference:F2} points");
            }

            if (heightDifference > 0.5)
            {
                differences.Add(
                    $"page {page + 1} height differs by {heightDifference:F2} points");
            }
        }

        foreach (var (anchor, expected) in baseline.AnchorPositions)
        {
            var actual = candidate.AnchorPositions[anchor];
            if (actual.Page != expected.Page)
            {
                differences.Add(
                    $"{anchor} moved from page {expected.Page} to page {actual.Page}");
                continue;
            }

            var horizontalDifference = Math.Abs(actual.Left - expected.Left);
            var verticalDifference = Math.Abs(actual.Bottom - expected.Bottom);
            if (horizontalDifference > 6)
            {
                differences.Add(
                    $"{anchor} moved horizontally by {horizontalDifference:F2} points " +
                    $"on page {expected.Page} (baseline={expected.Left:F2}, " +
                    $"candidate={actual.Left:F2})");
            }

            if (verticalDifference > 6)
            {
                differences.Add(
                    $"{anchor} moved vertically by {verticalDifference:F2} points " +
                    $"on page {expected.Page} (baseline={expected.Bottom:F2}, " +
                    $"candidate={actual.Bottom:F2})");
            }
        }

        Assert.True(
            differences.Count == 0,
            $"Attempt {attempt}:{Environment.NewLine}" +
            string.Join(Environment.NewLine, differences));
    }

    private sealed record PdfLayout(
        int PageCount,
        IReadOnlyList<PageSize> PageSizes,
        IReadOnlyDictionary<string, AnchorPosition> AnchorPositions);

    private sealed record PageSize(double Width, double Height);

    private sealed record AnchorPosition(int Page, double Left, double Bottom);
}

public sealed class BaselineComparisonFactAttribute : FactAttribute
{
    public BaselineComparisonFactAttribute()
    {
        if (string.IsNullOrWhiteSpace(
                Environment.GetEnvironmentVariable(
                    "OFFICECONVERSION_BASELINE_URL")) ||
            !string.Equals(
                Environment.GetEnvironmentVariable(
                    "OFFICECONVERSION_RUN_LIBREOFFICE_TESTS"),
                "1",
                StringComparison.Ordinal))
        {
            Skip =
                "Set OFFICECONVERSION_BASELINE_URL and " +
                "OFFICECONVERSION_RUN_LIBREOFFICE_TESTS=1 to compare layouts.";
        }
    }
}
