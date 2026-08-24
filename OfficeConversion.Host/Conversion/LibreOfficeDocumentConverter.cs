using System.IO.Compression;
using System.Text;
using Microsoft.Extensions.Options;

namespace OfficeConversion.Conversion;

internal sealed class LibreOfficeDocumentConverter(
    IOptions<ConversionOptions> options,
    ILibreOfficeProcessRunner processRunner,
    ILogger<LibreOfficeDocumentConverter> logger) : IDocumentConverter
{
    private const int MaximumDiagnosticLength = 4096;

    private readonly TimeSpan _timeout =
        TimeSpan.FromSeconds(options.Value.TimeoutSeconds);
    private readonly string _executablePath =
        options.Value.LibreOfficeExecutablePath;

    public void Convert(
        string inputPath,
        string outputPath,
        ConversionTarget target,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var workDirectory = Path.GetDirectoryName(outputPath)
            ?? throw new InvalidOperationException("The output directory is invalid.");
        var profileDirectory = Path.Combine(workDirectory, "libreoffice-profile");
        Directory.CreateDirectory(profileDirectory);

        var generatedOutputPath = Path.Combine(
            workDirectory,
            $"{Path.GetFileNameWithoutExtension(inputPath)}{target.OutputExtension()}");

        var command = new LibreOfficeCommand(
            _executablePath,
            workDirectory,
            BuildArguments(
                inputPath,
                workDirectory,
                profileDirectory,
                target));

        var result = processRunner.Run(command, _timeout, cancellationToken);
        if (result.ExitCode != 0)
        {
            throw CreateConversionException(
                $"LibreOffice exited with code {result.ExitCode}.",
                result);
        }

        if (!File.Exists(generatedOutputPath))
        {
            throw CreateConversionException(
                "LibreOffice did not create the expected output file.",
                result);
        }

        ValidateOutput(generatedOutputPath, target);

        if (!string.Equals(
                generatedOutputPath,
                outputPath,
                StringComparison.OrdinalIgnoreCase))
        {
            File.Move(generatedOutputPath, outputPath);
        }

        logger.LogInformation(
            "LibreOffice conversion to {Target} completed",
            target);
    }

    internal static IReadOnlyList<string> BuildArguments(
        string inputPath,
        string outputDirectory,
        string profileDirectory,
        ConversionTarget target)
    {
        return
        [
            "--headless",
            "--nologo",
            "--nodefault",
            "--nofirststartwizard",
            "--norestore",
            $"-env:UserInstallation={ToFileUri(profileDirectory)}",
            "--convert-to",
            target switch
            {
                ConversionTarget.WordPdf => "pdf:writer_pdf_Export",
                ConversionTarget.WordOdt => "odt:writer8",
                ConversionTarget.ExcelPdf => "pdf:calc_pdf_Export",
                ConversionTarget.ExcelOds => "ods:calc8",
                _ => throw new ArgumentOutOfRangeException(
                    nameof(target),
                    target,
                    null)
            },
            "--outdir",
            outputDirectory,
            inputPath
        ];
    }

    private static string ToFileUri(string path)
    {
        var fullPath = Path.GetFullPath(path);
        if (!fullPath.EndsWith(Path.DirectorySeparatorChar))
        {
            fullPath += Path.DirectorySeparatorChar;
        }

        return new Uri(fullPath).AbsoluteUri.TrimEnd('/');
    }

    private static void ValidateOutput(
        string outputPath,
        ConversionTarget target)
    {
        var fileInfo = new FileInfo(outputPath);
        if (fileInfo.Length == 0)
        {
            throw new InvalidDataException("LibreOffice created an empty output file.");
        }

        if (target is ConversionTarget.WordPdf or ConversionTarget.ExcelPdf)
        {
            Span<byte> signature = stackalloc byte[4];
            using var stream = File.OpenRead(outputPath);
            if (stream.Read(signature) != signature.Length ||
                !signature.SequenceEqual("%PDF"u8))
            {
                throw new InvalidDataException(
                    "LibreOffice output is not a valid PDF file.");
            }

            return;
        }

        var expectedMediaType = target.ContentType();
        using var archive = ZipFile.OpenRead(outputPath);
        var mimeTypeEntry = archive.GetEntry("mimetype")
            ?? throw new InvalidDataException(
                "LibreOffice output is not a valid OpenDocument package.");
        using var reader = new StreamReader(
            mimeTypeEntry.Open(),
            Encoding.ASCII,
            detectEncodingFromByteOrderMarks: false);
        var actualMediaType = reader.ReadToEnd();
        if (!string.Equals(actualMediaType, expectedMediaType, StringComparison.Ordinal))
        {
            throw new InvalidDataException(
                "LibreOffice output has an unexpected OpenDocument media type.");
        }
    }

    private static InvalidOperationException CreateConversionException(
        string message,
        LibreOfficeProcessResult result)
    {
        var diagnostics = string.Join(
            Environment.NewLine,
            new[] { result.StandardOutput, result.StandardError }
                .Where(value => !string.IsNullOrWhiteSpace(value)))
            .Trim();

        if (diagnostics.Length > MaximumDiagnosticLength)
        {
            diagnostics = diagnostics[..MaximumDiagnosticLength];
        }

        return new InvalidOperationException(
            string.IsNullOrWhiteSpace(diagnostics)
                ? message
                : $"{message}{Environment.NewLine}{diagnostics}");
    }
}
