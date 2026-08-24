using System.IO.Compression;
using System.Diagnostics;
using System.Text;
using Microsoft.Extensions.Logging.Abstractions;
using Microsoft.Extensions.Options;
using OfficeConversion.Conversion;
using Xunit;

namespace OfficeConversion.Tests;

public sealed class LibreOfficeDocumentConverterTests : IDisposable
{
    private readonly string _workDirectory = Path.Combine(
        Path.GetTempPath(),
        "office-conversion-tests",
        Guid.NewGuid().ToString("N"));

    public LibreOfficeDocumentConverterTests()
    {
        Directory.CreateDirectory(_workDirectory);
    }

    [Theory]
    [InlineData(ConversionTarget.WordPdf, "pdf:writer_pdf_Export")]
    [InlineData(ConversionTarget.WordOdt, "odt:writer8")]
    [InlineData(ConversionTarget.ExcelPdf, "pdf:calc_pdf_Export")]
    [InlineData(ConversionTarget.ExcelOds, "ods:calc8")]
    public void Convert_UsesIsolatedProfileAndExpectedFilter(
        ConversionTarget target,
        string expectedFilter)
    {
        var inputPath = CreateInput(target);
        var outputPath = Path.Combine(
            _workDirectory,
            $"output{target.OutputExtension()}");
        var runner = new FakeLibreOfficeProcessRunner(command =>
        {
            CreateValidOutput(command, target);
            return new LibreOfficeProcessResult(0, "converted", string.Empty);
        });
        var converter = CreateConverter(runner);

        converter.Convert(
            inputPath,
            outputPath,
            target,
            CancellationToken.None);

        Assert.True(File.Exists(outputPath));
        Assert.NotNull(runner.LastCommand);
        Assert.Contains(expectedFilter, runner.LastCommand.Arguments);
        Assert.Contains(
            runner.LastCommand.Arguments,
            argument => argument.StartsWith(
                "-env:UserInstallation=file:",
                StringComparison.Ordinal));
        Assert.DoesNotContain('"', runner.LastCommand.Arguments.SelectMany(value => value));
    }

    [Fact]
    public void Convert_WhenLibreOfficeFails_IncludesBoundedDiagnostics()
    {
        var inputPath = CreateInput(ConversionTarget.WordPdf);
        var outputPath = Path.Combine(_workDirectory, "output.pdf");
        var runner = new FakeLibreOfficeProcessRunner(_ =>
            new LibreOfficeProcessResult(12, "", new string('x', 5000)));
        var converter = CreateConverter(runner);

        var exception = Assert.Throws<InvalidOperationException>(() =>
            converter.Convert(
                inputPath,
                outputPath,
                ConversionTarget.WordPdf,
                CancellationToken.None));

        Assert.Contains("code 12", exception.Message);
        Assert.True(exception.Message.Length < 4200);
    }

    [Fact]
    public void Convert_WhenExpectedOutputIsMissing_Throws()
    {
        var inputPath = CreateInput(ConversionTarget.WordPdf);
        var outputPath = Path.Combine(_workDirectory, "output.pdf");
        var converter = CreateConverter(
            new FakeLibreOfficeProcessRunner(_ =>
                new LibreOfficeProcessResult(0, "", "")));

        var exception = Assert.Throws<InvalidOperationException>(() =>
            converter.Convert(
                inputPath,
                outputPath,
                ConversionTarget.WordPdf,
                CancellationToken.None));

        Assert.Contains("expected output", exception.Message);
    }

    [Fact]
    public void Convert_WhenPdfSignatureIsInvalid_Throws()
    {
        var inputPath = CreateInput(ConversionTarget.WordPdf);
        var outputPath = Path.Combine(_workDirectory, "output.pdf");
        var converter = CreateConverter(
            new FakeLibreOfficeProcessRunner(command =>
            {
                var generatedOutput = GetGeneratedOutputPath(command, ".pdf");
                File.WriteAllText(generatedOutput, "not a pdf");
                return new LibreOfficeProcessResult(0, "", "");
            }));

        var exception = Assert.Throws<InvalidDataException>(() =>
            converter.Convert(
                inputPath,
                outputPath,
                ConversionTarget.WordPdf,
                CancellationToken.None));

        Assert.Contains("valid PDF", exception.Message);
    }

    [Fact]
    public void ProcessRunner_WhenTimedOut_TerminatesItsProcessTree()
    {
        var existingPingProcesses = GetProcessIds("PING");
        var runner = new LibreOfficeProcessRunner(
            NullLogger<LibreOfficeProcessRunner>.Instance);
        var command = new LibreOfficeCommand(
            Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.System),
                "cmd.exe"),
            _workDirectory,
            ["/d", "/s", "/c", "ping -n 30 127.0.0.1 > nul"]);

        Assert.Throws<TimeoutException>(() => runner.Run(
            command,
            TimeSpan.FromMilliseconds(250),
            CancellationToken.None));

        Assert.True(SpinWait.SpinUntil(
            () => GetProcessIds("PING").IsSubsetOf(existingPingProcesses),
            TimeSpan.FromSeconds(5)));
    }

    public void Dispose()
    {
        if (Directory.Exists(_workDirectory))
        {
            Directory.Delete(_workDirectory, recursive: true);
        }
    }

    private string CreateInput(ConversionTarget target)
    {
        var extension = target is ConversionTarget.WordPdf or ConversionTarget.WordOdt
            ? ".docx"
            : ".xlsx";
        var inputPath = Path.Combine(_workDirectory, $"input{extension}");
        File.WriteAllText(inputPath, "input");
        return inputPath;
    }

    private static LibreOfficeDocumentConverter CreateConverter(
        ILibreOfficeProcessRunner runner)
    {
        return new LibreOfficeDocumentConverter(
            Options.Create(new ConversionOptions
            {
                LibreOfficeExecutablePath = "C:\\LibreOffice\\soffice.com"
            }),
            runner,
            NullLogger<LibreOfficeDocumentConverter>.Instance);
    }

    private static void CreateValidOutput(
        LibreOfficeCommand command,
        ConversionTarget target)
    {
        var outputPath = GetGeneratedOutputPath(
            command,
            target.OutputExtension());

        if (target is ConversionTarget.WordPdf or ConversionTarget.ExcelPdf)
        {
            File.WriteAllBytes(outputPath, "%PDF-1.7\n"u8.ToArray());
            return;
        }

        using var archive = ZipFile.Open(
            outputPath,
            ZipArchiveMode.Create);
        var mimeType = archive.CreateEntry(
            "mimetype",
            CompressionLevel.NoCompression);
        using var writer = new StreamWriter(
            mimeType.Open(),
            Encoding.ASCII);
        writer.Write(target.ContentType());
    }

    private static string GetGeneratedOutputPath(
        LibreOfficeCommand command,
        string extension)
    {
        var inputPath = command.Arguments[^1];
        return Path.Combine(
            command.WorkingDirectory,
            $"{Path.GetFileNameWithoutExtension(inputPath)}{extension}");
    }

    private static HashSet<int> GetProcessIds(string processName)
    {
        var processes = Process.GetProcessesByName(processName);
        try
        {
            return processes.Select(process => process.Id).ToHashSet();
        }
        finally
        {
            foreach (var process in processes)
            {
                process.Dispose();
            }
        }
    }

    private sealed class FakeLibreOfficeProcessRunner(
        Func<LibreOfficeCommand, LibreOfficeProcessResult> run) :
        ILibreOfficeProcessRunner
    {
        public LibreOfficeCommand? LastCommand { get; private set; }

        public LibreOfficeProcessResult Run(
            LibreOfficeCommand command,
            TimeSpan timeout,
            CancellationToken cancellationToken)
        {
            LastCommand = command;
            return run(command);
        }
    }
}
