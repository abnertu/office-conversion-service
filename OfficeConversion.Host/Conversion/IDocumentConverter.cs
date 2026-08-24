namespace OfficeConversion.Conversion;

internal interface IDocumentConverter
{
    void Convert(
        string inputPath,
        string outputPath,
        ConversionTarget target,
        CancellationToken cancellationToken);
}
