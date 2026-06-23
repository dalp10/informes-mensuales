using InformesMensuales.Services;
using Xunit;

namespace InformesMensuales.Tests;

public class ExcelCsvPathTests
{
    [Theory]
    [InlineData("Excel/CSV", "ExcelCSV")]
    [InlineData("ExcelCSV", "ExcelCSV")]
    [InlineData("  excel/csv  ", "ExcelCSV")]
    [InlineData("", "")]
    public void NormalizarCarpetaTabla_ConvierteSlash(string input, string expected) =>
        Assert.Equal(expected, AnexoGeneratorService.NormalizarCarpetaTabla(input));
}
