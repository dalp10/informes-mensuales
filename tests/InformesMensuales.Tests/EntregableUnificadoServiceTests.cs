using InformesMensuales.Models;
using InformesMensuales.Services;
using Microsoft.Extensions.Logging.Abstractions;
using Xunit;

namespace InformesMensuales.Tests;

public class EntregableUnificadoServiceTests
{
    [Fact]
    public void ListarPdfDisponibles_ExcluyeUnificadosPrevios()
    {
        var temp = Directory.CreateTempSubdirectory();
        try
        {
            File.WriteAllBytes(Path.Combine(temp.FullName, "1. FORMATO - ELEVA PRODUCTO.pdf"), [1]);
            File.WriteAllBytes(Path.Combine(temp.FullName, "UNIFICADO_DAYER_LOPEZ.pdf"), [1]);
            File.WriteAllBytes(Path.Combine(temp.FullName, "Entregable PRIMER OS 0003492 SINAD 0408757.pdf"), [1]);

            var datos = new MineduDatos
            {
                CarpetaEntregable = temp.FullName,
                NumeroSinad = "0408757",
            };

            var svc = new EntregableUnificadoService(
                new PdfMergeService(NullLogger<PdfMergeService>.Instance),
                NullLogger<EntregableUnificadoService>.Instance);

            var lista = svc.ListarPdfDisponibles(datos);
            Assert.Single(lista);
            Assert.Contains("1. FORMATO - ELEVA PRODUCTO.pdf", lista[0].Ruta, StringComparison.OrdinalIgnoreCase);
        }
        finally
        {
            temp.Delete(recursive: true);
        }
    }

    [Fact]
    public void NombreArchivoUnificadoPersonal_NormalizaPrefijo()
    {
        var datos = new MineduDatos { NombreUnificadoPersonal = "UNIFICADO_dayer lopez" };
        Assert.Equal("UNIFICADO_DAYER_LOPEZ", datos.NombreArchivoUnificadoPersonal);
    }
}
