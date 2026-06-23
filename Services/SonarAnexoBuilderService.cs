using DocumentFormat.OpenXml.Packaging;
using Wp = DocumentFormat.OpenXml.Wordprocessing;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

/// <summary>
/// ANEXO SonarQube: plantilla <c>anexo_sonar_plantilla.docx</c> + capturas en carpeta Sonar.
/// </summary>
public class SonarAnexoBuilderService
{
    private readonly IWebHostEnvironment _env;
    private readonly ILogger<SonarAnexoBuilderService> _logger;

    public SonarAnexoBuilderService(IWebHostEnvironment env, ILogger<SonarAnexoBuilderService> logger)
    {
        _env    = env;
        _logger = logger;
    }

    public AnexoPlantillaResult Generar(int numeroAnexo, string tituloEvidencia, MineduDatos datos, IReadOnlyList<string> rutasImagenes)
    {
        var plantilla = Path.Combine(_env.ContentRootPath, "plantillas", "anexo_sonar_plantilla.docx");
        if (!File.Exists(plantilla))
            return AnexoPlantillaResult.Fallo("No se encontró plantillas/anexo_sonar_plantilla.docx.");

        using var ms = new MemoryStream();
        using (var fs = File.OpenRead(plantilla))
            fs.CopyTo(ms);
        ms.Position = 0;

        int reemplazadas;
        using (var doc = WordprocessingDocument.Open(ms, true))
        {
            var body = doc.MainDocumentPart!.Document.Body! as Wp.Body;
            if (body is null)
                return AnexoPlantillaResult.Fallo("Plantilla Sonar sin cuerpo de documento.");

            var cfg = datos.Sonar;
            var tituloMayus = tituloEvidencia.Trim().ToUpperInvariant();

            AnexoPlantillaImagenesCore.ReemplazarNumeroAnexo(body, numeroAnexo);
            AnexoPlantillaImagenesCore.ReemplazarTituloEvidencia(body, tituloMayus, CoincideTituloSonar);
            AnexoPlantillaImagenesCore.ReemplazarCampoEtiqueta(body, "PROYECTO:", cfg.Proyecto);
            AnexoPlantillaImagenesCore.ReemplazarCampoEtiqueta(body, "REFERENCIA:", cfg.Referencia);
            AnexoPlantillaImagenesCore.ReemplazarCampoEtiqueta(body, "RESPONSABLE:", cfg.Responsable);
            AnexoPlantillaImagenesCore.ReemplazarCampoEtiqueta(body, "MODALIDAD:", cfg.Modalidad);
            AnexoPlantillaImagenesCore.ReemplazarFechaEmision(body, cfg.FechaEmisionTexto);
            AnexoPlantillaImagenesCore.ReemplazarEnTodosLosTextos(body, "RFC-2025-011", cfg.ReferenciaCorta);

            reemplazadas = AnexoPlantillaImagenesCore.ReemplazarImagenes(doc.MainDocumentPart, rutasImagenes);
            doc.MainDocumentPart.Document.Save();
        }

        ms.Position = 0;
        var bytes = ms.ToArray();

        _logger.LogInformation(
            "Anexo Sonar {N}: fecha={Fecha}, {Img} imagen(es).",
            numeroAnexo, datos.Sonar.FechaEmisionTexto, reemplazadas);

        return AnexoPlantillaResult.Exito(bytes, reemplazadas, rutasImagenes.Count);
    }

    public static List<string> ListarImagenesCarpeta(string carpetaEntregable, string subcarpeta) =>
        AnexoPlantillaImagenesCore.ListarImagenesCarpeta(carpetaEntregable, subcarpeta, "Sonar");

    private static bool CoincideTituloSonar(string texto) =>
        texto.Contains("SONARQUBE", StringComparison.OrdinalIgnoreCase) &&
        texto.Contains("EVIDENCIA", StringComparison.OrdinalIgnoreCase);
}
