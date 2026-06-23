using DocumentFormat.OpenXml.Packaging;
using Wp = DocumentFormat.OpenXml.Wordprocessing;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

/// <summary>
/// ANEXO GIT: plantilla <c>anexo_git_plantilla.docx</c> + capturas en carpeta Git.
/// </summary>
public class GitAnexoBuilderService
{
    private readonly IWebHostEnvironment _env;
    private readonly ILogger<GitAnexoBuilderService> _logger;

    public GitAnexoBuilderService(IWebHostEnvironment env, ILogger<GitAnexoBuilderService> logger)
    {
        _env    = env;
        _logger = logger;
    }

    public AnexoPlantillaResult Generar(int numeroAnexo, string tituloEvidencia, MineduDatos datos, IReadOnlyList<string> rutasImagenes)
    {
        var plantilla = Path.Combine(_env.ContentRootPath, "plantillas", "anexo_git_plantilla.docx");
        if (!File.Exists(plantilla))
            return AnexoPlantillaResult.Fallo("No se encontró plantillas/anexo_git_plantilla.docx.");

        var url = ResolverUrlGit(datos);

        using var ms = new MemoryStream();
        using (var fs = File.OpenRead(plantilla))
            fs.CopyTo(ms);
        ms.Position = 0;

        int reemplazadas;
        using (var doc = WordprocessingDocument.Open(ms, true))
        {
            var body = doc.MainDocumentPart!.Document.Body! as Wp.Body;
            if (body is null)
                return AnexoPlantillaResult.Fallo("Plantilla GIT sin cuerpo de documento.");

            var tituloMayus = tituloEvidencia.Trim().ToUpperInvariant();

            AnexoPlantillaImagenesCore.ReemplazarNumeroAnexo(body, numeroAnexo);
            AnexoPlantillaImagenesCore.ReemplazarTituloEvidencia(body, tituloMayus, CoincideTituloGit);
            AnexoPlantillaImagenesCore.ReemplazarHyperlinkGit(body, url);

            reemplazadas = AnexoPlantillaImagenesCore.ReemplazarImagenes(doc.MainDocumentPart, rutasImagenes);
            doc.MainDocumentPart.Document.Save();
        }

        ms.Position = 0;
        var bytes = ms.ToArray();

        _logger.LogInformation(
            "Anexo GIT {N}: url={Url}, {Img} imagen(es).",
            numeroAnexo, url, reemplazadas);

        return AnexoPlantillaResult.Exito(bytes, reemplazadas, rutasImagenes.Count);
    }

    public static List<string> ListarImagenesCarpeta(string carpetaEntregable, string subcarpeta) =>
        AnexoPlantillaImagenesCore.ListarImagenesCarpeta(carpetaEntregable, subcarpeta, "Git");

    private static string ResolverUrlGit(MineduDatos datos)
    {
        if (!string.IsNullOrWhiteSpace(datos.Git.UrlGit))
            return datos.Git.UrlGit.Trim();

        var repo = datos.Repositorios.FirstOrDefault(r => !string.IsNullOrWhiteSpace(r.Url));
        return repo?.Url.Trim() ?? datos.Git.UrlGit;
    }

    private static bool CoincideTituloGit(string texto)
    {
        var norm = AnexoPlantillaImagenesCore.RemoverTildes(texto);
        return norm.Contains("GIT", StringComparison.OrdinalIgnoreCase) &&
               (norm.Contains("CODIGO", StringComparison.OrdinalIgnoreCase) ||
                norm.Contains("REPOSITORIO", StringComparison.OrdinalIgnoreCase) ||
                norm.Contains("EVIDENCIA", StringComparison.OrdinalIgnoreCase));
    }
}
