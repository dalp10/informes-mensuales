using System.Text.Json;
using System.Text.Json.Serialization;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

public class MineduPersistenciaService
{
  private static readonly JsonSerializerOptions JsonOpts = new()
    {
        WriteIndented = true,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
    };

    public const string NombreArchivoConfig = "entregable.config.json";

    public string RutaConfig(string carpetaEntregable) =>
        Path.Combine(carpetaEntregable.Trim(), NombreArchivoConfig);

    public async Task GuardarEnCarpetaAsync(string carpetaEntregable, MineduDatos datos, List<PdfUnificadoItem>? pdfUnificado = null)
    {
        if (string.IsNullOrWhiteSpace(carpetaEntregable) || !Directory.Exists(carpetaEntregable.Trim()))
            throw new DirectoryNotFoundException("La carpeta del entregable no existe.");

        var config = new MineduConfigPersistido
        {
            Datos       = datos,
            PdfUnificado = pdfUnificado,
            GuardadoUtc = DateTime.UtcNow,
        };

        var json = JsonSerializer.Serialize(config, JsonOpts);
        await File.WriteAllTextAsync(RutaConfig(carpetaEntregable), json);
    }

    public async Task<MineduConfigPersistido?> CargarDesdeCarpetaAsync(string carpetaEntregable)
    {
        var ruta = RutaConfig(carpetaEntregable.Trim());
        if (!File.Exists(ruta))
            return null;

        var json = await File.ReadAllTextAsync(ruta);
        return JsonSerializer.Deserialize<MineduConfigPersistido>(json, JsonOpts);
    }
}
