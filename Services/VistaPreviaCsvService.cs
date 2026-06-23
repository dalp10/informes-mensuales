using InformesMensuales.Models;

namespace InformesMensuales.Services;

public class VistaPreviaCsvService
{
    private readonly TablaArchivoReaderService _reader;

    public VistaPreviaCsvService(TablaArchivoReaderService reader) => _reader = reader;

    public VistaPreviaCsvResult ObtenerVistaPrevia(MineduDatos datos, int maxFilas = 8)
    {
        var result = new VistaPreviaCsvResult();
        var carpeta = datos.CarpetaEntregable?.Trim() ?? "";
        if (string.IsNullOrWhiteSpace(carpeta) || !Directory.Exists(carpeta))
        {
            result.Error = "La carpeta del entregable no existe.";
            return result;
        }

        var ev = datos.Evidencias.FirstOrDefault();
        var archivo = string.IsNullOrWhiteSpace(ev?.ArchivoTabla) ? "Actividades.csv" : ev.ArchivoTabla.Trim();
        var sub = string.IsNullOrWhiteSpace(ev?.CarpetaTabla) ? "ExcelCSV" : AnexoGeneratorService.NormalizarCarpetaTabla(ev.CarpetaTabla);
        var ruta = Path.Combine(carpeta, sub, archivo);

        if (!File.Exists(ruta))
        {
            var baseName = Path.GetFileNameWithoutExtension(archivo);
            ruta = Path.Combine(carpeta, sub, baseName + ".csv");
            if (!File.Exists(ruta))
                ruta = Path.Combine(carpeta, sub, baseName + ".xlsx");
        }

        if (!File.Exists(ruta))
        {
            result.Error = $"No se encontró el archivo en {Path.Combine(carpeta, sub)}";
            return result;
        }

        var lectura = _reader.Leer(ruta);
        if (!lectura.Ok)
        {
            result.Error = lectura.Error;
            return result;
        }

        result.Ok = true;
        result.Ruta = ruta;
        result.Columnas = lectura.Filas.Count > 0 ? lectura.Filas[0].Length : 0;
        result.Filas = lectura.Filas.Take(maxFilas + 1).ToList();
        return result;
    }
}
