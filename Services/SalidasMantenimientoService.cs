namespace InformesMensuales.Services;

public class SalidasMantenimientoService
{
    public ArchivarSalidasResult ArchivarSalidas(string? carpetaEntregable)
    {
        var result = new ArchivarSalidasResult();
        if (string.IsNullOrWhiteSpace(carpetaEntregable))
        {
            result.Error = "Indica la carpeta del entregable.";
            return result;
        }

        var carpeta = carpetaEntregable.Trim();
        if (!Directory.Exists(carpeta))
        {
            result.Error = $"No existe la carpeta: {carpeta}";
            return result;
        }

        var candidatos = Directory.GetFiles(carpeta, "*.*", SearchOption.TopDirectoryOnly)
            .Where(EsSalidaGenerada)
            .ToList();

        if (candidatos.Count == 0)
        {
            result.Error = "No hay salidas previas para archivar.";
            return result;
        }

        var destino = Path.Combine(carpeta, "salidas", DateTime.Now.ToString("yyyyMMdd_HHmmss"));
        Directory.CreateDirectory(destino);

        foreach (var archivo in candidatos)
        {
            var nombre = Path.GetFileName(archivo);
            var to = Path.Combine(destino, nombre);
            File.Move(archivo, to, overwrite: true);
            result.Archivados.Add(nombre);
        }

        result.Ok = true;
        result.CarpetaDestino = destino;
        return result;
    }

    private static bool EsSalidaGenerada(string ruta)
    {
        var nombre = Path.GetFileName(ruta);
        if (nombre.Equals("generacion.log", StringComparison.OrdinalIgnoreCase)) return false;
        if (nombre.Equals("entregable.config.json", StringComparison.OrdinalIgnoreCase)) return false;

        return nombre.EndsWith(".zip", StringComparison.OrdinalIgnoreCase)
               || nombre.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)
               || nombre.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)
               || nombre.EndsWith(".txt", StringComparison.OrdinalIgnoreCase);
    }
}

public class ArchivarSalidasResult
{
    public bool Ok { get; set; }
    public string? Error { get; set; }
    public string? CarpetaDestino { get; set; }
    public List<string> Archivados { get; set; } = [];
}
