namespace InformesMensuales.Services;

/// <summary>Escribe en generacion.log dentro de la carpeta del entregable.</summary>
public class GeneracionLogService
{
    public const string NombreArchivo = "generacion.log";

    public void Escribir(string? carpetaEntregable, string mensaje)
    {
        if (string.IsNullOrWhiteSpace(carpetaEntregable))
            return;

        try
        {
            var linea = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} — {mensaje}";
            var ruta = Path.Combine(carpetaEntregable.Trim(), NombreArchivo);
            File.AppendAllText(ruta, linea + Environment.NewLine);
        }
        catch
        {
            /* no bloquear el flujo */
        }
    }
}
