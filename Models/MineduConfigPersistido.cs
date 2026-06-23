namespace InformesMensuales.Models;

/// <summary>Configuración guardada en la carpeta del entregable (entregable.config.json).</summary>
public class MineduConfigPersistido
{
    public MineduDatos Datos { get; set; } = new();
    public List<PdfUnificadoItem>? PdfUnificado { get; set; }
    public DateTime GuardadoUtc { get; set; } = DateTime.UtcNow;
}
