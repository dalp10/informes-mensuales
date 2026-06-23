namespace InformesMensuales.Models;

public class ChecklistItem
{
    public string Titulo { get; set; } = "";
    public string Detalle { get; set; } = "";
    public ChecklistEstado Estado { get; set; }
    /// <summary>Ruta de carpeta o archivo a abrir al hacer clic (opcional).</summary>
    public string? RutaAbrir { get; set; }
}
