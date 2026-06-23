namespace InformesMensuales.Models;

/// <summary>PDF candidato para el entregable único (selección y orden manual).</summary>
public class PdfUnificadoItem
{
    public string Ruta { get; set; } = "";
    public bool Incluido { get; set; } = true;
    public int Orden { get; set; }

    public string NombreArchivo => Path.GetFileName(Ruta);
}
