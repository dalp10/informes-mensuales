namespace InformesMensuales.Models;

public class FlujoCompletoPaso
{
    public string Nombre { get; set; } = "";
    public bool Ok { get; set; }
    public string? Detalle { get; set; }
}

public class FlujoCompletoResult
{
    public bool Ok { get; set; }
    public List<FlujoCompletoPaso> Pasos { get; set; } = [];
    public string? Error { get; set; }
    public string? RutaPdfUnificado { get; set; }
    public int Porcentaje { get; set; }
}

public class VistaPreviaCsvResult
{
    public bool Ok { get; set; }
    public string? Error { get; set; }
    public string? Ruta { get; set; }
    public int Columnas { get; set; }
    public List<string[]> Filas { get; set; } = [];
}
