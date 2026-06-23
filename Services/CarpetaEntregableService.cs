namespace InformesMensuales.Services;

public class CarpetaEntregableService
{
    public static readonly string[] SubcarpetasEstandar =
    [
        "ExcelCSV", "Task", "Meet", "Implements", "Bugs", "Unit Test", "Sonar", "Git", "Anexos",
    ];

    public CrearEstructuraResult CrearEstructura(string carpetaEntregable)
    {
        var result = new CrearEstructuraResult();
        if (string.IsNullOrWhiteSpace(carpetaEntregable))
        {
            result.Error = "Indica la carpeta del entregable.";
            return result;
        }

        var raiz = carpetaEntregable.Trim();
        Directory.CreateDirectory(raiz);

        foreach (var sub in SubcarpetasEstandar)
        {
            var path = Path.Combine(raiz, sub);
            var existia = Directory.Exists(path);
            Directory.CreateDirectory(path);
            result.Creadas.Add(existia ? $"{sub} (ya existía)" : sub);
        }

        result.Ok = true;
        return result;
    }
}

public class CrearEstructuraResult
{
    public bool Ok { get; set; }
    public string? Error { get; set; }
    public List<string> Creadas { get; set; } = [];
}
