using System.Text.RegularExpressions;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

/// <summary>
/// Tabla de anexo pruebas unitarias: ID Tarea | Fecha | Descripción (desde PDFs en Unit Test).
/// </summary>
public class UnitTestPdfExtractor
{
    private static readonly string[] Encabezados =
    [
        "ID Tarea",
        "Fecha",
        "Descripción / Resultado",
    ];

    private static readonly Regex RxArchivoTask = new(
        @"Task\s+(\d+)_\s*(.+)",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private readonly PdfReaderService _pdf;
    private readonly ILogger<UnitTestPdfExtractor> _logger;

    public UnitTestPdfExtractor(PdfReaderService pdf, ILogger<UnitTestPdfExtractor> logger)
    {
        _pdf    = pdf;
        _logger = logger;
    }

    public UnitTestTablaResult ExtraerTablaDesdeCarpeta(string carpetaEntregable, string subcarpeta)
    {
        var carpeta = Path.Combine(carpetaEntregable, subcarpeta.Trim());
        if (!Directory.Exists(carpeta))
            return UnitTestTablaResult.Fallo($"No existe la carpeta: {carpeta}");

        var pdfs = Directory.GetFiles(carpeta, "*.pdf", SearchOption.AllDirectories)
            .Where(p => !EsPdfAuxiliar(p))
            .Where(p => RxArchivoTask.IsMatch(Path.GetFileName(p)))
            .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (pdfs.Count == 0)
            return UnitTestTablaResult.Fallo(
                $"No se encontraron PDFs Task NNNNN_... en '{subcarpeta}'. " +
                "Coloca los PDF de Azure Boards en la carpeta Unit Test.");

        var filasPorId = new Dictionary<string, UnitTestFila>(StringComparer.OrdinalIgnoreCase);

        foreach (var pdf in pdfs)
        {
            var fila = ExtraerDesdePdf(pdf);
            if (fila is null) continue;

            if (filasPorId.TryGetValue(fila.IdTarea, out var existente))
                filasPorId[fila.IdTarea] = Combinar(existente, fila);
            else
                filasPorId[fila.IdTarea] = fila;
        }

        if (filasPorId.Count == 0)
            return UnitTestTablaResult.Fallo(
                "No se pudo extraer datos de los PDF en Unit Test. Revise que sean exportaciones de Boards.");

        var ordenadas = filasPorId.Values
            .OrderBy(f => int.TryParse(f.IdTarea, out var id) ? id : 0)
            .ToList();

        var tabla = new List<string[]> { Encabezados };
        tabla.AddRange(ordenadas.Select(f => f.ToRow()));

        _logger.LogInformation("Tabla Unit Test: {N} tareas desde {C}", ordenadas.Count, carpeta);
        return UnitTestTablaResult.Exito(tabla, pdfs.Count);
    }

    private UnitTestFila? ExtraerDesdePdf(string rutaPdf)
    {
        var nombre = Path.GetFileName(rutaPdf);
        var m = RxArchivoTask.Match(nombre);
        if (!m.Success) return null;

        var id     = m.Groups[1].Value;
        var titulo = m.Groups[2].Value;

        var texto = LeerTextoPdf(rutaPdf);
        var fecha = ReunionTextoHelper.ExtraerFechaPreferida(texto);
        var cuerpo = ImplementTextoHelper.ExtraerCuerpoDescripcion(texto);
        var desc   = FormatearDescripcionPrueba(titulo, cuerpo);

        return new UnitTestFila(id, fecha, desc);
    }

    private static string FormatearDescripcionPrueba(string titulo, string cuerpo)
    {
        if (string.IsNullOrWhiteSpace(cuerpo))
            cuerpo = "Pruebas unitarias y/o preliminares registradas en el periodo del entregable.";
        return ImplementTextoHelper.FormatearCeldaDescripcion(titulo, cuerpo);
    }

    private string LeerTextoPdf(string ruta)
    {
        try
        {
            var res = _pdf.Leer(File.ReadAllBytes(ruta));
            return res.Ok ? res.TextoCompleto : "";
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Error leyendo PDF {R}", ruta);
            return "";
        }
    }

    private static UnitTestFila Combinar(UnitTestFila a, UnitTestFila b)
    {
        var desc = a.Descripcion.Length >= b.Descripcion.Length ? a.Descripcion : b.Descripcion;
        var fecha = !string.IsNullOrWhiteSpace(a.Fecha) ? a.Fecha : b.Fecha;
        return new UnitTestFila(a.IdTarea, fecha, desc);
    }

    private static bool EsPdfAuxiliar(string ruta)
    {
        var path = ruta.Replace('\\', '/');
        if (path.Contains("/Unificado/", StringComparison.OrdinalIgnoreCase))
            return true;

        var nombre = Path.GetFileName(ruta);
        return nombre.StartsWith("ilovepdf", StringComparison.OrdinalIgnoreCase);
    }

    private record UnitTestFila(string IdTarea, string Fecha, string Descripcion)
    {
        public string[] ToRow() => [IdTarea, Fecha, Descripcion];
    }
}

public class UnitTestTablaResult
{
    public List<string[]> Filas { get; private set; } = [];
    public int PdfsProcesados { get; private set; }
    public string? Error { get; private set; }
    public bool Ok => Error is null;

    public static UnitTestTablaResult Exito(List<string[]> filas, int pdfs) =>
        new() { Filas = filas, PdfsProcesados = pdfs };

    public static UnitTestTablaResult Fallo(string msg) =>
        new() { Error = msg };
}
