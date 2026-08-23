using System.Text.RegularExpressions;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

/// <summary>
/// Tabla de anexo Implements / desarrollo: ID Tarea | Fecha (Cierre) | Descripción (título en negrita + texto).
/// </summary>
public class ImplementPdfExtractor
{
    private static readonly string[] Encabezados =
    [
        "ID Tarea",
        "Fecha (Cierre)",
        "Descripción",
    ];

    // Nombre de archivo generado por AzureDevOpsService: "{TipoWorkItem} {Id}_ {Titulo}.pdf" —
    // TipoWorkItem es "Task" para actividades o "Bug" para incidencias (carpeta Bugs).
    private static readonly Regex RxArchivo = new(
        @"^(?:Task|Bug)\s+(\d+)_\s*(.+)\.pdf$",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    // Corta un sufijo de convención de nombre si está presente (ej. "- ATENCION BUGS QA (fecha)");
    // si el título no trae ninguno de estos marcadores (caso típico de Bugs), se conserva completo.
    private static readonly Regex RxCorteSufijo = new(
        @"\s*-\s*(?:Boards|An[aá]lisis|Estimaci\w*|Desarrollo|ATENCION\w*|RFC)\b.*$",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private readonly PdfReaderService _pdf;
    private readonly ILogger<ImplementPdfExtractor> _logger;

    public ImplementPdfExtractor(PdfReaderService pdf, ILogger<ImplementPdfExtractor> logger)
    {
        _pdf    = pdf;
        _logger = logger;
    }

    public ImplementTablaResult ExtraerTablaDesdeCarpeta(string carpetaEntregable, string subcarpeta)
    {
        var carpeta = Path.Combine(carpetaEntregable, subcarpeta.Trim());
        if (!Directory.Exists(carpeta))
            return ImplementTablaResult.Fallo($"No existe la carpeta: {carpeta}");

        var pdfs = Directory.GetFiles(carpeta, "*.pdf", SearchOption.AllDirectories)
            .Where(p => RxArchivo.IsMatch(Path.GetFileName(p)))
            .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (pdfs.Count == 0)
            return ImplementTablaResult.Fallo(
                $"No se encontraron PDFs «Task N_...» o «Bug N_...» en '{subcarpeta}'.");

        var filasPorId = new Dictionary<string, ImplementFila>(StringComparer.OrdinalIgnoreCase);

        foreach (var pdf in pdfs)
        {
            var fila = ExtraerDesdePdf(pdf);
            if (fila is null) continue;

            if (filasPorId.TryGetValue(fila.IdTarea, out var existente))
                filasPorId[fila.IdTarea] = Combinar(existente, fila);
            else
                filasPorId[fila.IdTarea] = fila;
        }

        var ordenadas = filasPorId.Values
            .OrderBy(f => int.TryParse(f.IdTarea, out var id) ? id : 0)
            .ToList();

        var tabla = new List<string[]> { Encabezados };
        tabla.AddRange(ordenadas.Select(f => f.ToRow()));

        _logger.LogInformation("Tabla Implements: {N} tareas desde {C}", ordenadas.Count, carpeta);
        return ImplementTablaResult.Exito(tabla, pdfs.Count);
    }

    private ImplementFila? ExtraerDesdePdf(string rutaPdf)
    {
        var nombre = Path.GetFileName(rutaPdf);
        var m = RxArchivo.Match(nombre);
        if (!m.Success) return null;

        var id     = m.Groups[1].Value;
        var titulo = RxCorteSufijo.Replace(m.Groups[2].Value, "").Trim();

        var texto = LeerTextoPdf(rutaPdf);
        var fecha = ReunionTextoHelper.ExtraerFechaPreferida(texto);
        var cuerpo = ImplementTextoHelper.ExtraerCuerpoDescripcion(texto);
        var desc   = ImplementTextoHelper.FormatearCeldaDescripcion(titulo, cuerpo);

        return new ImplementFila(id, fecha, desc);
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

    private static ImplementFila Combinar(ImplementFila a, ImplementFila b)
    {
        var desc = a.Descripcion.Length >= b.Descripcion.Length ? a.Descripcion : b.Descripcion;
        var fecha = !string.IsNullOrWhiteSpace(a.Fecha) ? a.Fecha : b.Fecha;
        return new ImplementFila(a.IdTarea, fecha, desc);
    }

    private record ImplementFila(string IdTarea, string Fecha, string Descripcion)
    {
        public string[] ToRow() => [IdTarea, Fecha, Descripcion];
    }
}

public class ImplementTablaResult
{
    public List<string[]> Filas { get; private set; } = [];
    public int PdfsProcesados { get; private set; }
    public string? Error { get; private set; }
    public bool Ok => Error is null;

    public static ImplementTablaResult Exito(List<string[]> filas, int pdfs) =>
        new() { Filas = filas, PdfsProcesados = pdfs };

    public static ImplementTablaResult Fallo(string msg) =>
        new() { Error = msg };
}
