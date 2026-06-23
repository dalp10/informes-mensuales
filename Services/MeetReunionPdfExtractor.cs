using System.Text;
using System.Text.RegularExpressions;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

/// <summary>
/// Construye la tabla de reuniones (Anexo Meet) a partir de PDFs de Azure Boards.
/// Estructura: ID Tarea | Título/Reunión | Fecha | Descripción principal | Acuerdos sostenidos
/// </summary>
public class MeetReunionPdfExtractor
{
    private static readonly string[] Encabezados =
    [
        "ID Tarea",
        "Título / Reunión",
        "Fecha",
        "Descripción principal",
        "Acuerdos sostenidos",
    ];

    private static readonly Regex RxArchivoTask = new(
        @"Task\s+(\d+)_\s*(.+?)(?:\s*-\s*Boards|\s*-\s*REUNI[ÓO]N|\s*-\s*Reuni[oó]n)",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex RxFechaEnNombre = new(
        @"\((\d{2})[_/.-](\d{2})[_/.-](\d{4})\)",
        RegexOptions.Compiled);

    private readonly PdfReaderService _pdf;
    private readonly ILogger<MeetReunionPdfExtractor> _logger;

    public MeetReunionPdfExtractor(PdfReaderService pdf, ILogger<MeetReunionPdfExtractor> logger)
    {
        _pdf    = pdf;
        _logger = logger;
    }

    public MeetReunionResult ExtraerTablaDesdeCarpeta(string carpetaEntregable, string subcarpetaMeet)
    {
        var carpetaMeet = Path.Combine(carpetaEntregable, subcarpetaMeet.Trim());
        if (!Directory.Exists(carpetaMeet))
            return MeetReunionResult.Fallo($"No existe la carpeta: {carpetaMeet}");

        var pdfsIndividuales = Directory.GetFiles(carpetaMeet, "*.pdf", SearchOption.AllDirectories)
            .Where(p => !EsPdfUnificado(p))
            .Where(p => RxArchivoTask.IsMatch(Path.GetFileName(p)))
            .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
            .ToList();

        var filasPorTarea = new Dictionary<string, ReunionFila>(StringComparer.OrdinalIgnoreCase);

        foreach (var pdf in pdfsIndividuales)
        {
            var fila = ExtraerDesdePdf(pdf);
            if (fila is null) continue;

            var clave = fila.IdTarea;
            if (filasPorTarea.TryGetValue(clave, out var existente))
                filasPorTarea[clave] = CombinarFilas(existente, fila);
            else
                filasPorTarea[clave] = fila;
        }

        if (filasPorTarea.Count == 0)
        {
            var desdeUnificado = ExtraerDesdePdfsUnificados(carpetaMeet);
            foreach (var f in desdeUnificado)
            {
                if (filasPorTarea.TryGetValue(f.IdTarea, out var existente))
                    filasPorTarea[f.IdTarea] = CombinarFilas(existente, f);
                else
                    filasPorTarea[f.IdTarea] = f;
            }
        }

        if (filasPorTarea.Count == 0)
            return MeetReunionResult.Fallo(
                "No se encontraron PDFs de tareas (Task NNNNN_...) en Meet. " +
                "Coloca los PDF de Boards en la carpeta Meet (fuera de Unificado) o revisa los nombres.");

        var filasOrdenadas = filasPorTarea.Values
            .OrderBy(f => int.TryParse(f.IdTarea, out var id) ? id : 0)
            .ToList();

        var tabla = new List<string[]> { Encabezados };
        tabla.AddRange(filasOrdenadas.Select(f => f.ToRow()));

        _logger.LogInformation("Tabla Meet: {N} reuniones desde {C}", filasOrdenadas.Count, carpetaMeet);
        return MeetReunionResult.Exito(tabla, pdfsIndividuales.Count);
    }

    private static bool EsPdfUnificado(string ruta)
    {
        var path = ruta.Replace('\\', '/');
        return path.Contains("/Unificado/", StringComparison.OrdinalIgnoreCase) ||
               Path.GetFileName(ruta).StartsWith("ilovepdf", StringComparison.OrdinalIgnoreCase);
    }

    private ReunionFila? ExtraerDesdePdf(string rutaPdf)
    {
        var nombre = Path.GetFileName(rutaPdf);
        var m = RxArchivoTask.Match(nombre);
        if (!m.Success) return null;

        var id     = m.Groups[1].Value;
        var titulo = ReunionTextoHelper.LimpiarTitulo(m.Groups[2].Value);

        var texto = LeerTextoPdf(rutaPdf);
        var fecha = ReunionTextoHelper.ExtraerFechaPreferida(texto, ExtraerFechaDesdeNombre(nombre));

        var (descripcion, acuerdos) = ReunionTextoHelper.ExtraerYMejorar(texto, titulo, fecha);

        return new ReunionFila(id, titulo, fecha, descripcion, acuerdos);
    }

    private List<ReunionFila> ExtraerDesdePdfsUnificados(string carpetaMeet)
    {
        var resultado = new List<ReunionFila>();
        var unificados = Directory.GetFiles(carpetaMeet, "*.pdf", SearchOption.AllDirectories)
            .Where(p => EsPdfUnificado(p) || Path.GetDirectoryName(p)?.EndsWith("Unificado", StringComparison.OrdinalIgnoreCase) == true)
            .ToList();

        foreach (var pdf in unificados)
        {
            var texto = LeerTextoPdf(pdf);
            var partes = Regex.Split(texto, @"(?=Task\s+\d+_)", RegexOptions.IgnoreCase)
                .Where(p => p.Length > 80)
                .ToList();

            foreach (var parte in partes)
            {
                var m = RxArchivoTask.Match(parte);
                if (!m.Success)
                {
                    m = Regex.Match(parte, @"Task\s+(\d+)[_\s]+(.{20,200}?)(?:REUNI|Boards)", RegexOptions.IgnoreCase);
                    if (!m.Success) continue;
                }

                var tituloParte = ReunionTextoHelper.LimpiarTitulo(m.Groups[2].Value);
                var fechaParte  = ReunionTextoHelper.ExtraerFechaPreferida(parte);
                var (desc, acu)  = ReunionTextoHelper.ExtraerYMejorar(parte, tituloParte, fechaParte);

                var fila = new ReunionFila(m.Groups[1].Value, tituloParte, fechaParte, desc, acu);

                resultado.Add(fila);
            }
        }

        return resultado;
    }

    private string LeerTextoPdf(string ruta)
    {
        try
        {
            var bytes = File.ReadAllBytes(ruta);
            var res   = _pdf.Leer(bytes);
            return res.Ok ? res.TextoCompleto : "";
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "No se pudo leer PDF {R}", ruta);
            return "";
        }
    }

    private static string? ExtraerFechaDesdeNombre(string nombre)
    {
        var m = RxFechaEnNombre.Match(nombre);
        if (!m.Success) return null;
        return $"{int.Parse(m.Groups[1].Value)}/{int.Parse(m.Groups[2].Value)}/{m.Groups[3].Value}";
    }

    private static ReunionFila CombinarFilas(ReunionFila a, ReunionFila b)
    {
        var desc = a.Descripcion.Length >= b.Descripcion.Length ? a.Descripcion : b.Descripcion;
        var acu  = string.Join(" ", new[] { a.Acuerdos, b.Acuerdos }.Where(s => !string.IsNullOrWhiteSpace(s)).Distinct());
        var fecha = !string.IsNullOrWhiteSpace(a.Fecha) ? a.Fecha : b.Fecha;
        return new ReunionFila(a.IdTarea, a.Titulo, fecha, desc, acu);
    }

    private record ReunionFila(string IdTarea, string Titulo, string Fecha, string Descripcion, string Acuerdos)
    {
        public string[] ToRow() => [IdTarea, Titulo, Fecha, Descripcion, Acuerdos];
    }
}

public class MeetReunionResult
{
    public List<string[]> Filas { get; private set; } = [];
    public int PdfsProcesados { get; private set; }
    public string? Error { get; private set; }
    public bool Ok => Error is null;

    public static MeetReunionResult Exito(List<string[]> filas, int pdfs) =>
        new() { Filas = filas, PdfsProcesados = pdfs };

    public static MeetReunionResult Fallo(string msg) =>
        new() { Error = msg };
}
