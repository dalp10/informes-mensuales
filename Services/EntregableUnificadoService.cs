using System.Text.RegularExpressions;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

/// <summary>
/// Une los PDF del entregable en un solo archivo:
/// 1…8 sin el 0 (Gmail/notificación OS); posiciones 2 y 3 intercambiadas; entregable producto y ANEXO 1…N.
/// </summary>
public class EntregableUnificadoService
{
    private static readonly Regex RxPrefijoNumerado = new(
        @"^\s*(\d+)\s*[\.\s]",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex RxAnexo = new(
        @"^ANEXO\s+(\d+)\s*\.pdf$",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private readonly PdfMergeService _pdfMerge;
    private readonly ILogger<EntregableUnificadoService> _logger;

    public EntregableUnificadoService(PdfMergeService pdfMerge, ILogger<EntregableUnificadoService> logger)
    {
        _pdfMerge = pdfMerge;
        _logger  = logger;
    }

    /// <summary>Lista PDFs de la carpeta con orden sugerido (marcados los que irían por defecto).</summary>
    public List<PdfUnificadoItem> ListarPdfDisponibles(MineduDatos datos)
    {
        var validacion = ValidarCarpeta(datos);
        if (validacion is not null)
            return [];

        var carpeta = datos.CarpetaEntregable.Trim();
        var nombreSalida = datos.NombreArchivoEntregableUnificado;
        var sugeridos = ResolverOrdenPdf(carpeta, nombreSalida);
        var sugeridosSet = new HashSet<string>(sugeridos, StringComparer.OrdinalIgnoreCase);

        var todos = Directory.GetFiles(carpeta, "*.pdf", SearchOption.TopDirectoryOnly)
            .Where(p => !EsSalidaUnificada(p, nombreSalida))
            .Where(p => !EsPdfAuxiliarDuplicado(p))
            .OrderBy(Path.GetFileName, StringComparer.OrdinalIgnoreCase)
            .ToList();

        var items = new List<PdfUnificadoItem>();
        var orden = 0;

        foreach (var ruta in sugeridos)
        {
            items.Add(new PdfUnificadoItem
            {
                Ruta     = ruta,
                Incluido = !EsPdfExcluidoDeUnificacion(ruta),
                Orden    = orden++,
            });
        }

        foreach (var ruta in todos)
        {
            if (sugeridosSet.Contains(ruta))
                continue;

            items.Add(new PdfUnificadoItem
            {
                Ruta     = ruta,
                Incluido = false,
                Orden    = orden++,
            });
        }

        return items;
    }

    public EntregableUnificadoResult Unificar(MineduDatos datos) =>
        Unificar(datos, null);

    public EntregableUnificadoResult Unificar(MineduDatos datos, IReadOnlyList<PdfUnificadoItem>? seleccion)
    {
        var validacion = ValidarCarpeta(datos);
        if (validacion is not null)
            return EntregableUnificadoResult.Fallo(validacion);

        var carpeta = datos.CarpetaEntregable.Trim();
        var nombreSalida = datos.NombreArchivoEntregableUnificado;
        var rutaSalida   = Path.Combine(carpeta, $"{nombreSalida}.pdf");

        List<string> rutas;
        if (seleccion is { Count: > 0 })
        {
            rutas = seleccion
                .Where(s => s.Incluido && File.Exists(s.Ruta))
                .OrderBy(s => s.Orden)
                .Select(s => s.Ruta)
                .ToList();

            if (rutas.Count == 0)
                return EntregableUnificadoResult.Fallo("Marca al menos un PDF en la lista.");
        }
        else
            rutas = ResolverOrdenPdf(carpeta, nombreSalida);

        if (rutas.Count == 0)
            return EntregableUnificadoResult.Fallo("No se encontraron PDFs para unificar en la carpeta.");

        var bytes = _pdfMerge.CombinarDesdeRutas(rutas);
        if (bytes is null || bytes.Length == 0)
            return EntregableUnificadoResult.Fallo("No se pudo combinar los PDF (archivos dañados o vacíos).");

        File.WriteAllBytes(rutaSalida, bytes);

        var nombrePersonal = datos.NombreArchivoUnificadoPersonal;
        string? rutaPersonal = null;
        if (!nombrePersonal.Equals(nombreSalida, StringComparison.OrdinalIgnoreCase))
        {
            rutaPersonal = Path.Combine(carpeta, $"{nombrePersonal}.pdf");
            File.WriteAllBytes(rutaPersonal, bytes);
            _logger.LogInformation("Copia personal del unificado: {Ruta}", rutaPersonal);
        }

        _logger.LogInformation(
            "Entregable unificado: {N} PDFs → {Ruta}",
            rutas.Count, rutaSalida);

        return EntregableUnificadoResult.Exito(rutaSalida, rutas.Count, rutas, rutaPersonal);
    }

    private static string? ValidarCarpeta(MineduDatos datos)
    {
        if (string.IsNullOrWhiteSpace(datos.CarpetaEntregable))
            return "Indica la carpeta del entregable.";

        if (string.IsNullOrWhiteSpace(datos.NumeroSinad))
            return "Indica el número SINAD.";

        var carpeta = datos.CarpetaEntregable.Trim();
        if (!Directory.Exists(carpeta))
            return $"La carpeta no existe: {carpeta}";

        return null;
    }

    /// <summary>
    /// Orden: 1…8 (sin 0); prefijo 3 antes que 2; entregable producto y anexos.
    /// </summary>
    internal static List<string> ResolverOrdenPdf(string carpeta, string nombreSalidaSinExtension)
    {
        var todos = Directory.GetFiles(carpeta, "*.pdf", SearchOption.TopDirectoryOnly)
            .Where(p => !EsSalidaUnificada(p, nombreSalidaSinExtension))
            .Where(p => !EsPdfAuxiliarDuplicado(p))
            .Where(p => !EsPdfExcluidoDeUnificacion(p))
            .ToList();

        var numerados = new Dictionary<int, string>();
        string? entregableProducto = null;
        var anexos = new Dictionary<int, string>();

        foreach (var ruta in todos)
        {
            var nombre = Path.GetFileName(ruta);

            var mAnexo = RxAnexo.Match(nombre);
            if (mAnexo.Success)
            {
                var n = int.Parse(mAnexo.Groups[1].Value);
                anexos[n] = ruta;
                continue;
            }

            if (EsEntregableProducto(nombre))
            {
                entregableProducto = ruta;
                continue;
            }

            var mNum = RxPrefijoNumerado.Match(nombre);
            if (mNum.Success)
            {
                var n = int.Parse(mNum.Groups[1].Value);
                if (n == 0)
                    continue;
                numerados[n] = ruta;
            }
        }

        var resultado = new List<string>();

        foreach (var n in numerados.Keys.OrderBy(OrdenLogicoPrefijo))
            resultado.Add(numerados[n]);

        if (entregableProducto is not null &&
            !resultado.Contains(entregableProducto, StringComparer.OrdinalIgnoreCase))
            resultado.Add(entregableProducto);

        foreach (var n in anexos.Keys.OrderBy(k => k))
            resultado.Add(anexos[n]);

        return resultado;
    }

    /// <summary>El archivo con prefijo 3 va en la posición del 2 y viceversa.</summary>
    private static int OrdenLogicoPrefijo(int prefijo) => prefijo switch
    {
        2 => 3,
        3 => 2,
        _ => prefijo,
    };

    private static bool EsEntregableProducto(string nombre) =>
        nombre.Contains("ENTREGABLE_PRODUCTO", StringComparison.OrdinalIgnoreCase) ||
        nombre.Contains("ENTREGABLE DEL PRODUCTO", StringComparison.OrdinalIgnoreCase);

    private static bool EsSalidaUnificada(string ruta, string nombreSalida)
    {
        var nombre = Path.GetFileNameWithoutExtension(ruta);
        if (nombre.Equals(nombreSalida, StringComparison.OrdinalIgnoreCase))
            return true;
        if (nombre.StartsWith("UNIFICADO_", StringComparison.OrdinalIgnoreCase))
            return true;
        return false;
    }

    /// <summary>Excluye notificación Gmail / prefijo 0 del paquete unificado.</summary>
    private static bool EsPdfExcluidoDeUnificacion(string ruta)
    {
        var nombre = Path.GetFileName(ruta);

        if (RxPrefijoNumerado.Match(nombre) is { Success: true } m &&
            int.Parse(m.Groups[1].Value) == 0)
            return true;

        if (nombre.Contains("Gmail", StringComparison.OrdinalIgnoreCase) &&
            nombre.Contains("NOTIFICACI", StringComparison.OrdinalIgnoreCase))
            return true;

        return false;
    }

    /// <summary>Evita duplicado sin firmar si existe la versión signed.</summary>
    private static bool EsPdfAuxiliarDuplicado(string ruta)
    {
        var nombre = Path.GetFileName(ruta);
        if (nombre.Contains("signed", StringComparison.OrdinalIgnoreCase))
            return false;

        if (nombre.StartsWith("10459183049-R01-E001-56.pdf", StringComparison.OrdinalIgnoreCase))
            return true;

        return false;
    }
}

public class EntregableUnificadoResult
{
    public bool Ok { get; set; }
    public string? RutaPdf { get; set; }
    /// <summary>Copia UNIFICADO_NOMBRE.pdf en la misma carpeta.</summary>
    public string? RutaPdfPersonal { get; set; }
    public int TotalPdf { get; set; }
    public List<string> ArchivosIncluidos { get; set; } = [];
    public string? Error { get; set; }

    public static EntregableUnificadoResult Exito(string ruta, int total, List<string> archivos, string? rutaPersonal = null) =>
        new() { Ok = true, RutaPdf = ruta, RutaPdfPersonal = rutaPersonal, TotalPdf = total, ArchivosIncluidos = archivos };

    public static EntregableUnificadoResult Fallo(string msg) =>
        new() { Ok = false, Error = msg };
}
