using System.ComponentModel.DataAnnotations;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

/// <summary>
/// Orquesta el proceso completo:
///   Excel → datos → plantilla Word → PDF
/// </summary>
public class InformeGeneratorService
{
    private readonly ExcelReaderService     _excel;
    private readonly PdfReaderService       _pdfReader;
    private readonly WordTemplateService    _word;
    private readonly PdfConversionService   _converter;
    private readonly IWebHostEnvironment    _env;
    private readonly ILogger<InformeGeneratorService> _logger;

    public InformeGeneratorService(
        ExcelReaderService excel,
        PdfReaderService pdfReader,
        WordTemplateService word,
        PdfConversionService converter,
        IWebHostEnvironment env,
        ILogger<InformeGeneratorService> logger)
    {
        _excel     = excel;
        _pdfReader = pdfReader;
        _word      = word;
        _converter = converter;
        _env       = env;
        _logger    = logger;
    }

    public async Task<GeneracionResult> GenerarAsync(SolicitudInforme solicitud)
    {
        var datos = new DatosInforme
        {
            Empresa     = solicitud.Empresa,
            Mes         = solicitud.Mes,
            Año         = solicitud.Año,
            Responsable = solicitud.Responsable,
            Fecha       = DateTime.Now.ToString("dd/MM/yyyy"),
        };

        var errores = new List<string>();

        // ── 1. Leer todos los archivos Excel ──────────────────────────
        foreach (var excelStream in solicitud.ArchivosExcel)
        {
            var result = await _excel.LeerAsync(excelStream);
            if (!result.Ok)
            {
                errores.Add($"Excel: {result.Error}");
                continue;
            }
            datos.Ventas.AddRange(result.Ventas);
            datos.Gastos.AddRange(result.Gastos);
            datos.TotalVentas += result.TotalVentas;
            datos.TotalGastos += result.TotalGastos;
        }

        // ── 2. Leer todos los archivos PDF ────────────────────────────
        var textosPdf = new List<string>();
        foreach (var pdfStream in solicitud.ArchivosPdf)
        {
            var result = await _pdfReader.LeerAsync(pdfStream);
            if (!result.Ok)
            {
                errores.Add($"PDF: {result.Error}");
                continue;
            }
            textosPdf.Add(result.Resumen);
            datos.ImagenesPdf.AddRange(result.Imagenes);
        }
        datos.ResumenPdf    = string.Join("\n\n---\n\n", textosPdf);
        datos.Observaciones = solicitud.Observaciones;

        // ── 3. Verificar plantilla ────────────────────────────────────
        var rutaPlantilla = solicitud.RutaPlantilla
            ?? Path.Combine(_env.ContentRootPath, "plantillas", "informe_mensual.docx");

        if (!File.Exists(rutaPlantilla))
            return GeneracionResult.Error($"Plantilla no encontrada: {rutaPlantilla}");

        // ── 4. Generar el .docx relleno ───────────────────────────────
        byte[] docxBytes;
        try
        {
            docxBytes = await _word.GenerarAsync(rutaPlantilla, datos);
            _logger.LogInformation("Documento Word generado ({Size} bytes)", docxBytes.Length);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error al generar Word");
            return GeneracionResult.Error("Error al procesar la plantilla Word: " + ex.Message);
        }

        // ── 5. Convertir a PDF ────────────────────────────────────────
        var nombreArchivo = $"Informe_{datos.Mes}_{datos.Año}";
        var conversion = await _converter.ConvertirAsync(docxBytes, nombreArchivo);

        return new GeneracionResult
        {
            Ok         = true,
            Bytes      = conversion.Bytes,
            Extension  = conversion.Extension,
            MimeType   = conversion.MimeType,
            EsPdf      = conversion.EsPdf,
            Advertencias = errores,
            NombreArchivo = nombreArchivo + conversion.Extension,
        };
    }
}

// ─────────────────────────────────────────────────────────────────────
//  Modelos de entrada/salida
// ─────────────────────────────────────────────────────────────────────

public class SolicitudInforme
{
    [Required(ErrorMessage = "Indica la empresa u organización.")]
    public string       Empresa       { get; set; } = "";

    [Required(ErrorMessage = "Selecciona el mes.")]
    public string       Mes           { get; set; } = "";

    [Required(ErrorMessage = "Indica el año.")]
    [RegularExpression(@"^\d{4}$", ErrorMessage = "El año debe tener 4 dígitos.")]
    public string       Año           { get; set; } = "";

    [Required(ErrorMessage = "Indica el responsable.")]
    public string       Responsable   { get; set; } = "";

    public string       Observaciones { get; set; } = "";
    public string?      RutaPlantilla { get; set; }

    public List<Stream> ArchivosExcel { get; set; } = [];
    public List<Stream> ArchivosPdf   { get; set; } = [];
}

public class GeneracionResult
{
    public bool          Ok             { get; set; }
    public byte[]        Bytes          { get; set; } = [];
    public string        Extension      { get; set; } = ".pdf";
    public string        MimeType       { get; set; } = "application/pdf";
    public bool          EsPdf          { get; set; }
    public string        NombreArchivo  { get; set; } = "informe.pdf";
    public List<string>  Advertencias   { get; set; } = [];
    public string?       MensajeError   { get; set; }

    public static GeneracionResult Error(string msg) =>
        new() { Ok = false, MensajeError = msg };
}
