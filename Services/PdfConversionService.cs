namespace InformesMensuales.Services;

/// <summary>
/// Convierte un .docx a PDF usando LibreOffice (gratis) o Word Interop (si Office instalado).
/// Si ninguno está disponible, devuelve null y la UI ofrece descargar el .docx.
/// </summary>
public class PdfConversionService
{
    private readonly ILogger<PdfConversionService> _logger;
    private readonly IConfiguration _config;

    public PdfConversionService(ILogger<PdfConversionService> logger, IConfiguration config)
    {
        _logger = logger;
        _config = config;
    }

    public static CapacidadPdfResult ObtenerCapacidad()
    {
        var libre = EncontrarLibreOffice();
        if (libre is not null)
            return new CapacidadPdfResult(true, "LibreOffice", libre);

        if (OperatingSystem.IsWindows() && WordInteropDisponible())
            return new CapacidadPdfResult(true, "Microsoft Word", "Word.Interop");

        return new CapacidadPdfResult(false, "No detectado", null);
    }

    // ─────────────────────────────────────────────────────────────────
    //  API pública
    // ─────────────────────────────────────────────────────────────────

    public async Task<ConversionResult> ConvertirAsync(byte[] docxBytes, string nombreArchivo)
    {
        // Guardar .docx temporal
        var tempDir  = Path.Combine(Path.GetTempPath(), "informes_temp_" + Guid.NewGuid());
        Directory.CreateDirectory(tempDir);
        var docxPath = Path.Combine(tempDir, nombreArchivo + ".docx");
        await File.WriteAllBytesAsync(docxPath, docxBytes);

        try
        {
            // Intentar LibreOffice primero
            var libreResult = await ConvertirConLibreOffice(docxPath, tempDir);
            if (libreResult is not null) return ConversionResult.Exito(libreResult, ".pdf");

            // Intentar Word Interop (solo si Office instalado en Windows)
            if (OperatingSystem.IsWindows())
            {
                var wordResult = ConvertirConWordInterop(docxPath, tempDir);
                if (wordResult is not null) return ConversionResult.Exito(wordResult, ".pdf");
            }

            // Fallback: devolver el .docx
            _logger.LogWarning("No se encontró LibreOffice ni Word. Se devuelve el .docx.");
            var docxBytes2 = await File.ReadAllBytesAsync(docxPath);
            return ConversionResult.Docx(docxBytes2);
        }
        finally
        {
            // Limpiar archivos temporales
            try { Directory.Delete(tempDir, true); } catch { /* ignorar */ }
        }
    }

    // ─────────────────────────────────────────────────────────────────
    //  LibreOffice (gratis, recomendado)
    // ─────────────────────────────────────────────────────────────────

    private async Task<byte[]?> ConvertirConLibreOffice(string docxPath, string outDir)
    {
        var soffice = EncontrarLibreOffice();
        if (soffice is null)
        {
            _logger.LogDebug("LibreOffice no encontrado en el sistema");
            return null;
        }

        try
        {
            var psi = new System.Diagnostics.ProcessStartInfo
            {
                FileName  = soffice,
                Arguments = $"--headless --convert-to pdf --outdir \"{outDir}\" \"{docxPath}\"",
                RedirectStandardOutput = true,
                RedirectStandardError  = true,
                UseShellExecute = false,
                CreateNoWindow  = true,
            };

            using var proc = System.Diagnostics.Process.Start(psi)!;
            await proc.WaitForExitAsync();

            var pdfPath = Path.ChangeExtension(docxPath, ".pdf");
            if (File.Exists(pdfPath))
            {
                _logger.LogInformation("PDF generado con LibreOffice: {Path}", pdfPath);
                return await File.ReadAllBytesAsync(pdfPath);
            }

            var stderr = await proc.StandardError.ReadToEndAsync();
            _logger.LogWarning("LibreOffice no generó PDF. Stderr: {E}", stderr);
            return null;
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Error al ejecutar LibreOffice");
            return null;
        }
    }

    private static bool WordInteropDisponible()
    {
        try
        {
            return Type.GetTypeFromProgID("Word.Application") is not null;
        }
        catch
        {
            return false;
        }
    }

    private static string? EncontrarLibreOffice()
    {
        // Rutas típicas en Windows
        string[] candidatos = [
            @"C:\Program Files\LibreOffice\program\soffice.exe",
            @"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
            "soffice",       // si está en PATH (Linux/Mac)
            "libreoffice",
        ];

        foreach (var c in candidatos)
        {
            try
            {
                if (File.Exists(c)) return c;
                // Intentar si está en PATH
                if (!c.Contains('\\') && !c.Contains('/'))
                {
                    var which = System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = "where",
                        Arguments = c,
                        RedirectStandardOutput = true,
                        UseShellExecute = false,
                        CreateNoWindow = true,
                    });
                    which?.WaitForExit(1000);
                    if (which?.ExitCode == 0) return c;
                }
            }
            catch { /* ignorar */ }
        }
        return null;
    }

    // ─────────────────────────────────────────────────────────────────
    //  Word Interop (requiere Microsoft Office instalado)
    // ─────────────────────────────────────────────────────────────────

    [System.Runtime.Versioning.SupportedOSPlatform("windows")]
    private byte[]? ConvertirConWordInterop(string docxPath, string outDir)
    {
        // Usar reflection para no requerir referencia a COM en compile time
        try
        {
            var wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType is null) return null;

            dynamic? word = Activator.CreateInstance(wordType);
            if (word is null) return null;

            try
            {
                word.Visible = false;
                var doc = word.Documents.Open(docxPath, ReadOnly: true);
                var pdfPath = Path.ChangeExtension(docxPath, ".pdf");
                // wdFormatPDF = 17
                doc.SaveAs2(pdfPath, FileFormat: 17);
                doc.Close(false);

                if (File.Exists(pdfPath))
                {
                    _logger.LogInformation("PDF generado con Word Interop");
                    return File.ReadAllBytes(pdfPath);
                }
            }
            finally
            {
                word.Quit(false);
                System.Runtime.InteropServices.Marshal.ReleaseComObject(word);
            }
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Word Interop no disponible");
        }
        return null;
    }
}

public record CapacidadPdfResult(bool PuedePdf, string Descripcion, string? Detalle);

public class ConversionResult
{
    public byte[]  Bytes      { get; private set; } = [];
    public string  Extension  { get; private set; } = ".pdf";
    public bool    EsPdf      { get; private set; }
    public string  MimeType   => EsPdf ? "application/pdf" : "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

    public static ConversionResult Exito(byte[] bytes, string ext) =>
        new() { Bytes = bytes, Extension = ext, EsPdf = true };

    public static ConversionResult Docx(byte[] bytes) =>
        new() { Bytes = bytes, Extension = ".docx", EsPdf = false };
}
