using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

/// <summary>
/// Extrae texto e imágenes de archivos PDF usando PdfPig (100% gratuito, MIT).
/// </summary>
public class PdfReaderService
{
    private readonly ILogger<PdfReaderService> _logger;

    public PdfReaderService(ILogger<PdfReaderService> logger)
        => _logger = logger;

    // ─────────────────────────────────────────────────────────────────
    //  API pública
    // ─────────────────────────────────────────────────────────────────

    public async Task<PdfResult> LeerAsync(Stream stream)
    {
        // PdfPig no tiene API async nativa; lo envolvemos en Task.Run
        var bytes = await LeerBytesAsync(stream);
        return await Task.Run(() => Leer(bytes));
    }

    public PdfResult Leer(byte[] pdfBytes)
    {
        var result = new PdfResult();
        try
        {
            using var pdf = PdfDocument.Open(pdfBytes);
            var textoCompleto = new System.Text.StringBuilder();

            foreach (var page in pdf.GetPages())
            {
                // ── Texto ───────────────────────────────────────────
                var words = page.GetWords();
                var lineaActual = new System.Text.StringBuilder();
                double? lastY = null;

                foreach (var word in words)
                {
                    // Detectar saltos de línea por cambio en Y
                    var y = Math.Round(word.BoundingBox.Bottom, 1);
                    if (lastY.HasValue && Math.Abs(y - lastY.Value) > 2)
                    {
                        textoCompleto.AppendLine(lineaActual.ToString().Trim());
                        lineaActual.Clear();
                    }
                    lineaActual.Append(word.Text).Append(' ');
                    lastY = y;
                }

                if (lineaActual.Length > 0)
                    textoCompleto.AppendLine(lineaActual.ToString().Trim());

                textoCompleto.AppendLine(); // separador entre páginas

                // ── Imágenes ─────────────────────────────────────────
                try
                {
                    foreach (var img in page.GetImages())
                    {
                        if (img.TryGetPng(out var pngBytes))
                            result.Imagenes.Add(pngBytes);
                        else if (img.RawBytes.Count > 0)
                            result.Imagenes.Add([.. img.RawBytes]);
                    }
                }
                catch (Exception exImg)
                {
                    _logger.LogWarning("No se pudieron extraer imágenes de página {P}: {M}",
                        page.Number, exImg.Message);
                }
            }

            result.TextoCompleto = textoCompleto.ToString();
            result.NumeroPaginas = pdf.NumberOfPages;

            // Intentar extraer el resumen: primeras 1000 chars como "resumen"
            result.Resumen = result.TextoCompleto.Length > 800
                ? result.TextoCompleto[..800].Trim() + "…"
                : result.TextoCompleto.Trim();

            _logger.LogInformation("PDF leído: {Pags} páginas, {Imgs} imágenes, {Chars} chars",
                result.NumeroPaginas, result.Imagenes.Count, result.TextoCompleto.Length);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error al leer PDF");
            result.Error = ex.Message;
        }
        return result;
    }

    // ─────────────────────────────────────────────────────────────────
    //  Helpers
    // ─────────────────────────────────────────────────────────────────

    private static async Task<byte[]> LeerBytesAsync(Stream stream)
    {
        using var ms = new MemoryStream();
        await stream.CopyToAsync(ms);
        return ms.ToArray();
    }
}

public class PdfResult
{
    public string       TextoCompleto { get; set; } = "";
    public string       Resumen       { get; set; } = "";
    public int          NumeroPaginas { get; set; }
    public List<byte[]> Imagenes      { get; set; } = [];
    public string?      Error         { get; set; }
    public bool         Ok            => Error is null;
}
