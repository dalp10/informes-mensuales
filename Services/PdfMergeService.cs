using PdfSharpCore.Pdf;
using PdfSharpCore.Pdf.IO;

namespace InformesMensuales.Services;

/// <summary>Combina varios PDF en uno solo (anexo Word + evidencias PDF).</summary>
public class PdfMergeService
{
    private readonly ILogger<PdfMergeService> _logger;

    public PdfMergeService(ILogger<PdfMergeService> logger)
        => _logger = logger;

    public byte[]? Combinar(IEnumerable<byte[]> pdfs)
    {
        var lista = pdfs.Where(p => p.Length > 0).ToList();
        if (lista.Count == 0) return null;
        if (lista.Count == 1) return lista[0];
        return CombinarBytes(lista);
    }

    public byte[]? CombinarDesdeRutas(IEnumerable<string> rutas)
    {
        var bytes = new List<byte[]>();
        foreach (var ruta in rutas)
        {
            try
            {
                var data = File.ReadAllBytes(ruta);
                if (data.Length > 0)
                    bytes.Add(data);
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "No se pudo leer PDF: {R}", ruta);
            }
        }

        return Combinar(bytes);
    }

    private byte[]? CombinarBytes(List<byte[]> lista)
    {
        try
        {
            using var output = new PdfDocument();
            foreach (var pdfBytes in lista)
            {
                using var ms = new MemoryStream(pdfBytes);
                using var input = PdfReader.Open(ms, PdfDocumentOpenMode.Import);
                for (int i = 0; i < input.PageCount; i++)
                    output.AddPage(input.Pages[i]);
            }

            using var outMs = new MemoryStream();
            output.Save(outMs, false);
            return outMs.ToArray();
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "No se pudo combinar PDFs");
            return lista.Count > 0 ? lista[0] : null;
        }
    }
}
