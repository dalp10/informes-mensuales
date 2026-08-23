using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Blip = DocumentFormat.OpenXml.Drawing.Blip;
using Wp = DocumentFormat.OpenXml.Wordprocessing;

namespace InformesMensuales.Services;

/// <summary>Utilidades compartidas para anexos Word desde plantilla + imágenes (Sonar, GIT, etc.).</summary>
internal static class AnexoPlantillaImagenesCore
{
    internal static readonly string[] ExtensionesImagen =
        [".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"];

    internal static List<string> ListarImagenesCarpeta(string carpetaEntregable, string subcarpeta, string carpetaPorDefecto)
    {
        if (string.IsNullOrWhiteSpace(subcarpeta))
            subcarpeta = carpetaPorDefecto;

        var carpeta = Path.Combine(carpetaEntregable, subcarpeta.Trim());
        if (!Directory.Exists(carpeta))
            return [];

        return Directory.GetFiles(carpeta, "*.*", SearchOption.AllDirectories)
            .Where(f => ExtensionesImagen.Contains(Path.GetExtension(f), StringComparer.OrdinalIgnoreCase))
            .OrderBy(f => f, StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    internal static int ReemplazarImagenes(MainDocumentPart mainPart, IReadOnlyList<string> rutas)
    {
        if (rutas.Count == 0)
            return 0;

        var blips = mainPart.Document.Descendants<Blip>()
            .Where(b => b.Embed?.Value is not null)
            .ToList();

        int n = 0;
        for (int i = 0; i < blips.Count && i < rutas.Count; i++)
        {
            var relId = blips[i].Embed!.Value!;
            var part  = (ImagePart)mainPart.GetPartById(relId);
            using var input = File.OpenRead(rutas[i]);
            part.FeedData(input);
            n++;
        }

        return n;
    }

    internal static void ReemplazarNumeroAnexo(Wp.Body body, int numero)
    {
        foreach (var para in body.Descendants<Wp.Paragraph>())
        {
            var texto = ObtenerTextoParrafo(para).Trim();
            if (!Regex.IsMatch(texto, @"^ANEXO(\s+\d+)?$", RegexOptions.IgnoreCase))
                continue;
            EstablecerTextoParrafo(para, $"ANEXO {numero}");
            return;
        }
    }

    /// <summary>
    /// Inserta al inicio del documento una portada propia (título "ANEXO N" gigante + subtítulo,
    /// en su propia página) igual a la que generan las plantillas del sistema, seguida de un salto
    /// de sección para que el contenido original del Word (ya elaborado por el usuario) continúe
    /// desde la página siguiente sin alterarse.
    /// </summary>
    internal static void InsertarPortadaAnexo(Wp.Body body, int numero, string tituloEvidencia)
    {
        var tituloMayus = tituloEvidencia.Trim().ToUpperInvariant();

        static Wp.RunProperties FuenteTitulo() => new(
            new Wp.RunFonts { Ascii = "Arial", HighAnsi = "Arial", ComplexScript = "Arial" },
            new Wp.Bold(), new Wp.BoldComplexScript(),
            new Wp.FontSize { Val = "180" }, new Wp.FontSizeComplexScript { Val = "180" });

        static Wp.RunProperties FuenteSubtitulo() => new(
            new Wp.RunFonts { Ascii = "Arial", HighAnsi = "Arial" },
            new Wp.Bold(),
            new Wp.FontSize { Val = "24" }, new Wp.FontSizeComplexScript { Val = "24" });

        static Wp.Paragraph ParrafoCentrado(Wp.RunProperties rPr, string? texto = null)
        {
            var ppr = new Wp.ParagraphProperties(
                new Wp.SpacingBetweenLines { After = "200", Line = "240", LineRule = Wp.LineSpacingRuleValues.Auto },
                new Wp.Justification { Val = Wp.JustificationValues.Center },
                (Wp.RunProperties)rPr.CloneNode(true));
            var para = new Wp.Paragraph(ppr);
            if (texto is not null)
                para.Append(new Wp.Run((Wp.RunProperties)rPr.CloneNode(true), new Wp.Text(texto)));
            return para;
        }

        var portada = new List<OpenXmlElement>
        {
            ParrafoCentrado(FuenteTitulo()),
            ParrafoCentrado(FuenteTitulo()),
            ParrafoCentrado(FuenteTitulo(), $"ANEXO {numero}"),
            ParrafoCentrado(FuenteSubtitulo(), tituloMayus),
            ParrafoCentrado(FuenteSubtitulo()),
            ParrafoCentrado(FuenteSubtitulo()),
        };

        var sectPrFinal = body.Elements<Wp.SectionProperties>().FirstOrDefault();
        var sectPrPortada = sectPrFinal is not null
            ? (Wp.SectionProperties)sectPrFinal.CloneNode(true)
            : new Wp.SectionProperties(
                new Wp.PageSize { Width = 11906, Height = 16838 },
                new Wp.PageMargin { Top = 1440, Right = 1440, Bottom = 1440, Left = 1440, Header = 708, Footer = 708, Gutter = 0 });

        portada.Add(new Wp.Paragraph(new Wp.ParagraphProperties(sectPrPortada)));

        for (int i = portada.Count - 1; i >= 0; i--)
            body.InsertAt(portada[i], 0);
    }

    internal static void ReemplazarTituloEvidencia(
        Wp.Body body, string tituloMayus, Func<string, bool> coincideTitulo)
    {
        var reemplazoAnexo = false;
        foreach (var para in body.Descendants<Wp.Paragraph>())
        {
            var texto = ObtenerTextoParrafo(para).Trim();
            if (!reemplazoAnexo && Regex.IsMatch(texto, @"^ANEXO\s+\d+$", RegexOptions.IgnoreCase))
            {
                reemplazoAnexo = true;
                continue;
            }

            if (!reemplazoAnexo || texto.Length < 40)
                continue;

            if (coincideTitulo(texto))
            {
                EstablecerTextoParrafo(para, tituloMayus);
                return;
            }
        }
    }

    internal static void ReemplazarCampoEtiqueta(Wp.Body body, string etiqueta, string valor)
    {
        foreach (var para in body.Descendants<Wp.Paragraph>())
        {
            if (!ContieneEtiqueta(ObtenerTextoParrafo(para), etiqueta))
                continue;
            ReemplazarValorCampoEnParrafo(para, etiqueta, valor);
            return;
        }
    }

    internal static void ReemplazarFechaEmision(Wp.Body body, string fechaTexto)
    {
        var fecha = fechaTexto.Trim();

        foreach (var para in body.Descendants<Wp.Paragraph>())
        {
            var norm = RemoverTildes(ObtenerTextoParrafo(para));
            if (!norm.Contains("FECHA", StringComparison.OrdinalIgnoreCase) ||
                !norm.Contains("EMIS", StringComparison.OrdinalIgnoreCase))
                continue;

            var textos = para.Descendants<Wp.Text>().ToList();
            foreach (var t in textos)
            {
                var tx = t.Text ?? "";
                if (!Regex.IsMatch(tx, @"\d{1,2}\s+de\s+\w+\s+de\s+\d{4}", RegexOptions.IgnoreCase))
                    continue;
                t.Text = tx.StartsWith(' ') ? " " + fecha : fecha;
                return;
            }

            for (int i = 0; i < textos.Count; i++)
            {
                if (!RemoverTildes(textos[i].Text ?? "").Contains("EMISION", StringComparison.OrdinalIgnoreCase))
                    continue;
                if (i + 1 < textos.Count)
                    textos[i + 1].Text = " " + fecha;
                else
                    EstablecerTextoParrafo(para, $"FECHA DE EMISION: {fecha}");
                return;
            }
        }
    }

    internal static void ReemplazarHyperlinkGit(Wp.Body body, string url)
    {
        url = url.Trim();
        foreach (var hlink in body.Descendants<Wp.Hyperlink>())
        {
            foreach (var t in hlink.Descendants<Wp.Text>())
            {
                if (string.IsNullOrWhiteSpace(t.Text))
                    continue;
                if (t.Text.Contains("git.", StringComparison.OrdinalIgnoreCase) ||
                    t.Text.StartsWith("http", StringComparison.OrdinalIgnoreCase))
                {
                    t.Text = url;
                    return;
                }
            }
        }

        foreach (var para in body.Descendants<Wp.Paragraph>())
        {
            if (!RemoverTildes(ObtenerTextoParrafo(para)).Contains("RUTA DEL GIT", StringComparison.OrdinalIgnoreCase))
                continue;

            var siguiente = para.NextSibling<Wp.Paragraph>();
            if (siguiente is null) return;

            foreach (var t in siguiente.Descendants<Wp.Text>())
            {
                if (!string.IsNullOrWhiteSpace(t.Text))
                {
                    t.Text = url;
                    return;
                }
            }
        }
    }

    internal static void ReemplazarEnTodosLosTextos(Wp.Body body, string buscar, string reemplazo)
    {
        if (string.IsNullOrEmpty(buscar)) return;
        foreach (var t in body.Descendants<Wp.Text>())
        {
            if (string.IsNullOrEmpty(t.Text) || !t.Text.Contains(buscar, StringComparison.Ordinal))
                continue;
            t.Text = t.Text.Replace(buscar, reemplazo);
        }
    }

    private static bool ContieneEtiqueta(string texto, string etiqueta)
        => TryFindEtiqueta(texto, etiqueta, out _, out _);

    private static bool TryFindEtiqueta(string texto, string etiqueta, out int inicio, out int longitud)
    {
        inicio = texto.IndexOf(etiqueta, StringComparison.OrdinalIgnoreCase);
        if (inicio >= 0)
        {
            longitud = etiqueta.Length;
            return true;
        }

        var sinTilde = RemoverTildes(etiqueta);
        var textoNorm = RemoverTildes(texto);
        inicio = textoNorm.IndexOf(sinTilde, StringComparison.OrdinalIgnoreCase);
        if (inicio >= 0)
        {
            longitud = sinTilde.Length;
            return true;
        }

        longitud = 0;
        return false;
    }

    private static void ReemplazarValorCampoEnParrafo(Wp.Paragraph para, string etiqueta, string valor)
    {
        var textos = para.Descendants<Wp.Text>().ToList();
        var completo = string.Concat(textos.Select(t => t.Text));
        if (!TryFindEtiqueta(completo, etiqueta, out var inicioEtiqueta, out var lenEtiqueta))
            return;

        var finEtiqueta = inicioEtiqueta + lenEtiqueta;
        var pos = 0;
        Wp.Text? nodoValor = null;

        foreach (var t in textos)
        {
            var fragmento = t.Text ?? "";
            var inicio = pos;
            var fin = pos + fragmento.Length;

            if (inicio >= finEtiqueta && fragmento.Trim().Length > 0)
                nodoValor = t;

            if (inicio < finEtiqueta && fin > finEtiqueta)
                t.Text = fragmento[..(finEtiqueta - inicio)];

            pos = fin;
        }

        if (nodoValor is not null)
        {
            nodoValor.Text = $" {valor.Trim()}";
            pos = 0;
            foreach (var t in textos)
            {
                var fragmento = t.Text ?? "";
                var fin = pos + fragmento.Length;
                if (pos >= finEtiqueta && t != nodoValor && fragmento.Trim().Length > 0)
                    t.Text = "";
                pos = fin;
            }
            return;
        }

        EstablecerTextoParrafo(para, $"{etiqueta} {valor.Trim()}");
    }

    internal static string RemoverTildes(string s)
    {
        var norm = s.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(norm.Length);
        foreach (var c in norm)
        {
            if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark)
                sb.Append(c);
        }
        return sb.ToString().Normalize(NormalizationForm.FormC);
    }

    internal static string ObtenerTextoParrafo(Wp.Paragraph para)
        => string.Concat(para.Descendants<Wp.Text>().Select(t => t.Text));

    internal static void EstablecerTextoParrafo(Wp.Paragraph para, string texto)
    {
        var run = para.Descendants<Wp.Run>().FirstOrDefault();
        var props = run?.RunProperties?.CloneNode(true) as Wp.RunProperties;

        para.RemoveAllChildren<Wp.Run>();
        var nuevoRun = new Wp.Run();
        if (props is not null) nuevoRun.AppendChild(props);
        nuevoRun.AppendChild(new Wp.Text(texto) { Space = SpaceProcessingModeValues.Preserve });
        para.AppendChild(nuevoRun);
    }
}

public class AnexoPlantillaResult
{
    public byte[] Bytes { get; private set; } = [];
    public int ImagenesInsertadas { get; private set; }
    public int ImagenesEncontradas { get; private set; }
    public string? Error { get; private set; }
    public bool Ok => Error is null;

    public static AnexoPlantillaResult Exito(byte[] bytes, int insertadas, int encontradas) =>
        new() { Bytes = bytes, ImagenesInsertadas = insertadas, ImagenesEncontradas = encontradas };

    public static AnexoPlantillaResult Fallo(string msg) =>
        new() { Error = msg };
}
