using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

/// <summary>
/// Procesa las dos plantillas Word reales de MINEDU y reemplaza
/// los campos variables de cada entregable mensual.
///
/// Estrategia:
///   - El .docx se abre como ZIP en memoria
///   - word/document.xml → LINQ to XML para reemplazar párrafos
///   - word/_rels/document.xml.rels → string replace para actualizar URLs de hipervínculos
///   - Se reconstruye el ZIP con los cambios aplicados
/// </summary>
public class MineduDocumentService
{
    private static readonly string[] _meses =
        ["", "enero", "febrero", "marzo", "abril", "mayo", "junio",
         "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];

    private static string NombreMes(int mes) => _meses[Math.Clamp(mes, 1, 12)];

    // Namespaces Word Open XML
    private static readonly XNamespace W  = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace R  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace W14= "http://schemas.microsoft.com/office/word/2010/wordml";

    private readonly IWebHostEnvironment _env;
    private readonly PdfConversionService _pdf;
    private readonly ILogger<MineduDocumentService> _logger;

    public MineduDocumentService(
        IWebHostEnvironment env,
        PdfConversionService pdf,
        ILogger<MineduDocumentService> logger)
    {
        _env    = env;
        _pdf    = pdf;
        _logger = logger;
    }

    // ─────────────────────────────────────────────────────────────────────
    //  API pública
    // ─────────────────────────────────────────────────────────────────────

    public async Task<byte[]> GenerarCartaElevacionAsync(MineduDatos datos)
    {
        var template = PlantillaPath("01_carta_elevacion.docx");
        var docxBytes = await File.ReadAllBytesAsync(template);
        return await Task.Run(() => ProcesarDoc1(docxBytes, datos));
    }

    public async Task<byte[]> GenerarEntregableAsync(MineduDatos datos)
    {
        var template = PlantillaPath("08_entregable_producto.docx");
        var docxBytes = await File.ReadAllBytesAsync(template);
        return await Task.Run(() => ProcesarDoc2(docxBytes, datos));
    }

    public async Task<ConversionResult> GenerarCartaElevacionPdfAsync(MineduDatos datos)
    {
        var docx = await GenerarCartaElevacionAsync(datos);
        return await _pdf.ConvertirAsync(docx, $"CartaElevacion_{datos.NumeroInforme}_{datos.Anio}");
    }

    public async Task<ConversionResult> GenerarEntregablePdfAsync(MineduDatos datos)
    {
        var docx = await GenerarEntregableAsync(datos);
        return await _pdf.ConvertirAsync(docx, $"Entregable_{datos.OrdinalTitle}_{datos.Anio}");
    }

    /// <summary>
    /// Guarda el PDF generado en <see cref="MineduDatos.CarpetaEntregable"/> con el nombre esperado por el unificador.
    /// </summary>
    public string? GuardarPdfEnCarpetaEntregable(MineduDatos datos, string nombreArchivo, ConversionResult conversion)
    {
        if (string.IsNullOrWhiteSpace(datos.CarpetaEntregable))
            return null;

        if (!conversion.EsPdf || conversion.Bytes.Length == 0)
            return null;

        var carpeta = datos.CarpetaEntregable.Trim();
        Directory.CreateDirectory(carpeta);

        var ruta = Path.Combine(carpeta, nombreArchivo);
        File.WriteAllBytes(ruta, conversion.Bytes);
        _logger.LogInformation("PDF guardado en carpeta del entregable: {Ruta}", ruta);
        return ruta;
    }

    /// <summary>
    /// Guarda el .docx generado (antes de convertir a PDF) en <see cref="MineduDatos.CarpetaEntregable"/>.
    /// </summary>
    public string? GuardarDocxEnCarpetaEntregable(MineduDatos datos, string nombreArchivo, byte[] docxBytes)
    {
        if (string.IsNullOrWhiteSpace(datos.CarpetaEntregable) || docxBytes.Length == 0)
            return null;

        var carpeta = datos.CarpetaEntregable.Trim();
        Directory.CreateDirectory(carpeta);

        var ruta = Path.Combine(carpeta, nombreArchivo);
        try
        {
            File.WriteAllBytes(ruta, docxBytes);
            _logger.LogInformation("Word guardado en carpeta del entregable: {Ruta}", ruta);
            return ruta;
        }
        catch (IOException ex)
        {
            _logger.LogWarning(ex, "No se pudo guardar el .docx (¿archivo abierto?): {Ruta}", ruta);
            return null;
        }
    }

    // ─────────────────────────────────────────────────────────────────────
    //  DOC 1: Carta de Elevación del Producto
    // ─────────────────────────────────────────────────────────────────────

    private byte[] ProcesarDoc1(byte[] docxBytes, MineduDatos d)
    {
        return ProcesarDocumento(docxBytes,
            aplicarCambiosDocumento: (xmlDoc, rels) =>
            {
                // 1. Título: "INFORME DE SERVICIO N.º 001-2026/DALP"
                ReemplazarPorPatron(xmlDoc,
                    patron: @"INFORME DE SERVICIO N\.º \d{3}-\d{4}/DALP",
                    nuevoTexto: $"INFORME DE SERVICIO N.º {d.CodigoInforme}/DALP");

                // 2. ASUNTO — nombre corto del servicio
                ReemplazarSegmentoEnParrafo(xmlDoc,
                    patronSegmento: @"SERVICIO DE DESARROLLO DE SOFTWARE",
                    nuevoSegmento: d.NombreServicioCorto.ToUpperInvariant());

                // 3. Orden de Servicio en el asunto
                ReemplazarPorPatron(xmlDoc,
                    patron: @"según Orden de Servicio \d+-\d{4}\.",
                    nuevoTexto: $"según Orden de Servicio {d.NumeroOS}-{d.Anio}.");

                // 4. FECHA de emisión
                ReemplazarSegmentoEnParrafo(xmlDoc,
                    patronSegmento: @"\d+ de \w+ de \d{4}",
                    nuevoSegmento: $"{d.FechaEmision.Day} de {NombreMes(d.FechaEmision.Month)} de {d.FechaEmision.Year}");

                // 5. Primer ítem de la lista (n=36) → "Primer/Segundo/... informe detallado."
                ReemplazarPorPatron(xmlDoc,
                    patron: @"^(Prim(?:er)?|Segundo|Tercer|Cuarto|Quinto|Sexto).*",
                    nuevoTexto: $"{d.OrdinalTitle} informe detallado.");

                // 6. Descripción del servicio en "Es grato..."
                ReemplazarSegmentoEnParrafo(xmlDoc,
                    patronSegmento: @"Servicio de desarrollo Full Stack.*?uso del Ministerio de Educación",
                    nuevoSegmento: d.DescripcionServicio);

                // 7. Evidencias (n=38): bullets DESPUÉS de "informe detallado."
                //    Usa Evidencias; omite el 1.° ítem que ya aparece como título en el paso 5.
                var textosBullets = d.Evidencias.Select(e => e.Texto).ToList();
                if (textosBullets.Count > 0)
                    ReemplazarListaBullets(xmlDoc,
                        patronAncla:  @"informe detallado",
                        nuevosItems:  textosBullets,
                        saltarBlancos: 0);

                // 8. Actividades (n=40): bullets después de "comprende las siguientes actividades:"
                //    Hay un párrafo en blanco entre el ancla y el primer bullet → saltarBlancos=2
                if (d.ActividadesBullets.Count > 0)
                    ReemplazarListaBullets(xmlDoc,
                        patronAncla:  @"siguientes actividades",
                        nuevosItems:  d.ActividadesBullets,
                        saltarBlancos: 2);

                _logger.LogInformation("Doc1 procesado: informe {N}, entregable {E}", d.CodigoInforme, d.OrdinalTitle);
            },
            aplicarCambiosHeader: (xhdr) =>
            {
                ReemplazarSegmentoEnParrafo(xhdr,
                    patronSegmento: @"Año \w.*",
                    nuevoSegmento: d.SloganAnio);
            });
    }

    // ─────────────────────────────────────────────────────────────────────
    //  DOC 2: Entregable del Producto
    // ─────────────────────────────────────────────────────────────────────

    private byte[] ProcesarDoc2(byte[] docxBytes, MineduDatos d)
    {
        return ProcesarDocumento(docxBytes,
            aplicarCambiosDocumento: (xmlDoc, rels) =>
        {
            var textosBullets = d.Evidencias.Select(e => e.Texto).ToList();

            // 1. Título del servicio en cabecera (MAYÚSCULAS)
            ReemplazarPorPatron(xmlDoc,
                patron: @"^SERVICIO DE DESARROLLO FULL STACK.*",
                nuevoTexto: d.DescripcionServicio.ToUpperInvariant());

            // 2. "ORDEN DE SERVICIO N.º 0003492"
            ReemplazarPorPatron(xmlDoc,
                patron: @"ORDEN DE SERVICIO N\.º \d+",
                nuevoTexto: $"ORDEN DE SERVICIO N.º {d.NumeroOS}");

            // 3. Fecha de notificación OS (preserva bold de "orden de servicio")
            ReemplazarSegmentoEnParrafo(xmlDoc,
                patronSegmento: @"\d+ de \w+ del \d{4}(?= se me notificó)",
                nuevoSegmento: d.FechaNotificacionStr);

            // 4. "único/primer/... entregable" en texto corriente
            //    (?!:) evita tocar "Primer Entregable:" (etiqueta de antecedentes)
            ReemplazarParcialPorPatron(xmlDoc,
                patronBusqueda: @"\b(único|unico|primer|segundo|tercer|cuarto|quinto|sexto) entregable(?!:)\b",
                nuevoTexto: $"{d.OrdinalLower} entregable");

            // 5. "primer/... informe" en conclusión
            ReemplazarParcialPorPatron(xmlDoc,
                patronBusqueda: @"\b(primer|segundo|tercer|cuarto|quinto|sexto) informe\b",
                nuevoTexto: $"{d.OrdinalLower} informe");

            // 6. "Primer/Segundo/... Entregable:" en antecedentes (dinámico según N.º entregable)
            ReemplazarParcialPorPatron(xmlDoc,
                patronBusqueda: @"(Único|Unico|Primer|Segundo|Tercer|Cuarto|Quinto|Sexto|Séptimo|Septimo|Octavo) Entregable:\s*",
                nuevoTexto: $"{d.OrdinalTitle} Entregable: ");

            // 7. Titular de portada "PRIMER/ÚNICO ENTREGABLE" (debe ir después del paso 4
            //    para que no quede en minúsculas por el reemplazo de texto corriente)
            ReemplazarParrafoExacto(xmlDoc,
                textoCompleto: @"(ÚNICO|UNICO|PRIMER|SEGUNDO|TERCER|CUARTO|QUINTO|SEXTO) ENTREGABLE",
                nuevoTexto: $"{d.OrdinalUpper} ENTREGABLE",
                usarRegex: true);

            // 8. Evidencias — antecedentes (n=29):
            //    Ancla = "X Entregable:" (para 26, directo antes de los bullets)
            if (textosBullets.Count > 0)
                ReemplazarListaBullets(xmlDoc,
                    patronAncla:  @"Entregable:",
                    nuevosItems:  textosBullets,
                    saltarBlancos: 0);

            // 9. Evidencias — análisis (n=19): A, B, C… con hipervínculos de Anexo
            ReemplazarListaConAnexos(xmlDoc, rels,
                patronAncla: @"desarrollaron las actividades",
                items:        d.Evidencias);

            // 10. Evidencias — conclusión (n=17):
            //     Ancla = párrafo que contiene "cumplimiento del"
            if (textosBullets.Count > 0)
                ReemplazarListaBullets(xmlDoc,
                    patronAncla:  @"cumplimiento del",
                    nuevosItems:  textosBullets,
                    saltarBlancos: 0);

            // 11. Nombres de repositorios GIT
            var reposActuales = new[] { "DATABASE-LEGACY", "MSA-BARRERA-EDUCATIVA", "MFE-BARRERA-EDUCATIVA" };
            for (int i = 0; i < d.Repositorios.Count && i < reposActuales.Length; i++)
                if (!string.IsNullOrWhiteSpace(d.Repositorios[i].Nombre))
                    ReemplazarParrafoExacto(xmlDoc, reposActuales[i], d.Repositorios[i].Nombre);

            // 12. URLs hipervínculos GIT
            var gitActuales = new[]
            {
                @"git\.minedu\.gob\.pe/si0098-siagie/database/legacy",
                @"git\.minedu\.gob\.pe/si0098-siagie/backend/msa-barrera",
                @"git\.minedu\.gob\.pe/si0098-siagie/frontend/mfe-barrera",
            };
            for (int i = 0; i < d.Repositorios.Count && i < gitActuales.Length; i++)
                if (!string.IsNullOrWhiteSpace(d.Repositorios[i].Url))
                    ReemplazarHipervinculos(xmlDoc, rels, gitActuales[i], d.Repositorios[i].Url);

            // 13. SharePoint
            if (!string.IsNullOrWhiteSpace(d.SharePointUrl))
                ReemplazarHipervinculos(xmlDoc, rels,
                    patronBusqueda: @"sharepoint\.com/sites/GESTIONPROYECTOS",
                    nuevoUrl: d.SharePointUrl);

            // 14. Fecha de firma
            ReemplazarSegmentoEnParrafo(xmlDoc,
                patronSegmento: @"\d+ de \w+ del \d{4}(?=\.)",
                nuevoSegmento: $"{d.FechaEmision.Day} de {NombreMes(d.FechaEmision.Month)} del {d.FechaEmision.Year}");

            _logger.LogInformation("Doc2 procesado: {E} entregable", d.OrdinalTitle);
        },
            aplicarCambiosHeader: (xhdr) =>
            {
                ReemplazarSegmentoEnParrafo(xhdr,
                    patronSegmento: @"Año \w.*",
                    nuevoSegmento: d.SloganAnio);
            });
    }

    // ─────────────────────────────────────────────────────────────────────
    //  Motor principal: ZIP + LINQ to XML
    // ─────────────────────────────────────────────────────────────────────

    private byte[] ProcesarDocumento(byte[] docxBytes,
        Action<XDocument, StringBuilder> aplicarCambiosDocumento,
        Action<XDocument>? aplicarCambiosHeader = null)
    {
        // ── Paso 1: leer TODOS los archivos del ZIP en memoria ──────────
        var entradas = new Dictionary<string, byte[]>();
        using (var inputMs  = new MemoryStream(docxBytes))
        using (var inputZip = new ZipArchive(inputMs, ZipArchiveMode.Read))
        {
            foreach (var entry in inputZip.Entries)
            {
                using var stream = entry.Open();
                using var ms = new MemoryStream();
                stream.CopyTo(ms);
                entradas[entry.FullName] = ms.ToArray();
            }
        }

        // ── Paso 2: procesar document.xml + rels (ambos ya en memoria) ──
        var docXml  = Encoding.UTF8.GetString(entradas["word/document.xml"]);
        var relsXml = entradas.TryGetValue("word/_rels/document.xml.rels", out var relsBytes)
            ? Encoding.UTF8.GetString(relsBytes) : "";

        var xdoc = XDocument.Parse(docXml);
        var relsBuilder = new StringBuilder(relsXml);

        aplicarCambiosDocumento(xdoc, relsBuilder);   // ← aquí se hacen todos los reemplazos

        // ⚠️ CRÍTICO: SaveOptions.DisableFormatting evita que XDocument agregue
        // saltos de línea / indentación entre los elementos Word. Si se formatea
        // el XML, Word lo interpreta como espacios en blanco adicionales y el
        // interlineado, tabulaciones y márgenes quedan desconfigurados.
        using var docMs = new MemoryStream();
        xdoc.Save(docMs, SaveOptions.DisableFormatting);
        entradas["word/document.xml"] = docMs.ToArray();
        if (relsBytes is not null)
            entradas["word/_rels/document.xml.rels"] = Encoding.UTF8.GetBytes(relsBuilder.ToString());

        // ── Paso 2b: procesar encabezados (word/header*.xml) ────────────
        if (aplicarCambiosHeader is not null)
        {
            foreach (var headerKey in entradas.Keys
                .Where(k => Regex.IsMatch(k, @"^word/header\d*\.xml$"))
                .ToList())
            {
                var headerXml = Encoding.UTF8.GetString(entradas[headerKey]);
                var xhdr = XDocument.Parse(headerXml);
                aplicarCambiosHeader(xhdr);
                using var hdrMs = new MemoryStream();
                xhdr.Save(hdrMs, SaveOptions.DisableFormatting);
                entradas[headerKey] = hdrMs.ToArray();
                _logger.LogDebug("Header procesado: {K}", headerKey);
            }
        }

        // ── Paso 3: reensamblar el ZIP ───────────────────────────────────
        using var outputMs  = new MemoryStream();
        using (var outputZip = new ZipArchive(outputMs, ZipArchiveMode.Create))
        {
            // Mantener el orden original de entradas
            using var tmpMs  = new MemoryStream(docxBytes);
            using var tmpZip = new ZipArchive(tmpMs, ZipArchiveMode.Read);

            foreach (var srcEntry in tmpZip.Entries)
            {
                var outEntry = outputZip.CreateEntry(srcEntry.FullName, CompressionLevel.Optimal);
                using var outStream = outEntry.Open();
                outStream.Write(entradas[srcEntry.FullName]);
            }
        }

        return outputMs.ToArray();
    }

    // ─────────────────────────────────────────────────────────────────────
    //  Métodos de reemplazo en párrafos
    // ─────────────────────────────────────────────────────────────────────

    /// <summary>
    /// Reemplaza párrafos cuyo texto COMPLETO (todos los runs concatenados) coincide con el patrón.
    /// Normaliza todos los runs en uno solo con las propiedades del primer run.
    /// </summary>
    private void ReemplazarParrafoExacto(XDocument xdoc, string textoCompleto,
        string nuevoTexto, bool usarRegex = false)
    {
        foreach (var para in xdoc.Descendants(W + "p").ToList())
        {
            var texto = GetParrafoTexto(para);
            bool coincide = usarRegex
                ? Regex.IsMatch(texto, $"^{textoCompleto}$", RegexOptions.IgnoreCase)
                : texto.Equals(textoCompleto, StringComparison.OrdinalIgnoreCase);

            if (coincide)
            {
                NormalizarParrafo(para, nuevoTexto);
                _logger.LogDebug("Párrafo reemplazado: '{V}' → '{N}'", texto[..Math.Min(40, texto.Length)], nuevoTexto[..Math.Min(40, nuevoTexto.Length)]);
            }
        }
    }

    /// <summary>
    /// Reemplaza párrafos cuyo texto concatenado coincide con el patrón regex (sin anclar a inicio/fin).
    /// Útil cuando el patrón es solo parte del texto del párrafo que sin embargo es todo el párrafo.
    /// </summary>
    private void ReemplazarPorPatron(XDocument xdoc, string patron, string nuevoTexto)
    {
        foreach (var para in xdoc.Descendants(W + "p").ToList())
        {
            var texto = GetParrafoTexto(para);
            var m = Regex.Match(texto, patron, RegexOptions.IgnoreCase);
            if (m.Success)
            {
                var textoFinal = Regex.Replace(texto, patron, nuevoTexto, RegexOptions.IgnoreCase);
                NormalizarParrafo(para, textoFinal);
            }
        }
    }

    /// <summary>
    /// Reemplaza SOLO UNA PARTE del texto de un párrafo.
    /// Si el párrafo contiene el patrón, reemplaza esa parte y normaliza los runs.
    /// </summary>
    private void ReemplazarParcialPorPatron(XDocument xdoc, string patronBusqueda, string nuevoTexto)
    {
        foreach (var para in xdoc.Descendants(W + "p").ToList())
        {
            var texto = GetParrafoTexto(para);
            if (!Regex.IsMatch(texto, patronBusqueda, RegexOptions.IgnoreCase)) continue;

            var textoFinal = Regex.Replace(texto, patronBusqueda, nuevoTexto, RegexOptions.IgnoreCase);
            NormalizarParrafo(para, textoFinal);
        }
    }

    // ─────────────────────────────────────────────────────────────────────
    //  Hipervínculos (texto visible + URL en .rels)
    // ─────────────────────────────────────────────────────────────────────

    private void ReemplazarHipervinculos(XDocument xdoc, StringBuilder rels,
        string patronBusqueda, string nuevoUrl)
    {
        // 1. Actualizar texto visible dentro de <w:hyperlink>
        foreach (var hyperlink in xdoc.Descendants(W + "hyperlink").ToList())
        {
            var texto = GetElementTexto(hyperlink);
            if (!Regex.IsMatch(texto, patronBusqueda, RegexOptions.IgnoreCase)) continue;

            // Reemplazar texto visible del hipervínculo
            NormalizarElemento(hyperlink, nuevoUrl);

            // 2. Actualizar la URL en el archivo .rels usando el r:id del hipervínculo
            var rId = hyperlink.Attribute(R + "id")?.Value;
            if (rId is not null && rels.Length > 0)
            {
                // Buscar el target actual de este rId y reemplazarlo
                var relsText = rels.ToString();
                var targetPattern = $@"(Id=""{Regex.Escape(rId)}""\s+Type=""[^""]*hyperlink""\s+Target="")[^""]*("")";
                var updated = Regex.Replace(relsText, targetPattern,
                    m => m.Groups[1].Value + XmlEncode(nuevoUrl) + m.Groups[2].Value);
                rels.Clear();
                rels.Append(updated);
            }
        }
    }

    // ─────────────────────────────────────────────────────────────────────
    //  Helpers de XML
    // ─────────────────────────────────────────────────────────────────────

    /// <summary>Obtiene el texto completo de un párrafo concatenando todos los &lt;w:t&gt; y &lt;w:tab&gt;</summary>
    private static string GetParrafoTexto(XElement para)
        => GetElementTexto(para);

    private static string GetElementTexto(XElement element)
    {
        var sb = new StringBuilder();
        foreach (var r in element.Descendants(W + "r"))
        {
            foreach (var child in r.Elements())
            {
                if (child.Name == W + "t")
                    sb.Append(child.Value);
                else if (child.Name == W + "tab")
                    sb.Append('\t');
                else if (child.Name == W + "br")
                    sb.Append('\n');
            }
        }
        return sb.ToString();
    }

    /// <summary>
    /// Reemplaza TODOS los &lt;w:r&gt; de un párrafo con un único run.
    /// - Conserva &lt;w:pPr&gt; (alineación, sangría, interlineado, numeración).
    /// - Toma las propiedades de formato del PRIMER run original.
    /// - Convierte los '\t' del texto en &lt;w:tab/&gt; para preservar tab stops.
    /// </summary>
    private static void NormalizarParrafo(XElement para, string nuevoTexto)
    {
        var primerRun = para.Descendants(W + "r").FirstOrDefault();
        var runProps  = primerRun?.Element(W + "rPr")?.ToString();

        // Eliminar todos los runs, hipervínculos y revisiones del párrafo
        para.Elements()
            .Where(e => e.Name == W + "r" || e.Name == W + "hyperlink"
                     || e.Name == W + "ins" || e.Name == W + "del")
            .ToList()
            .ForEach(e => e.Remove());

        para.Add(ConstruirRun(nuevoTexto, runProps));
    }

    /// <summary>Normaliza los runs DENTRO de un elemento (como w:hyperlink)</summary>
    private static void NormalizarElemento(XElement element, string nuevoTexto)
    {
        var primerRun = element.Descendants(W + "r").FirstOrDefault();
        var runProps  = primerRun?.Element(W + "rPr")?.ToString();
        element.Descendants(W + "r").ToList().ForEach(r => r.Remove());
        element.Add(ConstruirRun(nuevoTexto, runProps));
    }

    /// <summary>
    /// Construye un &lt;w:r&gt; con el texto dado, usando las propiedades
    /// indicadas y convirtiendo '\t' en &lt;w:tab/&gt; para respetar los tab stops de Word.
    /// </summary>
    private static XElement ConstruirRun(string texto, string? runPropsXml)
    {
        var run = new XElement(W + "r");
        if (runPropsXml is not null)
            run.Add(XElement.Parse(runPropsXml));

        // Dividir en segmentos de texto separados por tabulaciones
        var partes = texto.Split('\t');
        for (int i = 0; i < partes.Length; i++)
        {
            if (i > 0)
                run.Add(new XElement(W + "tab")); // <w:tab/> real, no \t en <w:t>

            if (partes[i].Length == 0) continue;

            var t = new XElement(W + "t", partes[i]);
            // xml:space="preserve" cuando hay espacios al inicio/final del fragmento
            if (partes[i][0] == ' ' || partes[i][^1] == ' ')
                t.SetAttributeValue(XNamespace.Xml + "space", "preserve");
            run.Add(t);
        }

        return run;
    }

    // ─────────────────────────────────────────────────────────────────────
    //  Reemplazo de listas de viñetas (bullets) completas
    // ─────────────────────────────────────────────────────────────────────

    /// <summary>
    /// Reemplaza los párrafos de lista (bullets con &lt;w:numPr&gt;) que siguen
    /// a un párrafo ancla identificado por <paramref name="patronAncla"/>.
    /// <paramref name="saltarBlancos"/> permite omitir N párrafos vacíos entre
    /// el ancla y el primer bullet (ej. párrafos de separación en Word).
    /// </summary>
    private void ReemplazarListaBullets(XDocument xdoc, string patronAncla,
        List<string> nuevosItems, int saltarBlancos = 0)
    {
        if (nuevosItems == null || nuevosItems.Count == 0) return;

        var paragraphs = xdoc.Descendants(W + "p").ToList();

        // 1. Encontrar el párrafo ancla
        int anclaIdx = -1;
        for (int i = 0; i < paragraphs.Count; i++)
        {
            if (Regex.IsMatch(GetParrafoTexto(paragraphs[i]), patronAncla, RegexOptions.IgnoreCase))
            {
                anclaIdx = i;
                break;
            }
        }
        if (anclaIdx < 0) { _logger.LogWarning("ReemplazarListaBullets: ancla no encontrada: '{P}'", patronAncla); return; }

        // 2. Saltar párrafos vacíos (sin numPr y sin texto) hasta encontrar el primer bullet
        int inicio = anclaIdx + 1;
        int blancosSaltados = 0;
        while (inicio < paragraphs.Count && blancosSaltados < saltarBlancos)
        {
            var numPrCheck = paragraphs[inicio].Element(W + "pPr")?.Element(W + "numPr");
            if (numPrCheck != null) break;  // es un bullet, empezar aquí
            if (GetParrafoTexto(paragraphs[inicio]).Length > 0) break; // no es blank
            blancosSaltados++;
            inicio++;
        }

        // 3. Recolectar párrafos de lista CONSECUTIVOS
        var listIdxs = new List<int>();
        string? numId = null;
        for (int i = inicio; i < paragraphs.Count; i++)
        {
            var numPr = paragraphs[i].Element(W + "pPr")?.Element(W + "numPr");
            if (numPr is null) break;

            var thisNumId = numPr.Element(W + "numId")?.Attribute(W + "val")?.Value;
            if (numId is null)
                numId = thisNumId;
            else if (thisNumId != numId)
                break;

            listIdxs.Add(i);
        }

        if (listIdxs.Count == 0)
        {
            _logger.LogWarning("ReemplazarListaBullets: sin bullets después de '{P}'", patronAncla);
            return;
        }

        // 4. Tomar el formato del primer bullet como plantilla
        var templatePara = paragraphs[listIdxs[0]];
        var pPrXml = templatePara.Element(W + "pPr")?.ToString();
        var rPrXml = templatePara.Descendants(W + "r").FirstOrDefault()?.Element(W + "rPr")?.ToString();

        // 5. Construir los nuevos párrafos
        var newParas = nuevosItems
            .Where(s => !string.IsNullOrWhiteSpace(s))
            .Select(item =>
            {
                var p = new XElement(W + "p");
                if (pPrXml is not null) p.Add(XElement.Parse(pPrXml));
                p.Add(ConstruirRun(item, rPrXml));
                return p;
            })
            .ToList();

        // 6. Insertar nuevos párrafos ANTES del primer bullet original
        var insertBefore = paragraphs[listIdxs[0]];
        foreach (var np in newParas)
            insertBefore.AddBeforeSelf(np);

        // 7. Eliminar todos los bullets originales
        foreach (var idx in listIdxs)
            paragraphs[idx].Remove();

        _logger.LogDebug("Lista reemplazada: {N} ítems (ancla: '{A}')", newParas.Count, patronAncla);
    }

    /// <summary>
    /// Reemplaza la sección A, B, C… del Análisis en Doc2.
    /// Cada ítem tiene un bullet (numId=19) seguido de "Anexo N°X" y un hipervínculo al PDF.
    /// - Reemplaza el TEXTO de cada bullet con <see cref="AnexoItem.Texto"/>.
    /// - Actualiza la URL del hipervínculo "ANEXO X.pdf" con <see cref="AnexoItem.UrlAnexo"/>.
    /// </summary>
    private void ReemplazarListaConAnexos(XDocument xdoc, StringBuilder rels,
        string patronAncla, List<AnexoItem> items)
    {
        if (items == null || items.Count == 0) return;

        var allParas = xdoc.Descendants(W + "p").ToList();

        // 1. Encontrar el párrafo ancla
        int anclaIdx = -1;
        for (int i = 0; i < allParas.Count; i++)
        {
            if (Regex.IsMatch(GetParrafoTexto(allParas[i]), patronAncla, RegexOptions.IgnoreCase))
            {
                anclaIdx = i;
                break;
            }
        }
        if (anclaIdx < 0) { _logger.LogWarning("ReemplazarListaConAnexos: ancla no encontrada: '{P}'", patronAncla); return; }

        // 2. Recolectar bullets (n=19) y los hipervínculos ANEXO que los siguen
        string? numId = null;
        var bullets  = new List<XElement>();
        var anexoRIds = new List<string>();  // rId de cada hipervínculo ANEXO

        bool dentroDeSeccion = false;
        for (int i = anclaIdx + 1; i < allParas.Count; i++)
        {
            var para  = allParas[i];
            var numPr = para.Element(W + "pPr")?.Element(W + "numPr");

            if (numPr != null)
            {
                var thisNumId = numPr.Element(W + "numId")?.Attribute(W + "val")?.Value;
                if (numId is null) { numId = thisNumId; dentroDeSeccion = true; }
                else if (thisNumId != numId) break;   // lista diferente → parar
                bullets.Add(para);
            }
            else if (dentroDeSeccion)
            {
                // Buscar hipervínculo con texto "ANEXO" entre bullets
                var hl = para.Elements(W + "hyperlink").FirstOrDefault();
                if (hl != null)
                {
                    var txt = GetElementTexto(hl);
                    if (Regex.IsMatch(txt, @"ANEXO", RegexOptions.IgnoreCase))
                    {
                        var rId = hl.Attribute(R + "id")?.Value;
                        if (rId != null) anexoRIds.Add(rId);
                    }
                }
            }
        }

        // 3. Reemplazar texto de cada bullet en orden
        for (int i = 0; i < Math.Min(bullets.Count, items.Count); i++)
            NormalizarParrafo(bullets[i], items[i].Texto);

        // 4. Actualizar URL de cada hipervínculo ANEXO en el .rels
        for (int i = 0; i < Math.Min(anexoRIds.Count, items.Count); i++)
        {
            if (string.IsNullOrWhiteSpace(items[i].UrlAnexo)) continue;
            var rId = anexoRIds[i];
            var relsText = rels.ToString();
            var pat = $@"(Id=""{Regex.Escape(rId)}""\s+[^>]*Target="")[^""]*("")";
            var updated = Regex.Replace(relsText, pat,
                m => m.Groups[1].Value + XmlEncode(items[i].UrlAnexo) + m.Groups[2].Value);
            if (updated != relsText) { rels.Clear(); rels.Append(updated); }
        }

        _logger.LogDebug("ListaConAnexos: {B} bullets, {A} links (ancla: '{P}')",
            bullets.Count, anexoRIds.Count, patronAncla);
    }

    // ─────────────────────────────────────────────────────────────────────
    //  Reemplazo dirigido de segmento (preserva runs antes y después)
    // ─────────────────────────────────────────────────────────────────────

    /// <summary>
    /// Reemplaza SOLO la porción `segmento` dentro del párrafo que lo contiene.
    /// Los runs ANTES y DESPUÉS del segmento permanecen intactos (formatos, tabs).
    /// Úsalo cuando la línea tiene formato mixto (bold+normal) o tabs importantes.
    /// Ej: "FECHA\t\t:\tSan Borja, [25 de mayo de 2026]" → cambia solo la fecha.
    /// </summary>
    private void ReemplazarSegmentoEnParrafo(XDocument xdoc,
        string patronSegmento, string nuevoSegmento, bool usarRegex = true)
    {
        foreach (var para in xdoc.Descendants(W + "p").ToList())
        {
            var fullText = GetParrafoTexto(para);
            var m = usarRegex
                ? Regex.Match(fullText, patronSegmento, RegexOptions.IgnoreCase)
                : (fullText.Contains(patronSegmento)
                    ? new Regex(Regex.Escape(patronSegmento)).Match(fullText) : Match.Empty);

            if (!m.Success) continue;

            int segStart = m.Index;
            int segEnd   = m.Index + m.Length;

            // Mapear cada run a su rango de caracteres en fullText
            var runsInfo = ObtenerRunsConOffset(para).ToList();

            // Runs que están completamente DENTRO del segmento → eliminar
            var runsEliminar = runsInfo
                .Where(r => r.Inicio >= segStart && r.Fin <= segEnd)
                .ToList();

            // Run que CONTIENE el inicio del segmento (puede ser parcial)
            var runInicio = runsInfo.FirstOrDefault(r => r.Inicio < segStart && r.Fin > segStart);

            // Run que CONTIENE el fin del segmento (puede ser parcial)
            var runFin = runsInfo.FirstOrDefault(r => r.Inicio < segEnd && r.Fin > segEnd);

            // Obtener propiedades del run más cercano al segmento para el nuevo run
            var primerRunDelSegmento = runsEliminar.FirstOrDefault()?.Run
                ?? runInicio?.Run
                ?? para.Descendants(W + "r").FirstOrDefault();
            var runPropsXml = primerRunDelSegmento?.Element(W + "rPr")?.ToString();

            // Truncar run del INICIO si el segmento empieza en medio de él
            if (runInicio is not null)
            {
                TruncarRunTexto(runInicio.Run, segStart - runInicio.Inicio, desde: false);
            }

            // Truncar run del FIN si el segmento termina en medio de él
            if (runFin is not null)
            {
                TruncarRunTexto(runFin.Run, runFin.Fin - segEnd, desde: true);
            }

            // Eliminar runs completamente dentro del segmento
            foreach (var ri in runsEliminar) ri.Run.Remove();

            // Insertar el nuevo run con el texto de reemplazo
            // Lo insertamos DESPUÉS del último run antes del segmento
            var ancla = runsInfo
                .LastOrDefault(r => r.Fin <= segStart)?.Run
                ?? para.Element(W + "pPr");  // fallback: después de pPr

            var nuevoRun = ConstruirRun(nuevoSegmento, runPropsXml);

            if (ancla is not null)
                ancla.AddAfterSelf(nuevoRun);
            else
                para.AddFirst(nuevoRun);

            _logger.LogDebug("Segmento reemplazado: '{V}' → '{N}'",
                m.Value[..Math.Min(40, m.Length)], nuevoSegmento[..Math.Min(40, nuevoSegmento.Length)]);
            break; // Solo primer párrafo que coincida
        }
    }

    private record RunOffset(XElement Run, int Inicio, int Fin);

    private static IEnumerable<RunOffset> ObtenerRunsConOffset(XElement para)
    {
        int offset = 0;
        foreach (var run in para.Descendants(W + "r"))
        {
            int inicio = offset;
            foreach (var child in run.Elements())
            {
                if (child.Name == W + "t")   offset += child.Value.Length;
                else if (child.Name == W + "tab" || child.Name == W + "br") offset++;
            }
            yield return new RunOffset(run, inicio, offset);
        }
    }

    /// <summary>
    /// Trunca el texto de un run manteniendo solo los primeros `chars` caracteres
    /// (desde=false) o los últimos `chars` caracteres (desde=true).
    /// Maneja &lt;w:t&gt; y &lt;w:tab/&gt; dentro del run.
    /// </summary>
    private static void TruncarRunTexto(XElement run, int chars, bool desde)
    {
        if (chars <= 0) { run.Remove(); return; }

        var elementos = run.Elements()
            .Where(e => e.Name != W + "rPr")
            .ToList();

        if (!desde)
        {
            // Mantener los primeros `chars` caracteres
            int restante = chars;
            foreach (var e in elementos)
            {
                if (restante <= 0) { e.Remove(); continue; }
                if (e.Name == W + "tab") { restante--; }
                else if (e.Name == W + "t")
                {
                    if (e.Value.Length <= restante)
                        restante -= e.Value.Length;
                    else
                    {
                        e.Value = e.Value[..restante];
                        restante = 0;
                    }
                }
            }
        }
        else
        {
            // Mantener los últimos `chars` caracteres
            int totalChars = elementos.Sum(e =>
                e.Name == W + "t" ? e.Value.Length : (e.Name == W + "tab" ? 1 : 0));
            int skip = totalChars - chars;
            foreach (var e in elementos)
            {
                if (skip <= 0) break;
                if (e.Name == W + "tab") { skip--; e.Remove(); }
                else if (e.Name == W + "t")
                {
                    if (e.Value.Length <= skip) { skip -= e.Value.Length; e.Remove(); }
                    else { e.Value = e.Value[skip..]; skip = 0; }
                }
            }
        }
    }

    // ─────────────────────────────────────────────────────────────────────
    //  Otros helpers
    // ─────────────────────────────────────────────────────────────────────

    private static string XmlEncode(string s) =>
        s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
         .Replace("\"", "&quot;").Replace("'", "&apos;");

    private string PlantillaPath(string nombre) =>
        Path.Combine(_env.ContentRootPath, "plantillas", nombre);
}
