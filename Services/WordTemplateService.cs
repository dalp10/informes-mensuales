using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

/// <summary>
/// Toma una plantilla .docx con marcadores {{PLACEHOLDER}} y los reemplaza
/// con los datos del informe.
///
/// MARCADORES SOPORTADOS:
///   {{EMPRESA}}, {{MES}}, {{AÑO}}, {{RESPONSABLE}}, {{FECHA}}
///   {{TOTAL_VENTAS}}, {{TOTAL_GASTOS}}, {{UTILIDAD}}
///   {{RESUMEN_PDF}}, {{OBSERVACIONES}}
///   {{IMAGEN_1}}, {{IMAGEN_2}}   ← reemplaza el párrafo con imagen del PDF
///
/// TABLAS:
///   La fila "plantilla" debe tener en su primera celda el marcador de tabla.
///   Ejemplo (fila de plantilla): | {{#VENTAS}} | ... |
///   Esa fila se clona por cada registro y se reemplazan {{DESCRIPCION}},
///   {{CATEGORIA}}, {{MONTO}}, {{FECHA_VENTA}} dentro de la fila.
///   Igual para {{#GASTOS}} → {{DESCRIPCION}}, {{PROVEEDOR}}, {{MONTO}}, {{COMPROBANTE}}
/// </summary>
public class WordTemplateService
{
    private readonly ILogger<WordTemplateService> _logger;

    public WordTemplateService(ILogger<WordTemplateService> logger)
        => _logger = logger;

    // ─────────────────────────────────────────────────────────────────
    //  API pública
    // ─────────────────────────────────────────────────────────────────

    /// <summary>
    /// Genera un .docx con los datos del informe aplicados sobre la plantilla.
    /// Devuelve los bytes del documento generado.
    /// </summary>
    public async Task<byte[]> GenerarAsync(string rutaPlantilla, DatosInforme datos)
    {
        return await Task.Run(() => Generar(rutaPlantilla, datos));
    }

    public byte[] Generar(string rutaPlantilla, DatosInforme datos)
    {
        // Copiar la plantilla en memoria para no modificar el original
        var ms = new MemoryStream();
        using (var fs = File.OpenRead(rutaPlantilla))
            fs.CopyTo(ms);
        ms.Position = 0;

        using var doc = WordprocessingDocument.Open(ms, true);
        var body = doc.MainDocumentPart!.Document.Body!;

        // 1. Procesar tablas con filas plantilla ({{#VENTAS}}, {{#GASTOS}})
        ProcesarTablasVentas(body, datos.Ventas);
        ProcesarTablasGastos(body, datos.Gastos);

        // 2. Reemplazar placeholders de imagen ANTES del texto (para no perder marcador)
        ProcesarImagenes(doc, body, datos.ImagenesPdf);

        // 3. Reemplazar placeholders escalares
        var reemplazos = BuildReemplazos(datos);
        ReemplazarEnBody(body, reemplazos);

        doc.Save();
        return ms.ToArray();
    }

    // ─────────────────────────────────────────────────────────────────
    //  Tablas
    // ─────────────────────────────────────────────────────────────────

    private void ProcesarTablasVentas(Body body, List<FilaVenta> ventas)
    {
        ProcesarTablaGenerica(body, "{{#VENTAS}}", (templateRow, tabla) =>
        {
            foreach (var venta in ventas)
            {
                var newRow = (TableRow)templateRow.CloneNode(true);
                ReemplazarEnElemento(newRow, new Dictionary<string, string>
                {
                    ["{{DESCRIPCION}}"]  = venta.Descripcion,
                    ["{{CATEGORIA}}"]    = venta.Categoria,
                    ["{{MONTO}}"]        = venta.MontoStr,
                    ["{{FECHA_VENTA}}"]  = venta.Fecha,
                });
                tabla.InsertBefore(newRow, templateRow);
            }
            templateRow.Remove();
        });
    }

    private void ProcesarTablasGastos(Body body, List<FilaGasto> gastos)
    {
        ProcesarTablaGenerica(body, "{{#GASTOS}}", (templateRow, tabla) =>
        {
            foreach (var gasto in gastos)
            {
                var newRow = (TableRow)templateRow.CloneNode(true);
                ReemplazarEnElemento(newRow, new Dictionary<string, string>
                {
                    ["{{DESCRIPCION}}"]   = gasto.Descripcion,
                    ["{{PROVEEDOR}}"]     = gasto.Proveedor,
                    ["{{MONTO}}"]         = gasto.MontoStr,
                    ["{{COMPROBANTE}}"]   = gasto.Comprobante,
                });
                tabla.InsertBefore(newRow, templateRow);
            }
            templateRow.Remove();
        });
    }

    private void ProcesarTablaGenerica(Body body, string marcador,
        Action<TableRow, Table> fillAction)
    {
        foreach (var tabla in body.Descendants<Table>().ToList())
        {
            TableRow? templateRow = null;
            foreach (var row in tabla.Descendants<TableRow>())
            {
                var texto = ObtenerTextoFila(row);
                if (texto.Contains(marcador))
                {
                    templateRow = row;
                    break;
                }
            }
            if (templateRow is null) continue;

            fillAction(templateRow, tabla);
            break; // solo primera tabla que tenga el marcador
        }
    }

    private static string ObtenerTextoFila(TableRow row)
        => string.Concat(row.Descendants<Text>().Select(t => t.Text));

    // ─────────────────────────────────────────────────────────────────
    //  Imágenes
    // ─────────────────────────────────────────────────────────────────

    private void ProcesarImagenes(WordprocessingDocument doc, Body body,
        List<byte[]> imagenes)
    {
        for (int i = 0; i < imagenes.Count; i++)
        {
            var marcador = $"{{{{IMAGEN_{i + 1}}}}}";
            var para = body.Descendants<Paragraph>()
                           .FirstOrDefault(p => ObtenerTextoParagraph(p).Contains(marcador));
            if (para is null) continue;

            try
            {
                var imgBytes = imagenes[i];
                var imgPart = doc.MainDocumentPart!.AddImagePart(ImagePartType.Png);
                using var imgStream = new MemoryStream(imgBytes);
                imgPart.FeedData(imgStream);

                var imgId = doc.MainDocumentPart!.GetIdOfPart(imgPart);
                var imgElement = CrearImagenInline(imgId, $"Imagen{i + 1}", 5400000, 3600000);

                // Reemplazar el párrafo con uno que contenga la imagen
                var newPara = new Paragraph(new Run(imgElement));
                para.InsertBeforeSelf(newPara);
                para.Remove();
            }
            catch (Exception ex)
            {
                _logger.LogWarning("No se pudo insertar imagen {I}: {M}", i + 1, ex.Message);
                // Dejar el marcador para que sea reemplazado por texto vacío
            }
        }
    }

    private static Drawing CrearImagenInline(string relationshipId, string name,
        long widthEmu, long heightEmu)
    {
        return new Drawing(
            new DW.Inline(
                new DW.Extent { Cx = widthEmu, Cy = heightEmu },
                new DW.EffectExtent { LeftEdge = 0, TopEdge = 0, RightEdge = 0, BottomEdge = 0 },
                new DW.DocProperties { Id = 1U, Name = name },
                new DW.NonVisualGraphicFrameDrawingProperties(
                    new A.GraphicFrameLocks { NoChangeAspect = true }),
                new A.Graphic(
                    new A.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties { Id = 0U, Name = name },
                                new PIC.NonVisualPictureDrawingProperties()),
                            new PIC.BlipFill(
                                new A.Blip { Embed = relationshipId },
                                new A.Stretch(new A.FillRectangle())),
                            new PIC.ShapeProperties(
                                new A.Transform2D(
                                    new A.Offset { X = 0L, Y = 0L },
                                    new A.Extents { Cx = widthEmu, Cy = heightEmu }),
                                new A.PresetGeometry(new A.AdjustValueList())
                                    { Preset = A.ShapeTypeValues.Rectangle })))
                    { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
            { DistanceFromTop = 0U, DistanceFromBottom = 0U,
              DistanceFromLeft = 0U, DistanceFromRight = 0U });
    }

    // ─────────────────────────────────────────────────────────────────
    //  Reemplazo de texto (maneja runs partidos)
    // ─────────────────────────────────────────────────────────────────

    private void ReemplazarEnBody(Body body, Dictionary<string, string> reemplazos)
    {
        foreach (var para in body.Descendants<Paragraph>().ToList())
            ReemplazarEnParagraph(para, reemplazos);
    }

    private void ReemplazarEnElemento(OpenXmlElement element, Dictionary<string, string> reemplazos)
    {
        foreach (var para in element.Descendants<Paragraph>().ToList())
            ReemplazarEnParagraph(para, reemplazos);
    }

    private void ReemplazarEnParagraph(Paragraph para, Dictionary<string, string> reemplazos)
    {
        // Obtener texto completo del párrafo concatenando todos los runs
        var runs = para.Descendants<Run>().ToList();
        if (!runs.Any()) return;

        var textoCompleto = string.Concat(runs.Select(r =>
            string.Concat(r.Descendants<Text>().Select(t => t.Text))));

        // Verificar si contiene algún placeholder
        bool tieneReemplazo = reemplazos.Keys.Any(k => textoCompleto.Contains(k));
        if (!tieneReemplazo) return;

        // Realizar todos los reemplazos en el texto completo
        var textoNuevo = textoCompleto;
        foreach (var (placeholder, valor) in reemplazos)
            textoNuevo = textoNuevo.Replace(placeholder, valor);

        // Conservar las propiedades del primer run y poner todo el texto ahí
        var primerRun = runs.First();
        var props = primerRun.RunProperties?.CloneNode(true);

        // Limpiar todos los runs
        foreach (var run in runs)
            run.Remove();

        // Crear nuevo run con el texto completo y las propiedades del original
        var nuevoRun = new Run();
        if (props is not null)
            nuevoRun.AppendChild((RunProperties)props);

        // Manejar saltos de línea en el texto
        var partes = textoNuevo.Split('\n');
        for (int i = 0; i < partes.Length; i++)
        {
            if (i > 0) nuevoRun.AppendChild(new Break());
            if (!string.IsNullOrEmpty(partes[i]))
            {
                var t = new Text(partes[i]);
                if (partes[i].StartsWith(' ') || partes[i].EndsWith(' '))
                    t.Space = SpaceProcessingModeValues.Preserve;
                nuevoRun.AppendChild(t);
            }
        }

        para.AppendChild(nuevoRun);
    }

    // ─────────────────────────────────────────────────────────────────
    //  Helpers
    // ─────────────────────────────────────────────────────────────────

    private static string ObtenerTextoParagraph(Paragraph p)
        => string.Concat(p.Descendants<Text>().Select(t => t.Text));

    private static Dictionary<string, string> BuildReemplazos(DatosInforme d)
    {
        // Escapar caracteres especiales XML en los valores
        return new Dictionary<string, string>
        {
            ["{{EMPRESA}}"]       = EscapeXml(d.Empresa),
            ["{{MES}}"]           = EscapeXml(d.Mes),
            ["{{AÑO}}"]           = EscapeXml(d.Año),
            ["{{ANO}}"]           = EscapeXml(d.Año),   // alias sin tilde
            ["{{RESPONSABLE}}"]   = EscapeXml(d.Responsable),
            ["{{FECHA}}"]         = EscapeXml(d.Fecha),
            ["{{TOTAL_VENTAS}}"]  = EscapeXml(d.TotalVentasStr),
            ["{{TOTAL_GASTOS}}"]  = EscapeXml(d.TotalGastosStr),
            ["{{UTILIDAD}}"]      = EscapeXml(d.UtilidadStr),
            ["{{RESUMEN_PDF}}"]   = EscapeXml(d.ResumenPdf),
            ["{{OBSERVACIONES}}"] = EscapeXml(d.Observaciones),
            // Limpiar marcadores de imagen que no tuvieron imagen
            ["{{IMAGEN_1}}"]      = "",
            ["{{IMAGEN_2}}"]      = "",
            ["{{IMAGEN_3}}"]      = "",
        };
    }

    private static string EscapeXml(string text)
        => text.Replace("&", "&amp;")
               .Replace("<", "&lt;")
               .Replace(">", "&gt;")
               .Replace("\"", "&quot;");
}
