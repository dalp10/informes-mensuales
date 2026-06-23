using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace InformesMensuales.Services;

/// <summary>
/// Genera la plantilla Word de demostración si aún no existe en disco.
/// Se invoca al arrancar la aplicación.
/// </summary>
public static class PlantillaDemoService
{
    public static void CrearSiNoExiste(string carpetaPlantillas)
    {
        Directory.CreateDirectory(carpetaPlantillas);
        var ruta = Path.Combine(carpetaPlantillas, "informe_mensual.docx");
        if (File.Exists(ruta)) return;

        CrearPlantillaDemo(ruta);
    }

    private static void CrearPlantillaDemo(string ruta)
    {
        using var doc = WordprocessingDocument.Create(ruta, WordprocessingDocumentType.Document);
        var mainPart = doc.AddMainDocumentPart();
        mainPart.Document = new Document(BuildBody());
        mainPart.Document.Save();
    }

    private static Body BuildBody()
    {
        var body = new Body();

        // ── Estilos de párrafo helpers ─────────────────────────────

        static Paragraph Heading(string text, string sz = "28")
        {
            var rp = new RunProperties(new Bold(), new FontSize { Val = sz },
                                       new Color { Val = "1F4E79" });
            return new Paragraph(
                new ParagraphProperties(new SpacingBetweenLines { Before = "240", After = "60" }),
                new Run(rp, new Text(text)));
        }

        static Paragraph Para(string text, RunProperties? rp = null, string? align = null)
        {
            var pp = new ParagraphProperties(
                new SpacingBetweenLines { Before = "60", After = "60" });
            if (align == "center")
                pp.Justification = new Justification { Val = JustificationValues.Center };

            var run = rp is not null
                ? new Run((RunProperties)rp.CloneNode(true), new Text(text) { Space = SpaceProcessingModeValues.Preserve })
                : new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve });

            return new Paragraph(pp, run);
        }

        static Paragraph Separator()
        {
            var pp = new ParagraphProperties(
                new ParagraphBorders(
                    new BottomBorder { Val = BorderValues.Single, Size = 4, Color = "1F4E79" }),
                new SpacingBetweenLines { Before = "60", After = "60" });
            return new Paragraph(pp);
        }

        // ── Título ─────────────────────────────────────────────────
        var titulo = new Paragraph(
            new ParagraphProperties(
                new Justification { Val = JustificationValues.Center },
                new SpacingBetweenLines { Before = "0", After = "120" }),
            new Run(new RunProperties(new Bold(), new FontSize { Val = "52" }, new Color { Val = "1F4E79" }),
                new Text("INFORME MENSUAL")));
        body.AppendChild(titulo);

        body.AppendChild(Para("{{EMPRESA}}", new RunProperties(new Bold(), new FontSize { Val = "28" }), "center"));
        body.AppendChild(Para("Período: {{MES}} {{AÑO}}", null, "center"));
        body.AppendChild(Separator());

        // ── Datos generales ────────────────────────────────────────
        body.AppendChild(Heading("1. Datos Generales"));
        body.AppendChild(Para("Empresa: {{EMPRESA}}"));
        body.AppendChild(Para("Responsable: {{RESPONSABLE}}"));
        body.AppendChild(Para("Período: {{MES}} {{AÑO}}"));
        body.AppendChild(Para("Fecha de emisión: {{FECHA}}"));
        body.AppendChild(Separator());

        // ── Resumen financiero ─────────────────────────────────────
        body.AppendChild(Heading("2. Resumen Financiero"));

        var tablaResumen = new Table(
            new TableProperties(
                new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct },
                new TableBorders(
                    new TopBorder    { Val = BorderValues.Single, Size = 4 },
                    new BottomBorder { Val = BorderValues.Single, Size = 4 },
                    new LeftBorder   { Val = BorderValues.Single, Size = 4 },
                    new RightBorder  { Val = BorderValues.Single, Size = 4 },
                    new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4 },
                    new InsideVerticalBorder   { Val = BorderValues.Single, Size = 4 })));

        tablaResumen.AppendChild(FilaResumen("Total Ventas (S/.)", "{{TOTAL_VENTAS}}", isHeader: true));
        tablaResumen.AppendChild(FilaResumen("Total Gastos (S/.)", "{{TOTAL_GASTOS}}"));
        tablaResumen.AppendChild(FilaResumen("Utilidad (S/.)", "{{UTILIDAD}}", isTotal: true));
        body.AppendChild(tablaResumen);
        body.AppendChild(Para(""));

        // ── Detalle de ventas ──────────────────────────────────────
        body.AppendChild(Heading("3. Detalle de Ventas"));

        var tablaVentas = CrearTablaDetalle(
            headers: ["Descripción", "Categoría", "Monto (S/.)", "Fecha"],
            rowMarker: "{{#VENTAS}}",
            rowCells:  ["{{DESCRIPCION}}", "{{CATEGORIA}}", "{{MONTO}}", "{{FECHA_VENTA}}"]);
        body.AppendChild(tablaVentas);
        body.AppendChild(Para(""));

        // ── Detalle de gastos ──────────────────────────────────────
        body.AppendChild(Heading("4. Detalle de Gastos"));

        var tablaGastos = CrearTablaDetalle(
            headers: ["Descripción", "Proveedor", "Monto (S/.)", "Comprobante"],
            rowMarker: "{{#GASTOS}}",
            rowCells:  ["{{DESCRIPCION}}", "{{PROVEEDOR}}", "{{MONTO}}", "{{COMPROBANTE}}"]);
        body.AppendChild(tablaGastos);
        body.AppendChild(Para(""));

        // ── Observaciones del PDF ──────────────────────────────────
        body.AppendChild(Heading("5. Información de Documentos Adjuntos"));
        body.AppendChild(Para("{{RESUMEN_PDF}}"));
        body.AppendChild(Para(""));

        // ── Gráficos extraídos ─────────────────────────────────────
        body.AppendChild(Heading("6. Gráficos"));
        body.AppendChild(Para("{{IMAGEN_1}}"));
        body.AppendChild(Para("{{IMAGEN_2}}"));

        // ── Observaciones finales ──────────────────────────────────
        body.AppendChild(Separator());
        body.AppendChild(Heading("7. Observaciones"));
        body.AppendChild(Para("{{OBSERVACIONES}}"));
        body.AppendChild(Para(""));

        // ── Firma ─────────────────────────────────────────────────
        body.AppendChild(Para(""));
        body.AppendChild(Para("_________________________________", null, "center"));
        body.AppendChild(Para("{{RESPONSABLE}}", new RunProperties(new Bold()), "center"));
        body.AppendChild(Para("Responsable del Informe", new RunProperties(new Italic()), "center"));
        body.AppendChild(Para("{{EMPRESA}}", new RunProperties(new Italic()), "center"));

        // Sección de página requerida
        body.AppendChild(new SectionProperties());
        return body;
    }

    private static TableRow FilaResumen(string label, string valor,
        bool isHeader = false, bool isTotal = false)
    {
        var shading = isTotal
            ? new Shading { Fill = "E2EFDA", Val = ShadingPatternValues.Clear }
            : isHeader
                ? new Shading { Fill = "BDD7EE", Val = ShadingPatternValues.Clear }
                : null;

        TableCell MakeCell(string text, bool bold = false)
        {
            var tcp = new TableCellProperties(
                new TableCellWidth { Type = TableWidthUnitValues.Pct, Width = "2500" });
            if (shading is not null) tcp.AppendChild((Shading)shading.CloneNode(true));

            var rp = bold || isTotal ? new RunProperties(new Bold()) : null;
            var run = rp is not null
                ? new Run((RunProperties)rp.CloneNode(true), new Text(text))
                : new Run(new Text(text));

            return new TableCell(tcp, new Paragraph(run));
        }

        return new TableRow(MakeCell(label, bold: true), MakeCell(valor, bold: isTotal));
    }

    private static Table CrearTablaDetalle(
        string[] headers, string rowMarker, string[] rowCells)
    {
        var tabla = new Table(
            new TableProperties(
                new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct },
                new TableBorders(
                    new TopBorder    { Val = BorderValues.Single, Size = 4 },
                    new BottomBorder { Val = BorderValues.Single, Size = 4 },
                    new LeftBorder   { Val = BorderValues.Single, Size = 4 },
                    new RightBorder  { Val = BorderValues.Single, Size = 4 },
                    new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4 },
                    new InsideVerticalBorder   { Val = BorderValues.Single, Size = 4 })));

        // Fila de encabezado
        var headerRow = new TableRow();
        foreach (var h in headers)
        {
            var tcp = new TableCellProperties(
                new Shading { Fill = "1F4E79", Val = ShadingPatternValues.Clear });
            var rp = new RunProperties(new Bold(), new Color { Val = "FFFFFF" });
            headerRow.AppendChild(new TableCell(tcp, new Paragraph(new Run(rp, new Text(h)))));
        }
        tabla.AppendChild(headerRow);

        // Fila plantilla (se clonará por cada registro)
        var templateRow = new TableRow();
        var cellTexts = new[] { rowMarker }.Concat(rowCells.Skip(1)).ToArray();
        // Primera celda lleva el rowMarker, resto llevan sus marcadores
        for (int i = 0; i < rowCells.Length; i++)
        {
            var cellText = i == 0 ? rowMarker : rowCells[i];
            // Para la primera celda, el marcador de fila va junto con el primer campo
            // En realidad: primera celda = rowMarker (ej {{#VENTAS}}) que también
            // contiene el primer campo. Mejor: primera celda = rowMarker + ";" + campo1
            // PERO el sistema detecta el row por rowMarker, así que la primera celda
            // debe tener rowMarker como texto, y el replace lo busca. Para el valor
            // real de descripcion, ponemos el marcador de campo directamente:
            cellText = i == 0 ? rowMarker : rowCells[i];
            templateRow.AppendChild(new TableCell(
                new Paragraph(new Run(new Text(cellText)))));
        }
        tabla.AppendChild(templateRow);

        return tabla;
    }
}
