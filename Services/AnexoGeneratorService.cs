using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

/// <summary>
/// Genera ANEXO N.docx / .pdf a partir de evidencias, tablas Excel/CSV y PDFs en carpetas.
/// </summary>
public class AnexoGeneratorService
{
    private readonly IWebHostEnvironment _env;
    private readonly TablaArchivoReaderService _tablaReader;
    private readonly MeetReunionPdfExtractor _meetExtractor;
    private readonly ImplementPdfExtractor _implementExtractor;
    private readonly UnitTestPdfExtractor _unitTestExtractor;
    private readonly SonarAnexoBuilderService _sonarBuilder;
    private readonly GitAnexoBuilderService _gitBuilder;
    private readonly PdfConversionService _pdf;
    private readonly PdfMergeService _pdfMerge;
    private readonly ILogger<AnexoGeneratorService> _logger;

    public AnexoGeneratorService(
        IWebHostEnvironment env,
        TablaArchivoReaderService tablaReader,
        MeetReunionPdfExtractor meetExtractor,
        ImplementPdfExtractor implementExtractor,
        UnitTestPdfExtractor unitTestExtractor,
        SonarAnexoBuilderService sonarBuilder,
        GitAnexoBuilderService gitBuilder,
        PdfConversionService pdf,
        PdfMergeService pdfMerge,
        ILogger<AnexoGeneratorService> logger)
    {
        _env                 = env;
        _tablaReader         = tablaReader;
        _meetExtractor       = meetExtractor;
        _implementExtractor  = implementExtractor;
        _unitTestExtractor     = unitTestExtractor;
        _sonarBuilder        = sonarBuilder;
        _gitBuilder          = gitBuilder;
        _pdf                 = pdf;
        _pdfMerge            = pdfMerge;
        _logger              = logger;
    }

    public async Task<AnexoGeneracionResult> GenerarTodosAsync(MineduDatos datos, IProgress<string>? progress = null)
    {
        if (string.IsNullOrWhiteSpace(datos.CarpetaEntregable))
            return AnexoGeneracionResult.Error("Indica la carpeta del entregable (ej. D:\\Entregables MINEDU\\2026\\Informe Mayo 2026).");

        datos.CarpetaEntregable = datos.CarpetaEntregable.Trim().TrimEnd('\\', '/');

        if (!Directory.Exists(datos.CarpetaEntregable))
            return AnexoGeneracionResult.Error($"La carpeta no existe: {datos.CarpetaEntregable}");

        if (datos.Evidencias.Count == 0)
            return AnexoGeneracionResult.Error("Agrega al menos una evidencia para generar anexos.");

        var anexosDir = Path.Combine(datos.CarpetaEntregable, "Anexos");
        Directory.CreateDirectory(anexosDir);

        var detalles = new List<AnexoGeneradoDetalle>();
        var errores  = new List<string>();

        for (int i = 0; i < datos.Evidencias.Count; i++)
        {
            var numero = i + 1;
            var item   = datos.Evidencias[i];

            var textoItem = string.IsNullOrWhiteSpace(item.Texto) ? "" : $": {item.Texto}";
            progress?.Report($"Generando ANEXO {numero}/{datos.Evidencias.Count}{textoItem}…");

            try
            {
                var detalle = await GenerarUnoAsync(datos, numero, item, anexosDir);
                detalles.Add(detalle);
                if (!string.IsNullOrEmpty(detalle.Error))
                    errores.Add($"Anexo {numero}: {detalle.Error}");
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error generando anexo {N}", numero);
                errores.Add($"Anexo {numero}: {ex.Message}");
            }
        }

        return new AnexoGeneracionResult
        {
            Ok       = errores.Count == 0,
            Detalles = detalles,
            Errores  = errores,
        };
    }

    private async Task<AnexoGeneradoDetalle> GenerarUnoAsync(
        MineduDatos datos, int numero, AnexoItem item, string anexosDir)
    {
        var detalle = new AnexoGeneradoDetalle { Numero = numero };

        List<string[]>? filasTabla = null;
        var plantillaNombre = "anexo_plantilla.docx";

        if (item.FuenteTabla == FuenteTablaAnexo.SoloPdfsEvidencia)
        {
            detalle.Avisos.Add("Anexo solo con portada y PDFs de evidencia (sin tabla).");
        }
        else if (item.IncluirTabla)
        {
            if (item.FuenteTabla == FuenteTablaAnexo.PdfReuniones)
            {
                plantillaNombre = "anexo_reuniones_plantilla.docx";
                var meet = _meetExtractor.ExtraerTablaDesdeCarpeta(
                    datos.CarpetaEntregable, item.CarpetaEvidencias);

                if (!meet.Ok)
                    detalle.Avisos.Add($"Tabla Meet: {meet.Error}");
                else
                {
                    filasTabla = meet.Filas;
                    detalle.Avisos.Add($"{meet.PdfsProcesados} PDF(s) usados para la tabla de reuniones.");
                }
            }
            else if (item.FuenteTabla == FuenteTablaAnexo.PdfImplements)
            {
                // anexo_implementa_plantilla.docx no incluye w:tbl; usar plantilla con tabla.
                plantillaNombre = "anexo_reuniones_plantilla.docx";

                var impl = _implementExtractor.ExtraerTablaDesdeCarpeta(
                    datos.CarpetaEntregable, item.CarpetaEvidencias);

                if (!impl.Ok)
                    detalle.Avisos.Add($"Tabla Implements: {impl.Error}");
                else
                {
                    filasTabla = impl.Filas;
                    detalle.Avisos.Add($"{impl.PdfsProcesados} PDF(s) usados para la tabla de desarrollo.");
                }
            }
            else if (item.FuenteTabla == FuenteTablaAnexo.PdfUnitTest)
            {
                plantillaNombre = "anexo_reuniones_plantilla.docx";

                var unit = _unitTestExtractor.ExtraerTablaDesdeCarpeta(
                    datos.CarpetaEntregable, item.CarpetaEvidencias);

                if (!unit.Ok)
                    detalle.Avisos.Add($"Tabla Unit Test: {unit.Error}");
                else
                {
                    filasTabla = unit.Filas;
                    detalle.Avisos.Add($"{unit.PdfsProcesados} PDF(s) usados para la tabla de pruebas unitarias.");
                }
            }
            else
            {
                string? errorLectura = null;
                var rutaTabla = ResolverArchivoTabla(datos.CarpetaEntregable, item, numero);
                if (rutaTabla is not null)
                {
                    var lectura = _tablaReader.Leer(rutaTabla);
                    if (!lectura.Ok)
                        errorLectura = lectura.Error;
                    else
                    {
                        filasTabla = lectura.Filas;
                        detalle.Avisos.Add(
                            $"Tabla leída desde: {rutaTabla} ({lectura.Filas.Count} filas, {lectura.Filas[0].Length} columnas).");
                    }
                }
                else
                    errorLectura =
                        $"No se encontró el archivo en «{Path.Combine(datos.CarpetaEntregable, item.CarpetaTabla, item.ArchivoTabla)}».";

                if (item.FuenteTabla == FuenteTablaAnexo.Excel &&
                    (filasTabla is null || filasTabla.Count == 0))
                {
                    detalle.Error = errorLectura ??
                                    "El CSV está vacío o no tiene filas de datos.";
                    if (rutaTabla is not null)
                        detalle.Error += $" Ruta: {rutaTabla}";
                    return detalle;
                }
            }
        }

        byte[] docxBytes;
        if (item.FuenteTabla == FuenteTablaAnexo.SonarImagenes && datos.Sonar.UsarWordExistente)
        {
            var rutaWord = (datos.Sonar.RutaWordExistente ?? "").Trim();
            if (string.IsNullOrWhiteSpace(rutaWord) || !File.Exists(rutaWord))
            {
                detalle.Error = $"No se encontró el Word indicado para el ANEXO {numero}: «{rutaWord}».";
                return detalle;
            }

            docxBytes = EstamparNumeroAnexoEnWordExistente(await File.ReadAllBytesAsync(rutaWord), numero, item.Texto);
            detalle.Avisos.Add($"ANEXO {numero}: se usó el Word ya elaborado ({Path.GetFileName(rutaWord)}), sin generar desde la plantilla.");
        }
        else if (item.FuenteTabla == FuenteTablaAnexo.SonarImagenes)
        {
            var imagenes = SonarAnexoBuilderService.ListarImagenesCarpeta(
                datos.CarpetaEntregable, item.CarpetaEvidencias);

            if (imagenes.Count == 0)
                detalle.Avisos.Add(
                    "Sin imágenes en la carpeta Sonar; se genera el reporte con las capturas de la plantilla.");

            var sonar = _sonarBuilder.Generar(numero, item.Texto, datos, imagenes);
            if (!sonar.Ok)
            {
                detalle.Error = sonar.Error;
                return detalle;
            }

            docxBytes = sonar.Bytes;
            detalle.Avisos.Add($"Reporte SonarQube: fecha de emisión {datos.Sonar.FechaEmisionTexto}.");
            if (sonar.ImagenesEncontradas > 0)
                detalle.Avisos.Add(
                    $"{sonar.ImagenesInsertadas} captura(s) SonarQube insertada(s) (de {sonar.ImagenesEncontradas} imagen(es) en carpeta).");
        }
        else if (item.FuenteTabla == FuenteTablaAnexo.GitImagenes && datos.Git.UsarWordExistente)
        {
            var rutaWord = (datos.Git.RutaWordExistente ?? "").Trim();
            if (string.IsNullOrWhiteSpace(rutaWord) || !File.Exists(rutaWord))
            {
                detalle.Error = $"No se encontró el Word indicado para el ANEXO {numero}: «{rutaWord}».";
                return detalle;
            }

            docxBytes = EstamparNumeroAnexoEnWordExistente(await File.ReadAllBytesAsync(rutaWord), numero, item.Texto);
            detalle.Avisos.Add($"ANEXO {numero}: se usó el Word ya elaborado ({Path.GetFileName(rutaWord)}), sin generar desde la plantilla.");
        }
        else if (item.FuenteTabla == FuenteTablaAnexo.GitImagenes)
        {
            var imagenes = GitAnexoBuilderService.ListarImagenesCarpeta(
                datos.CarpetaEntregable, item.CarpetaEvidencias);

            if (imagenes.Count == 0)
                detalle.Avisos.Add(
                    "Sin imágenes en la carpeta Git; se genera el anexo con las capturas de la plantilla.");

            var git = _gitBuilder.Generar(numero, item.Texto, datos, imagenes);
            if (!git.Ok)
            {
                detalle.Error = git.Error;
                return detalle;
            }

            docxBytes = git.Bytes;
            detalle.Avisos.Add($"Anexo GIT: URL {datos.Git.UrlGit}");
            if (git.ImagenesEncontradas > 0)
                detalle.Avisos.Add(
                    $"{git.ImagenesInsertadas} captura(s) GIT insertada(s) (de {git.ImagenesEncontradas} imagen(es) en carpeta).");
        }
        else
            docxBytes = ConstruirDocx(numero, item.Texto, filasTabla, plantillaNombre);

        var docxPath = Path.Combine(datos.CarpetaEntregable, $"ANEXO {numero}.docx");
        await File.WriteAllBytesAsync(docxPath, docxBytes);
        detalle.RutaDocx = docxPath;

        var conv = await _pdf.ConvertirAsync(docxBytes, $"ANEXO_{numero}");
        var pdfs = new List<byte[]>();
        if (conv.EsPdf && conv.Bytes.Length > 0)
            pdfs.Add(conv.Bytes);
        else if (!conv.EsPdf)
            detalle.Avisos.Add("Instala LibreOffice o Word para PDF; se guardó el .docx y se adjuntarán solo los PDF de evidencia.");

        if (item.FuenteTabla is not FuenteTablaAnexo.SonarImagenes and not FuenteTablaAnexo.GitImagenes)
        {
            var evidenciaPdfs = ListarPdfsEvidencia(datos.CarpetaEntregable, item).ToList();
            foreach (var pdf in evidenciaPdfs)
                pdfs.Add(await File.ReadAllBytesAsync(pdf));
            detalle.PdfsAdjuntos = evidenciaPdfs.Count;
        }

        byte[]? pdfFinal = _pdfMerge.Combinar(pdfs);
        if (pdfFinal is null && pdfs.Count == 0)
        {
            detalle.Error = "No se pudo generar PDF del anexo (instala LibreOffice o agrega PDFs de evidencia).";
            return detalle;
        }

        if (pdfFinal is null)
            pdfFinal = pdfs[0];

        var pdfPath = Path.Combine(anexosDir, $"ANEXO {numero}.pdf");
        await File.WriteAllBytesAsync(pdfPath, pdfFinal);
        detalle.RutaPdf = pdfPath;

        // También en la raíz (como en la carpeta del usuario)
        var pdfRaiz = Path.Combine(datos.CarpetaEntregable, $"ANEXO {numero}.pdf");
        await File.WriteAllBytesAsync(pdfRaiz, pdfFinal);

        item.UrlAnexo = pdfPath;
        detalle.Ok = true;
        _logger.LogInformation("Anexo {N} generado: {Pdf} ({Adj} PDFs adjuntos)",
            numero, pdfPath, detalle.PdfsAdjuntos);

        return detalle;
    }

    private string? ResolverArchivoTabla(string carpeta, AnexoItem item, int numero)
    {
        if (!string.IsNullOrWhiteSpace(item.ArchivoTabla))
        {
            var rutaDirecta = item.ArchivoTabla.Trim().Trim('"');
            if (Path.IsPathRooted(rutaDirecta) && File.Exists(rutaDirecta))
                return rutaDirecta;
        }

        foreach (var subTabla in ResolverCarpetasTabla(item))
        {
            var dirTabla = Path.Combine(carpeta, subTabla);
            if (!Directory.Exists(dirTabla))
                continue;

            var porNombre = ResolverPorNombreArchivo(dirTabla, item.ArchivoTabla);
            if (porNombre is not null)
                return porNombre;

            var enCarpetaTabla = BuscarPrimerExcelCsv(dirTabla, item.ArchivoTabla);
            if (enCarpetaTabla is not null)
                return enCarpetaTabla;
        }

        // Sin carpeta tabla configurada: raíz o carpeta de evidencias (otros anexos)
        if (string.IsNullOrWhiteSpace(item.CarpetaTabla))
        {
            var porNombreRaiz = ResolverPorNombreArchivo(carpeta, item.ArchivoTabla);
            if (porNombreRaiz is not null)
                return porNombreRaiz;

            if (!string.IsNullOrWhiteSpace(item.CarpetaEvidencias))
            {
                var subEvidencia = Path.Combine(carpeta, item.CarpetaEvidencias.Trim());
                var enEvidencia = BuscarPrimerExcelCsv(subEvidencia, item.ArchivoTabla);
                if (enEvidencia is not null)
                    return enEvidencia;
            }
        }

        return null;
    }

    /// <summary>Windows no admite «Excel/CSV» como nombre de carpeta; usar <c>ExcelCSV</c>.</summary>
    public static string NormalizarCarpetaTabla(string? carpeta)
    {
        if (string.IsNullOrWhiteSpace(carpeta))
            return "";
        var t = carpeta.Trim();
        return t.Equals("Excel/CSV", StringComparison.OrdinalIgnoreCase) ? "ExcelCSV" : t;
    }

    private static IEnumerable<string> ResolverCarpetasTabla(AnexoItem item)
    {
        var orden = new List<string>();
        if (!string.IsNullOrWhiteSpace(item.CarpetaTabla))
            orden.Add(NormalizarCarpetaTabla(item.CarpetaTabla));

        foreach (var alt in new[] { "ExcelCSV", "Excel" })
        {
            if (!orden.Contains(alt, StringComparer.OrdinalIgnoreCase))
                orden.Add(alt);
        }

        foreach (var c in orden)
            yield return c;
    }

    private static string? ResolverPorNombreArchivo(string directorio, string? archivoTabla)
    {
        if (!Directory.Exists(directorio) || string.IsNullOrWhiteSpace(archivoTabla))
            return null;

        var nombre = archivoTabla.Trim();
        var directo = Path.Combine(directorio, nombre);
        if (File.Exists(directo))
            return directo;

        var baseName = Path.GetFileNameWithoutExtension(nombre);
        foreach (var ext in new[] { ".csv", ".xlsx", ".xlsm" })
        {
            var alterno = Path.Combine(directorio, baseName + ext);
            if (File.Exists(alterno))
                return alterno;
        }

        return null;
    }

    private static string? BuscarPrimerExcelCsv(string directorio, string? archivoPreferido = null)
    {
        if (!Directory.Exists(directorio))
            return null;

        var todos = Directory.GetFiles(directorio, "*.xlsx")
            .Concat(Directory.GetFiles(directorio, "*.csv"))
            .OrderBy(f => f, StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (todos.Count == 0)
            return null;

        if (!string.IsNullOrWhiteSpace(archivoPreferido))
        {
            var baseName = Path.GetFileNameWithoutExtension(archivoPreferido.Trim());
            var coincide = todos.FirstOrDefault(f =>
                Path.GetFileNameWithoutExtension(f).Equals(baseName, StringComparison.OrdinalIgnoreCase));
            if (coincide is not null)
                return coincide;
        }

        return todos[0];
    }

    private static IEnumerable<string> ListarPdfsEvidencia(string carpeta, AnexoItem item)
    {
        if (string.IsNullOrWhiteSpace(item.CarpetaEvidencias))
            return [];

        var sub = Path.Combine(carpeta, item.CarpetaEvidencias.Trim());
        if (!Directory.Exists(sub))
            return [];

        return Directory.GetFiles(sub, "*.pdf", SearchOption.AllDirectories)
            .OrderBy(f => f, StringComparer.OrdinalIgnoreCase);
    }

    private byte[] ConstruirDocx(
        int numero, string tituloEvidencia, List<string[]>? filasTabla,
        string nombrePlantilla = "anexo_plantilla.docx")
    {
        var plantilla = Path.Combine(_env.ContentRootPath, "plantillas", nombrePlantilla);
        if (!File.Exists(plantilla))
            plantilla = Path.Combine(_env.ContentRootPath, "plantillas", "anexo_plantilla.docx");
        if (!File.Exists(plantilla))
            throw new FileNotFoundException("Plantilla de anexo no encontrada.", plantilla);

        using var ms = new MemoryStream();
        using (var fs = File.OpenRead(plantilla))
            fs.CopyTo(ms);
        ms.Position = 0;

        using (var doc = WordprocessingDocument.Open(ms, true))
        {
            var body = doc.MainDocumentPart!.Document.Body!;

            ReemplazarTitularAnexo(body, numero, tituloEvidencia);
            EliminarParrafosReposPlantilla(body);

            var tabla = body.Descendants<Table>().FirstOrDefault();
            if (filasTabla is { Count: > 0 })
            {
                if (tabla is null)
                {
                    tabla = CrearTablaEnDocumento(body, filasTabla[0].Length);
                    _logger.LogWarning(
                        "Plantilla {P} sin tabla; se insertó una tabla nueva de {C} columnas.",
                        nombrePlantilla, filasTabla[0].Length);
                }

                RellenarTabla(tabla, filasTabla);
                if (EsTablaImplements(filasTabla))
                    AplicarAnchosTablaImplements(tabla);
                else if (EsTablaReuniones(filasTabla))
                    AplicarAnchosTablaReuniones(tabla);
                else if (EsTablaActividades(filasTabla))
                    AplicarAnchosTablaActividades(tabla);
            }
            else if (tabla is not null)
                tabla.Remove();

            doc.MainDocumentPart.Document.Save();
        }

        return ms.ToArray();
    }

    /// <summary>
    /// Antepone una portada "ANEXO {numero}" + título de la evidencia (en su propia página, seguida de
    /// un salto de sección) a un Word ya elaborado por el usuario (bypass de plantilla), para que tenga
    /// la misma portada numerada que los anexos generados desde la plantilla, sin alterar su contenido.
    /// </summary>
    private static byte[] EstamparNumeroAnexoEnWordExistente(byte[] bytes, int numero, string tituloEvidencia)
    {
        using var ms = new MemoryStream();
        ms.Write(bytes, 0, bytes.Length);
        ms.Position = 0;

        using (var doc = WordprocessingDocument.Open(ms, true))
        {
            var body = doc.MainDocumentPart!.Document.Body!;
            AnexoPlantillaImagenesCore.ReemplazarNumeroAnexo(body, numero);
            AnexoPlantillaImagenesCore.InsertarPortadaAnexo(body, numero, tituloEvidencia);
            doc.MainDocumentPart.Document.Save();
        }

        return ms.ToArray();
    }

    private static void ReemplazarTitularAnexo(Body body, int numero, string titulo)
    {
        var tituloMayus = titulo.Trim().ToUpperInvariant();
        var reemplazoAnexo = false;
        var reemplazoTitulo = false;

        foreach (var para in body.Descendants<Paragraph>())
        {
            var texto = ObtenerTextoParrafo(para).Trim();
            if (!reemplazoAnexo && Regex.IsMatch(texto, @"^ANEXO\s+\d+$", RegexOptions.IgnoreCase))
            {
                EstablecerTextoParrafo(para, $"ANEXO {numero}");
                reemplazoAnexo = true;
                continue;
            }

            if (!reemplazoTitulo && reemplazoAnexo && texto.Length > 10)
            {
                EstablecerTextoParrafo(para, tituloMayus);
                reemplazoTitulo = true;
                break;
            }
        }
    }

    /// <summary>Anchos: ID 8%, Título 20%, Fecha 10%, Descripción 34%, Acuerdos 28%.</summary>
    private static void AplicarAnchosTablaReuniones(Table tabla)
    {
        int[] pct = [400, 1000, 500, 1700, 1400];
        int[] dxa = [750, 1875, 940, 3190, 2625];

        var grid = tabla.Elements<TableGrid>().FirstOrDefault();
        if (grid is null)
        {
            grid = new TableGrid();
            tabla.InsertAt(grid, 0);
        }
        else
            grid.RemoveAllChildren<GridColumn>();

        foreach (var w in dxa)
            grid.Append(new GridColumn { Width = w.ToString() });

        foreach (var row in tabla.Elements<TableRow>())
        {
            int col = 0;
            foreach (var cell in row.Elements<TableCell>())
            {
                if (col >= pct.Length) break;

                var tcPr = cell.GetFirstChild<TableCellProperties>();
                if (tcPr is null)
                {
                    tcPr = new TableCellProperties();
                    cell.PrependChild(tcPr);
                }

                tcPr.TableCellWidth = new TableCellWidth
                {
                    Type  = TableWidthUnitValues.Pct,
                    Width = pct[col].ToString(),
                };
                col++;
            }
        }
    }

    private static bool EsTablaReuniones(List<string[]> filas)
    {
        if (filas.Count == 0 || filas[0].Length < 5) return false;
        return filas[0].Any(h => h.Contains("Acuerdos", StringComparison.OrdinalIgnoreCase));
    }

    private static bool EsTablaImplements(List<string[]> filas)
    {
        if (filas.Count == 0 || filas[0].Length != 3) return false;
        return filas[0].Any(h => h.Contains("Fecha (Cierre)", StringComparison.OrdinalIgnoreCase));
    }

    private static bool EsTablaActividades(List<string[]> filas)
    {
        if (filas.Count == 0) return false;
        var h = filas[0];
        return h.Any(x => x.Contains("Work Item", StringComparison.OrdinalIgnoreCase)) ||
               h.Any(x => x.Contains("Assigned To", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Anchos Azure DevOps (7 columnas; pct suma 5000 = 100%).</summary>
    private static void AplicarAnchosTablaActividades(Table tabla)
    {
        // ID | Type | Title | Assigned To | State | Start | Finish
        int[] pct = [380, 380, 1620, 1000, 380, 520, 720];
        int[] dxa = [710, 710, 3030, 1870, 710, 970, 1350];

        var tblPr = tabla.GetFirstChild<TableProperties>();
        if (tblPr is null)
        {
            tblPr = new TableProperties();
            tabla.PrependChild(tblPr);
        }
        tblPr.TableLayout = new TableLayout { Type = TableLayoutValues.Fixed };
        tblPr.TableWidth = new TableWidth { Width = "5000", Type = TableWidthUnitValues.Pct };

        var grid = tabla.Elements<TableGrid>().FirstOrDefault();
        if (grid is null)
        {
            grid = new TableGrid();
            tabla.InsertAt(grid, 0);
        }
        else
            grid.RemoveAllChildren<GridColumn>();

        foreach (var w in dxa)
            grid.Append(new GridColumn { Width = w.ToString() });

        foreach (var row in tabla.Elements<TableRow>())
        {
            int col = 0;
            foreach (var cell in row.Elements<TableCell>())
            {
                if (col >= pct.Length) break;
                var tcPr = cell.GetFirstChild<TableCellProperties>() ?? new TableCellProperties();
                if (cell.GetFirstChild<TableCellProperties>() is null)
                    cell.PrependChild(tcPr);
                tcPr.TableCellWidth = new TableCellWidth
                {
                    Type  = TableWidthUnitValues.Pct,
                    Width = pct[col].ToString(),
                };
                tcPr.TableCellMargin = new TableCellMargin(
                    new LeftMargin { Width = "40", Type = TableWidthUnitValues.Dxa },
                    new RightMargin { Width = "40", Type = TableWidthUnitValues.Dxa },
                    new TopMargin { Width = "20", Type = TableWidthUnitValues.Dxa },
                    new BottomMargin { Width = "20", Type = TableWidthUnitValues.Dxa });
                col++;
            }
        }
    }

    private static void EliminarParrafosReposPlantilla(Body body)
    {
        var marcadores = new[]
        {
            "DATABASE-LEGACY",
            "MSA-BARRERA-EDUCATIVA",
            "MFE-BARRERA-EDUCATIVA",
        };

        foreach (var para in body.Descendants<Paragraph>().ToList())
        {
            var texto = ObtenerTextoParrafo(para);
            if (marcadores.Any(m => texto.Contains(m, StringComparison.OrdinalIgnoreCase)))
                para.Remove();
        }
    }

    /// <summary>ID 10%, Fecha 12%, Descripción 78%.</summary>
    private static void AplicarAnchosTablaImplements(Table tabla)
    {
        int[] pct = [500, 600, 3900];
        int[] dxa = [936, 1123, 7301];

        var grid = tabla.Elements<TableGrid>().FirstOrDefault();
        if (grid is null)
        {
            grid = new TableGrid();
            tabla.InsertAt(grid, 0);
        }
        else
            grid.RemoveAllChildren<GridColumn>();

        foreach (var w in dxa)
            grid.Append(new GridColumn { Width = w.ToString() });

        foreach (var row in tabla.Elements<TableRow>())
        {
            int col = 0;
            foreach (var cell in row.Elements<TableCell>())
            {
                if (col >= pct.Length) break;
                var tcPr = cell.GetFirstChild<TableCellProperties>() ?? new TableCellProperties();
                if (cell.GetFirstChild<TableCellProperties>() is null)
                    cell.PrependChild(tcPr);
                tcPr.TableCellWidth = new TableCellWidth
                {
                    Type  = TableWidthUnitValues.Pct,
                    Width = pct[col].ToString(),
                };
                col++;
            }
        }
    }

    /// <summary>Tabla mínima cuando la plantilla Word no trae <c>w:tbl</c>.</summary>
    private static Table CrearTablaEnDocumento(Body body, int columnas)
    {
        var tabla = new Table();

        var tblPr = new TableProperties(
            new TableBorders(
                new TopBorder { Val = BorderValues.Single, Size = 4 },
                new BottomBorder { Val = BorderValues.Single, Size = 4 },
                new LeftBorder { Val = BorderValues.Single, Size = 4 },
                new RightBorder { Val = BorderValues.Single, Size = 4 },
                new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4 },
                new InsideVerticalBorder { Val = BorderValues.Single, Size = 4 }));
        tabla.AppendChild(tblPr);

        var grid = new TableGrid();
        for (int i = 0; i < columnas; i++)
            grid.Append(new GridColumn { Width = "2400" });
        tabla.AppendChild(grid);

        var fila = new TableRow();
        for (int i = 0; i < columnas; i++)
            fila.Append(new TableCell(new Paragraph(new Run(new Text("")))));
        tabla.AppendChild(fila);

        var paras = body.Elements<Paragraph>().ToList();
        var insertAfter = paras.Count >= 2 ? paras[1] : paras.LastOrDefault();
        if (insertAfter is not null)
            body.InsertAfter(tabla, insertAfter);
        else
            body.Append(tabla);

        return tabla;
    }

    private static void RellenarTabla(Table tabla, List<string[]> filas)
    {
        var filasWord = tabla.Elements<TableRow>().ToList();
        if (filasWord.Count == 0) return;

        var filaPlantillaDatos = filasWord.Count > 1 ? filasWord[1] : filasWord[0];
        var filaPlantillaHdr   = filasWord[0];

        // Eliminar filas existentes
        foreach (var f in filasWord)
            f.Remove();

        var encabezado = filas[0];
        tabla.AppendChild(CrearFilaTabla(encabezado, filaPlantillaHdr, esEncabezado: true));

        for (int r = 1; r < filas.Count; r++)
            tabla.AppendChild(CrearFilaTabla(filas[r], filaPlantillaDatos, esEncabezado: false));
    }

    private static TableRow CrearFilaTabla(string[] valores, TableRow plantilla, bool esEncabezado)
    {
        var celdasPlantilla = plantilla.Elements<TableCell>().ToList();
        var fila = new TableRow();

        if (plantilla.TableRowProperties is not null)
            fila.AppendChild((TableRowProperties)plantilla.TableRowProperties.CloneNode(true));

        var esImplements = valores.Length == 3 &&
            valores[2].Contains(ImplementTextoHelper.SepTituloCuerpo);
        var esActividades = valores.Length >= 7;

        for (int i = 0; i < valores.Length; i++)
        {
            var celdaBase = i < celdasPlantilla.Count ? celdasPlantilla[i] : celdasPlantilla[^1];
            var celda = new TableCell();

            if (celdaBase.TableCellProperties is not null)
            {
                var tcPr = (TableCellProperties)celdaBase.TableCellProperties.CloneNode(true);
                tcPr.TableCellWidth = null;
                celda.AppendChild(tcPr);
            }

            var paraPlantilla = celdaBase.Elements<Paragraph>().FirstOrDefault();
            var runBasePlantilla = paraPlantilla?.Elements<Run>().FirstOrDefault();

            if (esImplements && i == 2 && valores[i].Contains(ImplementTextoHelper.SepTituloCuerpo))
            {
                celda.AppendChild(CrearParrafoDescripcionImplement(valores[i], paraPlantilla, runBasePlantilla));
            }
            else
            {
                var p = new Paragraph();
                if (paraPlantilla?.ParagraphProperties is not null)
                    p.AppendChild((ParagraphProperties)paraPlantilla.ParagraphProperties.CloneNode(true));
                else if (esImplements && i < 2)
                    p.AppendChild(new ParagraphProperties(
                        new Justification { Val = JustificationValues.Center }));
                else if (esActividades && i is 0 or 1 or 4 or 5 or 6)
                    p.AppendChild(new ParagraphProperties(
                        new Justification { Val = JustificationValues.Center }));
                else if (esActividades && i == 3)
                    p.AppendChild(new ParagraphProperties(
                        new Justification { Val = JustificationValues.Left }));

                var run = new Run();
                if (runBasePlantilla?.RunProperties is not null)
                {
                    var rp = (RunProperties)runBasePlantilla.RunProperties.CloneNode(true);
                    if (esActividades && i is 0 or 5 or 6)
                        rp.Append(new NoWrap());
                    if (esEncabezado)
                    {
                        rp.Bold = new Bold();
                        rp.BoldComplexScript = new BoldComplexScript();
                    }
                    run.AppendChild(rp);
                }
                else if (esEncabezado)
                    run.AppendChild(new RunProperties(new Bold(), new BoldComplexScript()));

                run.AppendChild(new Text(valores[i]) { Space = SpaceProcessingModeValues.Preserve });
                p.AppendChild(run);
                celda.AppendChild(p);
            }

            fila.AppendChild(celda);
        }

        return fila;
    }

    private static Paragraph CrearParrafoDescripcionImplement(
        string valorCelda, Paragraph? paraPlantilla, Run? runPlantilla)
    {
        var partes = valorCelda.Split(ImplementTextoHelper.SepTituloCuerpo, 2);
        var titulo = partes[0].Trim();
        var cuerpo = partes.Length > 1 ? partes[1].Trim() : "";

        var p = new Paragraph();
        if (paraPlantilla?.ParagraphProperties is not null)
            p.AppendChild((ParagraphProperties)paraPlantilla.ParagraphProperties.CloneNode(true));

        var runTitulo = new Run(new RunProperties(new Bold(), new BoldComplexScript()));
        runTitulo.AppendChild(new Text($"{titulo}: ") { Space = SpaceProcessingModeValues.Preserve });
        p.AppendChild(runTitulo);

        var runCuerpo = new Run();
        if (runPlantilla?.RunProperties is not null)
            runCuerpo.AppendChild((RunProperties)runPlantilla.RunProperties.CloneNode(true));
        runCuerpo.AppendChild(new Text(cuerpo) { Space = SpaceProcessingModeValues.Preserve });
        p.AppendChild(runCuerpo);

        return p;
    }

    private static string ObtenerTextoParrafo(Paragraph para)
        => string.Concat(para.Descendants<Text>().Select(t => t.Text));

    private static void EstablecerTextoParrafo(Paragraph para, string texto)
    {
        var run = para.Descendants<Run>().FirstOrDefault();
        var props = run?.RunProperties?.CloneNode(true) as RunProperties;

        para.RemoveAllChildren<Run>();
        var nuevoRun = new Run();
        if (props is not null) nuevoRun.AppendChild(props);
        nuevoRun.AppendChild(new Text(texto) { Space = SpaceProcessingModeValues.Preserve });
        para.AppendChild(nuevoRun);
    }
}

public class AnexoGeneracionResult
{
    public bool Ok { get; set; }
    public List<AnexoGeneradoDetalle> Detalles { get; set; } = [];
    public List<string> Errores { get; set; } = [];

    public static AnexoGeneracionResult Error(string msg) =>
        new() { Ok = false, Errores = [msg] };
}

public class AnexoGeneradoDetalle
{
    public int Numero { get; set; }
    public bool Ok { get; set; }
    public string? RutaDocx { get; set; }
    public string? RutaPdf { get; set; }
    public int PdfsAdjuntos { get; set; }
    public string? Error { get; set; }
    public List<string> Avisos { get; set; } = [];
}
