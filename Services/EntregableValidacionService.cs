using System.Text.RegularExpressions;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

public class EntregableValidacionService
{
    private static readonly Regex RxSoloDigitos = new(@"^\d+$", RegexOptions.Compiled);

    public ValidacionFormularioResult ValidarFormulario(MineduDatos datos, bool requiereSinad = false)
    {
        var errores = new List<string>();

        if (string.IsNullOrWhiteSpace(datos.CarpetaEntregable))
            errores.Add("Indica la carpeta del entregable.");

        if (string.IsNullOrWhiteSpace(datos.NumeroInforme))
            errores.Add("Indica el N.º de informe.");

        if (string.IsNullOrWhiteSpace(datos.Anio) || datos.Anio.Length != 4 || !RxSoloDigitos.IsMatch(datos.Anio))
            errores.Add("El año debe tener 4 dígitos.");

        if (string.IsNullOrWhiteSpace(datos.NumeroOS))
            errores.Add("Indica el N.º de Orden de Servicio.");
        else if (!RxSoloDigitos.IsMatch(datos.NumeroOS.Trim()))
            errores.Add("N.º OS: solo dígitos.");

        if (requiereSinad && string.IsNullOrWhiteSpace(datos.NumeroSinad))
            errores.Add("Indica el N.º SINAD para el PDF unificado.");

        if (!string.IsNullOrWhiteSpace(datos.NumeroSinad) && !RxSoloDigitos.IsMatch(datos.NumeroSinad.Trim()))
            errores.Add("N.º SINAD: solo dígitos.");

        if (string.IsNullOrWhiteSpace(datos.NombreServicioCorto))
            errores.Add("Indica el nombre corto del servicio (ASUNTO).");

        if (string.IsNullOrWhiteSpace(datos.DescripcionServicio))
            errores.Add("Indica la descripción del servicio.");

        for (var i = 0; i < datos.Evidencias.Count; i++)
        {
            var ev = datos.Evidencias[i];
            if (string.IsNullOrWhiteSpace(ev.Texto))
                errores.Add($"Evidencia {i + 1}: falta la descripción.");
        }

        return new ValidacionFormularioResult
        {
            EsValido = errores.Count == 0,
            Errores  = errores,
        };
    }

    public VerificacionEntregableResult VerificarCarpeta(MineduDatos datos)
    {
        var result = new VerificacionEntregableResult();
        var carpeta = datos.CarpetaEntregable?.Trim() ?? "";

        if (string.IsNullOrWhiteSpace(carpeta))
        {
            result.Items.Add(Item("Carpeta", "No indicada", ChecklistEstado.Error));
            return result;
        }

        if (!Directory.Exists(carpeta))
        {
            result.Items.Add(Item("Carpeta", $"No existe: {carpeta}", ChecklistEstado.Error));
            return result;
        }

        result.CarpetaExiste = true;
        result.Items.Add(Item("Carpeta", carpeta, ChecklistEstado.Ok, carpeta));

        AgregarPdfConversion(result);
        AgregarArchivosRaiz(result, carpeta, datos);
        AgregarEvidencias(result, carpeta, datos);

        return result;
    }

    private static void AgregarPdfConversion(VerificacionEntregableResult result)
    {
        var cap = PdfConversionService.ObtenerCapacidad();
        result.Items.Add(cap.PuedePdf
            ? Item("Conversión PDF", cap.Descripcion, ChecklistEstado.Ok)
            : Item("Conversión PDF", cap.Descripcion + " — Los anexos/documents saldrán en .docx.", ChecklistEstado.Advertencia));
    }

    private static void AgregarArchivosRaiz(VerificacionEntregableResult result, string carpeta, MineduDatos datos)
    {
        var carta = Path.Combine(carpeta, datos.NombreArchivoCartaElevacionPdf);
        var ent = Path.Combine(carpeta, datos.NombreArchivoEntregableProductoPdf);

        result.Items.Add(FileItem("Carta elevación (1)", carta));
        result.Items.Add(FileItem("Entregable producto (8)", ent));

        var csv = Path.Combine(carpeta, "ExcelCSV", ArchivoTablaActividades(datos));
        result.Items.Add(FileItem("Actividades (ExcelCSV)", csv, Path.Combine(carpeta, "ExcelCSV")));
    }

    private static string ArchivoTablaActividades(MineduDatos datos)
    {
        var ev1 = datos.Evidencias.FirstOrDefault();
        return string.IsNullOrWhiteSpace(ev1?.ArchivoTabla) ? "Actividades.csv" : ev1.ArchivoTabla.Trim();
    }

    private static void AgregarEvidencias(VerificacionEntregableResult result, string carpeta, MineduDatos datos)
    {
        for (var i = 0; i < datos.Evidencias.Count; i++)
        {
            var n = i + 1;
            var ev = datos.Evidencias[i];

            switch (ev.FuenteTabla)
            {
                case FuenteTablaAnexo.Excel:
                    VerificarExcel(result, carpeta, ev, n);
                    break;
                case FuenteTablaAnexo.PdfReuniones:
                case FuenteTablaAnexo.PdfImplements:
                case FuenteTablaAnexo.PdfUnitTest:
                    VerificarPdfCarpeta(result, carpeta, ev, n);
                    break;
                case FuenteTablaAnexo.SonarImagenes:
                    VerificarImagenes(result, carpeta, ev.CarpetaEvidencias, n, "Sonar");
                    break;
                case FuenteTablaAnexo.GitImagenes:
                    VerificarImagenes(result, carpeta, ev.CarpetaEvidencias, n, "Git");
                    break;
                case FuenteTablaAnexo.SoloPdfsEvidencia:
                    VerificarPdfCarpeta(result, carpeta, ev, n);
                    break;
            }

            var anexo = Path.Combine(carpeta, $"ANEXO {n}.pdf");
            result.Items.Add(FileItem($"ANEXO {n}.pdf (generado)", anexo));
        }
    }

    private static void VerificarExcel(VerificacionEntregableResult result, string carpeta, AnexoItem ev, int n)
    {
        if (!ev.IncluirTabla)
        {
            result.Items.Add(Item($"Anexo {n} tabla", "Sin tabla (configurado)", ChecklistEstado.Info));
            return;
        }

        var dirs = new List<string>();
        if (!string.IsNullOrWhiteSpace(ev.CarpetaTabla))
            dirs.Add(Path.Combine(carpeta, AnexoGeneratorService.NormalizarCarpetaTabla(ev.CarpetaTabla)));
        else
        {
            dirs.Add(Path.Combine(carpeta, "ExcelCSV"));
            dirs.Add(carpeta);
        }

        var archivo = ev.ArchivoTabla.Trim();
        string? rutaEncontrada = null;
        string ultimoDir = dirs[^1];

        foreach (var dir in dirs)
        {
            ultimoDir = dir;
            var ruta = Path.Combine(dir, archivo);
            if (!File.Exists(ruta) && !string.IsNullOrWhiteSpace(ev.ArchivoTabla))
            {
                var baseName = Path.GetFileNameWithoutExtension(archivo);
                ruta = Path.Combine(dir, baseName + ".csv");
                if (!File.Exists(ruta))
                    ruta = Path.Combine(dir, baseName + ".xlsx");
            }

            if (File.Exists(ruta))
            {
                rutaEncontrada = ruta;
                break;
            }
        }

        if (rutaEncontrada is not null)
            result.Items.Add(Item($"Anexo {n} ExcelCSV", Path.GetFileName(rutaEncontrada), ChecklistEstado.Ok, rutaEncontrada));
        else
            result.Items.Add(Item($"Anexo {n} ExcelCSV",
                $"Falta en {ultimoDir}", ChecklistEstado.Error, ultimoDir));

        if (!string.IsNullOrWhiteSpace(ev.CarpetaEvidencias))
            VerificarPdfCarpeta(result, carpeta, ev, n, soloEvidencia: true);
    }

    private static void VerificarPdfCarpeta(
        VerificacionEntregableResult result, string carpeta, AnexoItem ev, int n, bool soloEvidencia = false)
    {
        if (string.IsNullOrWhiteSpace(ev.CarpetaEvidencias))
        {
            if (!soloEvidencia)
                result.Items.Add(Item($"Anexo {n} PDFs", "Sin carpeta de evidencia", ChecklistEstado.Advertencia));
            return;
        }

        var sub = Path.Combine(carpeta, ev.CarpetaEvidencias.Trim());
        if (!Directory.Exists(sub))
        {
            result.Items.Add(Item($"Anexo {n} carpeta {ev.CarpetaEvidencias}", "No existe", ChecklistEstado.Error, sub));
            return;
        }

        var pdfs = Directory.GetFiles(sub, "*.pdf", SearchOption.AllDirectories).Length;
        var titulo = soloEvidencia ? $"Anexo {n} PDFs ({ev.CarpetaEvidencias})" : $"Anexo {n} PDFs ({ev.CarpetaEvidencias})";
        result.Items.Add(pdfs > 0
            ? Item(titulo, $"{pdfs} archivo(s)", ChecklistEstado.Ok, sub)
            : Item(titulo, "Sin PDFs", ChecklistEstado.Advertencia, sub));
    }

    private static void VerificarImagenes(
        VerificacionEntregableResult result, string carpeta, string subcarpeta, int n, string etiqueta)
    {
        if (string.IsNullOrWhiteSpace(subcarpeta))
        {
            result.Items.Add(Item($"Anexo {n} {etiqueta}", "Sin carpeta", ChecklistEstado.Advertencia));
            return;
        }

        var sub = Path.Combine(carpeta, subcarpeta.Trim());
        if (!Directory.Exists(sub))
        {
            result.Items.Add(Item($"Anexo {n} {etiqueta}", "Carpeta no existe", ChecklistEstado.Error));
            return;
        }

        var imgs = Directory.GetFiles(sub, "*.*", SearchOption.TopDirectoryOnly)
            .Count(f => f.EndsWith(".png", StringComparison.OrdinalIgnoreCase) ||
                        f.EndsWith(".jpg", StringComparison.OrdinalIgnoreCase) ||
                        f.EndsWith(".jpeg", StringComparison.OrdinalIgnoreCase) ||
                        f.EndsWith(".webp", StringComparison.OrdinalIgnoreCase));

        result.Items.Add(imgs > 0
            ? Item($"Anexo {n} {etiqueta}", $"{imgs} imagen(es)", ChecklistEstado.Ok)
            : Item($"Anexo {n} {etiqueta}", "Sin imágenes (se usa plantilla)", ChecklistEstado.Advertencia));
    }

    private static ChecklistItem FileItem(string titulo, string ruta, string? rutaCarpetaSiFalta = null) =>
        File.Exists(ruta)
            ? Item(titulo, Path.GetFileName(ruta), ChecklistEstado.Ok, ruta)
            : Item(titulo, "No generado aún", ChecklistEstado.Advertencia, rutaCarpetaSiFalta ?? Path.GetDirectoryName(ruta));

    private static ChecklistItem Item(string titulo, string detalle, ChecklistEstado estado, string? rutaAbrir = null) =>
        new() { Titulo = titulo, Detalle = detalle, Estado = estado, RutaAbrir = rutaAbrir };
}
