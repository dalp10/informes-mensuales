using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

public class EmpaquetadoEntregableService
{
    public EmpaquetadoResult CrearZip(MineduDatos datos, IReadOnlyList<PdfUnificadoItem>? pdfSeleccion = null)
    {
        var result = new EmpaquetadoResult();
        var carpeta = datos.CarpetaEntregable?.Trim() ?? "";
        if (string.IsNullOrWhiteSpace(carpeta) || !Directory.Exists(carpeta))
        {
            result.Error = "La carpeta del entregable no existe.";
            return result;
        }

        var nombreZip = $"{datos.NombreArchivoEntregableUnificado}.zip";
        var rutaZip = Path.Combine(carpeta, nombreZip);

        var archivos = new List<string>();

        void AgregarSiExiste(string nombre)
        {
            var p = Path.Combine(carpeta, nombre);
            if (File.Exists(p))
                archivos.Add(p);
        }

        AgregarSiExiste(datos.NombreArchivoCartaElevacionPdf);
        AgregarSiExiste(datos.NombreArchivoEntregableProductoPdf);
        AgregarSiExiste($"{datos.NombreArchivoEntregableUnificado}.pdf");
        AgregarSiExiste($"{datos.NombreArchivoUnificadoPersonal}.pdf");

        if (pdfSeleccion is { Count: > 0 })
        {
            foreach (var item in pdfSeleccion.Where(x => x.Incluido && File.Exists(x.Ruta)))
                if (!archivos.Contains(item.Ruta, StringComparer.OrdinalIgnoreCase))
                    archivos.Add(item.Ruta);
        }
        else
        {
            archivos.AddRange(Directory.GetFiles(carpeta, "*.pdf", SearchOption.TopDirectoryOnly));
        }

        archivos = archivos.Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(Path.GetFileName).ToList();
        if (archivos.Count == 0)
        {
            result.Error = "No hay PDFs para empaquetar.";
            return result;
        }

        if (File.Exists(rutaZip))
            File.Delete(rutaZip);

        var rutaManifest = Path.Combine(carpeta, "manifest-entregable.txt");
        var manifest = ConstruirManifest(archivos);
        File.WriteAllText(rutaManifest, manifest, Encoding.UTF8);

        using (var zip = ZipFile.Open(rutaZip, ZipArchiveMode.Create))
        {
            foreach (var archivo in archivos)
            {
                zip.CreateEntryFromFile(archivo, Path.GetFileName(archivo), CompressionLevel.Optimal);
                result.Incluidos.Add(Path.GetFileName(archivo));
            }
            zip.CreateEntryFromFile(rutaManifest, Path.GetFileName(rutaManifest), CompressionLevel.Optimal);
        }

        result.Ok = true;
        result.RutaZip = rutaZip;
        result.RutaManifest = rutaManifest;
        return result;
    }

    private static string ConstruirManifest(List<string> archivos)
    {
        var sb = new StringBuilder();
        sb.AppendLine($"# Manifest entregable generado: {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
        sb.AppendLine("# SHA256  archivo");
        foreach (var archivo in archivos.OrderBy(Path.GetFileName, StringComparer.OrdinalIgnoreCase))
        {
            var hash = SHA256.HashData(File.ReadAllBytes(archivo));
            var hex = Convert.ToHexString(hash).ToLowerInvariant();
            sb.AppendLine($"{hex}  {Path.GetFileName(archivo)}");
        }
        return sb.ToString();
    }
}

public class EmpaquetadoResult
{
    public bool Ok { get; set; }
    public string? Error { get; set; }
    public string? RutaZip { get; set; }
    public string? RutaManifest { get; set; }
    public List<string> Incluidos { get; set; } = [];
}
