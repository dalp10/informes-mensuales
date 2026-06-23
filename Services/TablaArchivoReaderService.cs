using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace InformesMensuales.Services;

/// <summary>
/// Lee la primera hoja de un Excel (.xlsx) o CSV y devuelve filas de texto para tablas de anexos.
/// </summary>
public class TablaArchivoReaderService
{
    private readonly ILogger<TablaArchivoReaderService> _logger;

    public TablaArchivoReaderService(ILogger<TablaArchivoReaderService> logger)
        => _logger = logger;

    public TablaArchivoResult Leer(string rutaArchivo)
    {
        if (!File.Exists(rutaArchivo))
            return TablaArchivoResult.Fallo($"No se encontró el archivo: {rutaArchivo}");

        try
        {
            var bytes = LeerBytesCompartidos(rutaArchivo);
            if (bytes is null || bytes.Length == 0)
                return TablaArchivoResult.Fallo(
                    "No se pudo leer el archivo (cierra Excel si lo tienes abierto e intenta de nuevo).");

            var ext = Path.GetExtension(rutaArchivo).ToLowerInvariant();
            return ext switch
            {
                ".csv"  => LeerCsv(bytes),
                ".xlsx" or ".xlsm" => LeerExcel(bytes),
                _ => TablaArchivoResult.Fallo($"Formato no soportado: {ext}")
            };
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error leyendo tabla {Ruta}", rutaArchivo);
            return TablaArchivoResult.Fallo(
                $"{ex.Message} (cierra el archivo en Excel si está abierto).");
        }
    }

    /// <summary>Permite leer aunque Excel tenga el archivo abierto.</summary>
    private static byte[]? LeerBytesCompartidos(string ruta)
    {
        try
        {
            using var fs = new FileStream(
                ruta,
                FileMode.Open,
                FileAccess.Read,
                FileShare.ReadWrite | FileShare.Delete);
            using var ms = new MemoryStream();
            fs.CopyTo(ms);
            return ms.ToArray();
        }
        catch (IOException ex)
        {
            throw new IOException(
                "El archivo está en uso. Guarda y cierra Excel, o copia Actividades.csv a otra carpeta.", ex);
        }
    }

    private static TablaArchivoResult LeerExcel(byte[] bytes)
    {
        using var ms = new MemoryStream(bytes);
        using var wb = new XLWorkbook(ms);
        var ws = wb.Worksheets.FirstOrDefault(w => w.Visibility == XLWorksheetVisibility.Visible)
                 ?? wb.Worksheet(1);

        var lastRow = ws.LastRowUsed()?.RowNumber() ?? 0;
        var lastCol = ws.LastColumnUsed()?.ColumnNumber() ?? 0;
        if (lastRow == 0 || lastCol == 0)
            return TablaArchivoResult.Fallo("La hoja de Excel está vacía.");

        var filas = new List<string[]>();
        HashSet<int>? columnasFecha = null;

        for (int r = 1; r <= lastRow; r++)
        {
            var celdas = new string[lastCol];
            var vacia = true;
            for (int c = 1; c <= lastCol; c++)
            {
                var cell = ws.Cell(r, c);
                var val = ObtenerTextoCelda(cell, columnasFecha?.Contains(c - 1) == true);
                celdas[c - 1] = val;
                if (!string.IsNullOrEmpty(val)) vacia = false;
            }

            if (!vacia)
            {
                filas.Add(celdas);
                if (columnasFecha is null && filas.Count == 1)
                    columnasFecha = DetectarColumnasFecha(celdas);
            }
        }

        return TablaArchivoResult.Exito(NormalizarFilasExportacion(filas));
    }

    /// <summary>Encabezados típicos de Azure DevOps y resúmenes de anexos.</summary>
    private static HashSet<int> DetectarColumnasFecha(string[] encabezados)
    {
        var indices = new HashSet<int>();
        for (int i = 0; i < encabezados.Length; i++)
        {
            var h = encabezados[i].Trim().ToLowerInvariant();
            if (h.Contains("fecha") || h.Contains("date"))
                indices.Add(i);
        }
        return indices;
    }

    private static string ObtenerTextoCelda(IXLCell cell, bool columnaEsFecha)
    {
        if (columnaEsFecha || EsCeldaFecha(cell))
        {
            var soloFecha = IntentarLeerSoloFecha(cell);
            if (soloFecha is not null)
                return soloFecha;
        }

        var texto = cell.GetFormattedString().Trim();
        if (string.IsNullOrEmpty(texto))
            texto = cell.GetString().Trim();

        if (columnaEsFecha || PareceFechaConHora(texto))
            return ExtraerSoloFecha(texto);

        return texto;
    }

    private static bool EsCeldaFecha(IXLCell cell)
    {
        if (cell.DataType == XLDataType.DateTime)
            return true;

        if (cell.DataType == XLDataType.Number)
        {
            var fmt = cell.Style.DateFormat.Format;
            if (!string.IsNullOrWhiteSpace(fmt) &&
                fmt.Contains('d', StringComparison.OrdinalIgnoreCase) &&
                fmt.Contains('y', StringComparison.OrdinalIgnoreCase))
                return true;
        }

        return false;
    }

    private static string? IntentarLeerSoloFecha(IXLCell cell)
    {
        if (cell.TryGetValue(out DateTime fecha))
            return FormatearSoloFecha(fecha);

        if (cell.DataType == XLDataType.Number && cell.TryGetValue(out double serial))
        {
            try
            {
                if (serial is > 0 and < 2958466) // rango válido OADate
                    return FormatearSoloFecha(DateTime.FromOADate(serial));
            }
            catch { /* ignorar */ }
        }

        return null;
    }

    private static string FormatearSoloFecha(DateTime fecha)
    {
        var d = fecha.Date;
        // Mismo estilo que el anexo manual: 1/04/2026
        return d.ToString("d/M/yyyy", CultureInfo.InvariantCulture);
    }

    private static bool PareceFechaConHora(string texto)
    {
        if (string.IsNullOrWhiteSpace(texto)) return false;
        return Regex.IsMatch(texto, @"\d{1,2}/\d{1,2}/\d{4}\s+\d") ||
               Regex.IsMatch(texto, @"\d{4}-\d{2}-\d{2}[T\s]\d{2}:") ||
               Regex.IsMatch(texto, @"\d{1,2}/\d{1,2}/\d{4}\s+\d{1,2}:\d{2}");
    }

    private static string ExtraerSoloFecha(string texto)
    {
        if (DateTime.TryParse(texto, CultureInfo.GetCultureInfo("es-PE"),
                DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.AssumeLocal, out var dt))
            return FormatearSoloFecha(dt);

        if (DateTime.TryParse(texto, CultureInfo.InvariantCulture,
                DateTimeStyles.AllowWhiteSpaces, out dt))
            return FormatearSoloFecha(dt);

        var m = Regex.Match(texto, @"(\d{1,2}/\d{1,2}/\d{4})");
        if (m.Success)
            return m.Groups[1].Value;

        m = Regex.Match(texto, @"(\d{4}-\d{2}-\d{2})");
        if (m.Success && DateTime.TryParseExact(m.Groups[1].Value, "yyyy-MM-dd",
                CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
            return FormatearSoloFecha(dt);

        return texto;
    }

    private static TablaArchivoResult LeerCsv(byte[] bytes)
    {
        var encoding = DetectarEncodingCsv(bytes);
        var texto = encoding.GetString(bytes).TrimStart('\uFEFF');

        var filas = new List<string[]>();
        char? separador = null;

        foreach (var line in texto.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            separador ??= DetectarSeparadorCsv(line);
            var fila = ParseCsvLine(line, separador.Value);
            filas.Add(fila);
        }

        filas = CorregirFilasUnaSolaColumna(filas);

        if (filas.Count > 0)
        {
            var columnasFecha = DetectarColumnasFecha(filas[0]);
            for (int r = 1; r < filas.Count; r++)
            {
                for (int c = 0; c < filas[r].Length; c++)
                {
                    if (columnasFecha.Contains(c))
                        filas[r][c] = ExtraerSoloFecha(filas[r][c]);
                }
            }
        }

        return filas.Count == 0
            ? TablaArchivoResult.Fallo("El CSV está vacío.")
            : TablaArchivoResult.Exito(NormalizarFilasExportacion(filas));
    }

    /// <summary>Azure DevOps: quita dominio en &lt;...&gt; de Assigned To.</summary>
    private static List<string[]> NormalizarFilasExportacion(List<string[]> filas)
    {
        if (filas.Count == 0) return filas;

        var colAsignado = -1;
        for (int i = 0; i < filas[0].Length; i++)
        {
            if (filas[0][i].Contains("Assigned", StringComparison.OrdinalIgnoreCase))
            {
                colAsignado = i;
                break;
            }
        }

        if (colAsignado < 0) return filas;

        for (int r = 1; r < filas.Count; r++)
        {
            if (colAsignado < filas[r].Length)
                filas[r][colAsignado] = LimpiarAssignedTo(filas[r][colAsignado]);
        }

        return filas;
    }

    private static string LimpiarAssignedTo(string texto)
    {
        if (string.IsNullOrWhiteSpace(texto)) return texto;
        texto = Regex.Replace(texto, @"<[^>]+>", "");
        return Regex.Replace(texto, @"\s+", " ").Trim();
    }

    private static Encoding DetectarEncodingCsv(byte[] bytes)
    {
        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
            return Encoding.UTF8;
        if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
            return Encoding.Unicode;
        if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
            return Encoding.BigEndianUnicode;
        return Encoding.UTF8;
    }

    /// <summary>Si Excel abrió el CSV en una sola columna, reparsear por , o ;.</summary>
    private static List<string[]> CorregirFilasUnaSolaColumna(List<string[]> filas)
    {
        if (filas.Count == 0 || filas[0].Length > 1)
            return filas;

        var primera = filas[0][0];
        if (!primera.Contains(',') && !primera.Contains(';'))
            return filas;

        var sep = DetectarSeparadorCsv(primera);
        return filas
            .Select(f => ParseCsvLine(f[0], sep))
            .Where(f => f.Any(c => !string.IsNullOrWhiteSpace(c)))
            .ToList();
    }

    private static char DetectarSeparadorCsv(string primeraLinea)
    {
        var comas = ContarSeparador(primeraLinea, ',');
        var puntosComa = ContarSeparador(primeraLinea, ';');
        return puntosComa > comas ? ';' : ',';
    }

    private static int ContarSeparador(string linea, char sep)
    {
        var count = 0;
        var entreComillas = false;
        for (int i = 0; i < linea.Length; i++)
        {
            if (linea[i] == '"')
                entreComillas = !entreComillas;
            else if (linea[i] == sep && !entreComillas)
                count++;
        }
        return count;
    }

    private static string[] ParseCsvLine(string line, char separador = ',')
    {
        var campos = new List<string>();
        var actual = new StringBuilder();
        var entreComillas = false;

        for (int i = 0; i < line.Length; i++)
        {
            var ch = line[i];
            if (ch == '"')
            {
                if (entreComillas && i + 1 < line.Length && line[i + 1] == '"')
                {
                    actual.Append('"');
                    i++;
                }
                else entreComillas = !entreComillas;
            }
            else if (ch == separador && !entreComillas)
            {
                campos.Add(actual.ToString().Trim());
                actual.Clear();
            }
            else actual.Append(ch);
        }
        campos.Add(actual.ToString().Trim());
        return campos.ToArray();
    }
}

public class TablaArchivoResult
{
    public List<string[]> Filas { get; private set; } = [];
    public string? Error { get; private set; }
    public bool Ok => Error is null;

    public static TablaArchivoResult Exito(List<string[]> filas) =>
        new() { Filas = filas };

    public static TablaArchivoResult Fallo(string msg) =>
        new() { Error = msg };
}
