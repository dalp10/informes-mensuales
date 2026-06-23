using ClosedXML.Excel;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

/// <summary>
/// Lee archivos Excel (.xlsx) y extrae los datos a los modelos del informe.
/// Convención: La hoja "Ventas" y la hoja "Gastos" deben tener encabezados
/// en la fila 1 y datos desde la fila 2.
/// </summary>
public class ExcelReaderService
{
    private readonly ILogger<ExcelReaderService> _logger;

    public ExcelReaderService(ILogger<ExcelReaderService> logger)
        => _logger = logger;

    // ─────────────────────────────────────────────────────────────────
    //  API pública
    // ─────────────────────────────────────────────────────────────────

    public async Task<ExcelResult> LeerAsync(Stream stream)
    {
        return await Task.Run(() => Leer(stream));
    }

    public ExcelResult Leer(Stream stream)
    {
        var result = new ExcelResult();
        try
        {
            using var wb = new XLWorkbook(stream);

            // Intentar leer hoja de Ventas
            if (wb.TryGetWorksheet("Ventas", out var wsVentas))
                result.Ventas = LeerVentas(wsVentas);
            else if (wb.Worksheets.Count >= 1)
                result.Ventas = LeerVentas(wb.Worksheet(1)); // primera hoja como fallback

            // Intentar leer hoja de Gastos
            if (wb.TryGetWorksheet("Gastos", out var wsGastos))
                result.Gastos = LeerGastos(wsGastos);
            else if (wb.Worksheets.Count >= 2)
                result.Gastos = LeerGastos(wb.Worksheet(2));

            // Calcular totales
            result.TotalVentas = result.Ventas.Sum(v => v.Monto);
            result.TotalGastos = result.Gastos.Sum(g => g.Monto);

            _logger.LogInformation("Excel leído: {Ventas} ventas, {Gastos} gastos",
                result.Ventas.Count, result.Gastos.Count);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error al leer Excel");
            result.Error = ex.Message;
        }
        return result;
    }

    // ─────────────────────────────────────────────────────────────────
    //  Parseo interno
    // ─────────────────────────────────────────────────────────────────

    private List<FilaVenta> LeerVentas(IXLWorksheet ws)
    {
        var lista = new List<FilaVenta>();
        // Detectar columnas por encabezado (case-insensitive)
        var encabezados = ObtenerEncabezados(ws);

        var lastRow = ws.LastRowUsed()?.RowNumber() ?? 1;
        for (int row = 2; row <= lastRow; row++)
        {
            var fila = new FilaVenta
            {
                Descripcion = GetCellStr(ws, row, encabezados, "descripcion", "producto", "concepto", "item"),
                Categoria   = GetCellStr(ws, row, encabezados, "categoria", "tipo", "rubro"),
                Monto       = GetCellDecimal(ws, row, encabezados, "monto", "importe", "total", "precio", "venta"),
                Fecha       = GetCellStr(ws, row, encabezados, "fecha", "date"),
            };

            if (string.IsNullOrWhiteSpace(fila.Descripcion) && fila.Monto == 0) continue;
            lista.Add(fila);
        }
        return lista;
    }

    private List<FilaGasto> LeerGastos(IXLWorksheet ws)
    {
        var lista = new List<FilaGasto>();
        var encabezados = ObtenerEncabezados(ws);

        var lastRow = ws.LastRowUsed()?.RowNumber() ?? 1;
        for (int row = 2; row <= lastRow; row++)
        {
            var fila = new FilaGasto
            {
                Descripcion  = GetCellStr(ws, row, encabezados, "descripcion", "concepto", "item", "detalle"),
                Proveedor    = GetCellStr(ws, row, encabezados, "proveedor", "empresa", "emisor"),
                Monto        = GetCellDecimal(ws, row, encabezados, "monto", "importe", "total", "gasto"),
                Comprobante  = GetCellStr(ws, row, encabezados, "comprobante", "numero", "ruc", "factura"),
            };

            if (string.IsNullOrWhiteSpace(fila.Descripcion) && fila.Monto == 0) continue;
            lista.Add(fila);
        }
        return lista;
    }

    // ─────────────────────────────────────────────────────────────────
    //  Helpers
    // ─────────────────────────────────────────────────────────────────

    /// <summary>Devuelve diccionario: nombre_normalizado → número de columna</summary>
    private Dictionary<string, int> ObtenerEncabezados(IXLWorksheet ws)
    {
        var dict = new Dictionary<string, int>();
        var lastCol = ws.LastColumnUsed()?.ColumnNumber() ?? 1;
        for (int col = 1; col <= lastCol; col++)
        {
            var header = ws.Cell(1, col).GetString().Trim().ToLowerInvariant()
                           .Replace(" ", "").Replace("_", "");
            if (!string.IsNullOrEmpty(header))
                dict[header] = col;
        }
        return dict;
    }

    private string GetCellStr(IXLWorksheet ws, int row,
        Dictionary<string, int> headers, params string[] candidates)
    {
        foreach (var c in candidates)
        {
            var key = c.ToLowerInvariant();
            if (headers.TryGetValue(key, out var col))
                return ws.Cell(row, col).GetString().Trim();
        }
        return "";
    }

    private decimal GetCellDecimal(IXLWorksheet ws, int row,
        Dictionary<string, int> headers, params string[] candidates)
    {
        foreach (var c in candidates)
        {
            var key = c.ToLowerInvariant();
            if (headers.TryGetValue(key, out var col))
            {
                var cell = ws.Cell(row, col);
                if (cell.TryGetValue<decimal>(out var val)) return val;
                if (decimal.TryParse(cell.GetString().Replace(",", "."),
                    System.Globalization.NumberStyles.Any,
                    System.Globalization.CultureInfo.InvariantCulture, out var parsed))
                    return parsed;
            }
        }
        return 0;
    }
}

public class ExcelResult
{
    public List<FilaVenta>  Ventas      { get; set; } = [];
    public List<FilaGasto>  Gastos      { get; set; } = [];
    public decimal          TotalVentas { get; set; }
    public decimal          TotalGastos { get; set; }
    public string?          Error       { get; set; }
    public bool             Ok          => Error is null;
}
