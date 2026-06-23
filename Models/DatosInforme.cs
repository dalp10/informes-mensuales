namespace InformesMensuales.Models;

/// <summary>
/// Modelo principal con todos los datos que se inyectarán en la plantilla Word.
/// Cada propiedad corresponde a un {{PLACEHOLDER}} en el .docx.
/// </summary>
public class DatosInforme
{
    // ──────────────────────── Datos de cabecera ────────────────────────
    public string Empresa    { get; set; } = "";
    public string Mes        { get; set; } = "";
    public string Año        { get; set; } = "";
    public string Responsable{ get; set; } = "";
    public string Fecha      { get; set; } = DateTime.Now.ToString("dd/MM/yyyy");

    // ──────────────────────── Resumen numérico (del Excel) ─────────────
    public decimal TotalVentas   { get; set; }
    public decimal TotalGastos   { get; set; }
    public decimal Utilidad      => TotalVentas - TotalGastos;
    public string  UtilidadStr   => Utilidad.ToString("N2");
    public string  TotalVentasStr=> TotalVentas.ToString("N2");
    public string  TotalGastosStr=> TotalGastos.ToString("N2");

    // ──────────────────────── Tablas del Excel ─────────────────────────
    /// <summary>Filas de la tabla de ventas. Marcador en Word: {{#VENTAS}}...{{/VENTAS}}</summary>
    public List<FilaVenta>   Ventas   { get; set; } = [];

    /// <summary>Filas de la tabla de gastos. Marcador en Word: {{#GASTOS}}...{{/GASTOS}}</summary>
    public List<FilaGasto>   Gastos   { get; set; } = [];

    // ──────────────────────── Texto extraído del PDF ───────────────────
    public string ResumenPdf    { get; set; } = "";
    public string Observaciones { get; set; } = "";

    // ──────────────────────── Imágenes del PDF ─────────────────────────
    /// <summary>Imágenes en bytes para insertar. Marcadores: {{IMAGEN_1}}, {{IMAGEN_2}}</summary>
    public List<byte[]> ImagenesPdf { get; set; } = [];
}

public class FilaVenta
{
    public string  Descripcion { get; set; } = "";
    public string  Categoria   { get; set; } = "";
    public decimal Monto       { get; set; }
    public string  MontoStr    => Monto.ToString("N2");
    public string  Fecha       { get; set; } = "";
}

public class FilaGasto
{
    public string  Descripcion { get; set; } = "";
    public string  Proveedor   { get; set; } = "";
    public decimal Monto       { get; set; }
    public string  MontoStr    => Monto.ToString("N2");
    public string  Comprobante { get; set; } = "";
}
