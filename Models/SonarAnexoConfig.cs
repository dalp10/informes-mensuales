namespace InformesMensuales.Models;

/// <summary>Datos editables del reporte SonarQube (ANEXO 6).</summary>
public class SonarAnexoConfig
{
    /// <summary>Fecha del reporte Sonar (independiente de la fecha de emisión del informe).</summary>
    public DateTime FechaEmision { get; set; } = new(2026, 4, 21);

    private static readonly string[] Meses =
        ["", "enero", "febrero", "marzo", "abril", "mayo", "junio",
         "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];

    /// <summary>Texto para «FECHA DE EMISIÓN:» (ej. 21 de abril de 2026).</summary>
    public string FechaEmisionTexto =>
        $"{FechaEmision.Day} de {Meses[FechaEmision.Month]} de {FechaEmision.Year}";

    public string Proyecto { get; set; } =
        "SI0098-SIAGIE-MSA-BARRERA-EDUCATIVA-QA";

    public string Referencia { get; set; } =
        "RFC-2025-011 - Implementación de Barreras Educativas";

    /// <summary>Texto corto usado en párrafos (ej. RFC-2025-011).</summary>
    public string ReferenciaCorta { get; set; } = "RFC-2025-011";

    public string Responsable { get; set; } = "Dayer Arturo Lopez Piña";

    public string Modalidad { get; set; } = "Orden de Servicio";

    /// <summary>Si está activo, se usa <see cref="RutaWordExistente"/> tal cual (con su propio formato)
    /// en vez de generar el ANEXO 6 desde la plantilla + imágenes.</summary>
    public bool UsarWordExistente { get; set; }

    /// <summary>Ruta del .docx ya elaborado por el usuario para el ANEXO 6.</summary>
    public string RutaWordExistente { get; set; } = "";
}
