namespace InformesMensuales.Models;

/// <summary>
/// Datos que cambian cada mes en los informes MINEDU.
/// Todos los campos se mapean a partes específicas de los documentos Word.
/// </summary>
public class MineduDatos
{
    // ──────────────────────── Datos de la Orden de Servicio ────────────────
    /// <summary>Número de la Orden de Servicio, ej: "0003492"</summary>
    public string NumeroOS { get; set; } = "0003492";

    /// <summary>Número SINAD para el PDF unificado, ej: "0346458"</summary>
    public string NumeroSinad { get; set; } = "";

    /// <summary>Año del informe, ej: "2026"</summary>
    public string Anio { get; set; } = DateTime.Now.Year.ToString();

    // ──────────────────────── Datos del Informe ────────────────────────────
    /// <summary>Número de informe con ceros, ej: "001", "002", "003"</summary>
    public string NumeroInforme { get; set; } = "001";

    /// <summary>Número del entregable: 1=Primer, 2=Segundo, 3=Tercer, etc.</summary>
    public int NumeroEntregable { get; set; } = 1;

    /// <summary>Fecha en que se emite el informe (firma)</summary>
    public DateTime FechaEmision { get; set; } = DateTime.Today;

    /// <summary>Fecha en que se notificó la Orden de Servicio</summary>
    public DateTime FechaNotificacionOS { get; set; } = DateTime.Today.AddMonths(-1);

    // ──────────────────────── Repositorios GIT ─────────────────────────────
    /// <summary>Lista de repositorios GIT del entregable (nombre + URL)</summary>
    public List<GitRepo> Repositorios { get; set; } =
    [
        new GitRepo { Nombre = "DATABASE-LEGACY",      Url = "" },
        new GitRepo { Nombre = "MSA-BARRERA-EDUCATIVA", Url = "" },
        new GitRepo { Nombre = "MFE-BARRERA-EDUCATIVA", Url = "" },
    ];

    // ──────────────────────── Slogan del año ──────────────────────────────
    /// <summary>
    /// Slogan oficial del año (aparece en el encabezado/header de ambos documentos).
    /// Cambia cada año por decreto gubernamental.
    /// Ej 2026: "Año de la Esperanza y el Fortalecimiento de la Democracia"
    /// </summary>
    public string SloganAnio { get; set; } =
        "Año de la Esperanza y el Fortalecimiento de la Democracia";

    // ──────────────────────── Servicio (nombre corto para ASUNTO) ─────────
    /// <summary>
    /// Nombre corto del servicio para la línea ASUNTO del Doc1.
    /// Aparece como "Entregable del [NombreServicioCorto],"
    /// </summary>
    public string NombreServicioCorto { get; set; } =
        "SERVICIO DE DESARROLLO DE SOFTWARE";

    // ──────────────────────── Descripción del Servicio ────────────────────
    /// <summary>
    /// Nombre/descripción COMPLETA del servicio (mixto).
    /// Se inserta en negrita entre comillas en Doc1 y en MAYÚSCULAS en Doc2.
    /// </summary>
    public string DescripcionServicio { get; set; } =
        "Servicio de desarrollo Full Stack para el análisis técnico, " +
        "dimensionamiento y estimación de implementación, así como el " +
        "desarrollo de funcionalidades de cierre anual, informe de progreso " +
        "y orden de mérito para las II.EE. piloto del requerimiento " +
        "\"Estrategia Crecer\" solicitados por el área usuaria del Sistema de " +
        "Información de Apoyo a la Gestión de la Institución Educativa " +
        "(SIAGIE) para uso del Ministerio de Educación";

    // ──────────────────────── Evidencias (con Anexos) ─────────────────────
    /// <summary>
    /// Lista de evidencias del entregable. Cada ítem tiene:
    ///   - Texto: descripción del entregable (aparece como bullet en ambos documentos)
    ///   - UrlAnexo: URL/ruta del PDF del Anexo (aparece como hipervínculo en Doc2)
    /// Cambian cada mes según lo que se entrega.
    /// </summary>
    public List<AnexoItem> Evidencias { get; set; } =
    [
        new AnexoItem
        {
            Texto = "Reporte de las tareas asignadas en la herramienta Azure DevOps.",
            ArchivoTabla = "Actividades.csv",
            CarpetaTabla = "ExcelCSV",
            CarpetaEvidencias = "Task",
        },
        new AnexoItem
        {
            Texto = "Reporte y evidencias de las reuniones diarias y/o correos y/o actas de reunión, asimismo detallar los acuerdos sostenidos.",
            CarpetaEvidencias = "Meet",
            FuenteTabla = FuenteTablaAnexo.PdfReuniones,
        },
        new AnexoItem
        {
            Texto = "Reporte y evidencias del desarrollo de las funcionalidades de los RFC del módulo de Barreras Educativas y/o el módulo Trazabilidad de Auditoría de Calificativos y/o atención de tickets, con su documentación técnica generada.",
            CarpetaEvidencias = "Implements",
            FuenteTabla = FuenteTablaAnexo.PdfImplements,
        },
        new AnexoItem
        {
            Texto = "Reporte y evidencias del levantamiento de observaciones en los ambientes de pre-calidad y/o calidad UCSI.",
            CarpetaEvidencias = "Bugs",
            FuenteTabla = FuenteTablaAnexo.SoloPdfsEvidencia,
            IncluirTabla = false,
        },
        new AnexoItem
        {
            Texto = "Reporte y evidencias de pruebas unitarias y/o preliminares de las funcionalidades implementadas y/o observaciones atendidas.",
            CarpetaEvidencias = "Unit Test",
            FuenteTabla = FuenteTablaAnexo.PdfUnitTest,
        },
        new AnexoItem
        {
            Texto = "Evidencia de Reporte consolidado generado por SonarQube que evidencie el análisis del código fuente del producto desarrollado, que incluya las observaciones detectadas y su subsanación según los niveles sobre los acuerdos entre USI y UCSI.",
            CarpetaEvidencias = "Sonar",
            FuenteTabla = FuenteTablaAnexo.SonarImagenes,
            IncluirTabla = false,
        },
        new AnexoItem
        {
            Texto = "Evidencia del código fuente, scripts y/o documentación elaborada según corresponda, los cuales deben estar en el GIT o repositorio que se le indique, correspondientes al periodo del entregable",
            CarpetaEvidencias = "Git",
            FuenteTabla = FuenteTablaAnexo.GitImagenes,
            IncluirTabla = false,
        },
    ];

    // ──────────────────────── Bullets de actividades (Doc 1) ──────────────
    /// <summary>
    /// Ítems de la lista "Que comprende las siguientes actividades:" en Doc1.
    /// Cambian según el contrato / OS.
    /// </summary>
    public List<string> ActividadesBullets { get; set; } =
    [
        "Participar en las reuniones con el líder usuario y áreas involucradas para la definición de los requerimientos funcionales del sistema",
        "Realizar la documentación de análisis y/o evidencia del desarrollo de las funcionalidades para el SIAGIE",
        "Realizar la atención de tareas y/o bugs o tickets y/o mejoras para las funcionalidades del sistema",
        "Realizar las pruebas unitarias de los requerimientos asignados",
        "Realizar las actividades asignadas mediante la herramienta Azure DevOps",
        "Registrar en el repositorio GIT o ruta que se le indique el código fuente y toda la documentación generada",
        "Participar como miembro del comité de selección de proveedores, en su condición de experto independiente, cumpliendo normativas vigentes y políticas internas",
    ];

    // ──────────────────────── Anexo SonarQube (ANEXO 6) ───────────────────
    public SonarAnexoConfig Sonar { get; set; } = new();

    // ──────────────────────── Anexo GIT (ANEXO 7) ─────────────────────────
    public GitAnexoConfig Git { get; set; } = new();

    // ──────────────────────── Búsqueda Azure DevOps ────────────────────────
    public AzureDevOpsBusquedaConfig Azdo { get; set; } = new();

    // ──────────────────────── Carpeta local del entregable ─────────────────
    /// <summary>
    /// Ruta local del informe mensual (ej. D:\Entregables MINEDU\2026\Informe Mayo 2026).
    /// Aquí se generan ANEXO N.docx / .pdf y se leen tablas y evidencias PDF.
    /// </summary>
    public string CarpetaEntregable { get; set; } =
        @"D:\Entregables MINEDU\2026\Informe Mayo 2026";

    // ──────────────────────── SharePoint ───────────────────────────────────
    public string SharePointUrl { get; set; } = "";

    // ──────────────────────── Helpers (computed) ───────────────────────────
    private static readonly string[] _ordinalTitle =
        ["Único", "Primer", "Segundo", "Tercer", "Cuarto", "Quinto", "Sexto", "Séptimo", "Octavo"];

    private static readonly string[] _ordinalUpper =
        ["ÚNICO", "PRIMER", "SEGUNDO", "TERCER", "CUARTO", "QUINTO", "SEXTO", "SÉPTIMO", "OCTAVO"];

    private static readonly string[] _ordinalLower =
        ["único", "primer", "segundo", "tercer", "cuarto", "quinto", "sexto", "séptimo", "octavo"];

    private static readonly string[] _meses =
        ["", "enero", "febrero", "marzo", "abril", "mayo", "junio",
         "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];

    /// <summary>"Primer", "Segundo", …</summary>
    public string OrdinalTitle => GetOrdinal(_ordinalTitle);

    /// <summary>"PRIMER", "SEGUNDO", …</summary>
    public string OrdinalUpper => GetOrdinal(_ordinalUpper);

    /// <summary>"primer", "segundo", …</summary>
    public string OrdinalLower => GetOrdinal(_ordinalLower);

    /// <summary>Para Doc1 cabecera: "001-2026"</summary>
    public string CodigoInforme => $"{NumeroInforme}-{Anio}";

    /// <summary>Nombre del PDF unificado, ej: "Entregable PRIMER OS 0003492 SINAD 0346458".</summary>
    public string NombreArchivoEntregableUnificado =>
        $"Entregable {OrdinalUpper} OS {NormalizarNumeroDocumento(NumeroOS)} SINAD {NormalizarNumeroDocumento(NumeroSinad)}";

    /// <summary>Sufijo personal del PDF unificado (ej. DAYER_LOPEZ → UNIFICADO_DAYER_LOPEZ.pdf).</summary>
    public string NombreUnificadoPersonal { get; set; } = "";

    /// <summary>Copia corta del unificado en la carpeta, ej. UNIFICADO_DAYER_LOPEZ.</summary>
    public string NombreArchivoUnificadoPersonal
    {
        get
        {
            var sufijo = (NombreUnificadoPersonal ?? "").Trim();
            if (sufijo.StartsWith("UNIFICADO_", StringComparison.OrdinalIgnoreCase))
                sufijo = sufijo["UNIFICADO_".Length..];
            if (string.IsNullOrWhiteSpace(sufijo))
                sufijo = Environment.UserName.Replace('.', '_');
            sufijo = sufijo.Replace(' ', '_').ToUpperInvariant();
            return $"UNIFICADO_{sufijo}";
        }
    }

    /// <summary>Sufijo del archivo 8 (vacío = usuario de Windows en minúsculas).</summary>
    public string SufijoUsuarioEntregable { get; set; } = "";

    /// <summary>PDF carta de elevación en la carpeta del entregable.</summary>
    public string NombreArchivoCartaElevacionPdf => "1. FORMATO - ELEVA PRODUCTO.pdf";

    /// <summary>Word carta de elevación en la carpeta del entregable.</summary>
    public string NombreArchivoCartaElevacionDocx => "1. FORMATO - ELEVA PRODUCTO.docx";

    /// <summary>PDF entregable producto en la carpeta del entregable.</summary>
    public string NombreArchivoEntregableProductoPdf =>
        $"8. ENTREGABLE_PRODUCTO_{SufijoUsuarioEntregableEfectivo}.pdf";

    /// <summary>Word entregable producto en la carpeta del entregable.</summary>
    public string NombreArchivoEntregableProductoDocx =>
        $"8. ENTREGABLE_PRODUCTO_{SufijoUsuarioEntregableEfectivo}.docx";

    public string SufijoUsuarioEntregableEfectivo =>
        string.IsNullOrWhiteSpace(SufijoUsuarioEntregable)
            ? Environment.UserName.ToLowerInvariant()
            : SufijoUsuarioEntregable.Trim().ToLowerInvariant();

    private static string NormalizarNumeroDocumento(string valor)
    {
        var digitos = new string((valor ?? "").Where(char.IsDigit).ToArray());
        if (digitos.Length == 0) return "0000000";
        return digitos.Length >= 7 ? digitos : digitos.PadLeft(7, '0');
    }

    /// <summary>Para Doc1 FECHA: "San Borja, 25 de mayo de 2026"</summary>
    public string FechaEmisionDoc1 =>
        $"San Borja, {FechaEmision.Day} de {_meses[FechaEmision.Month]} de {FechaEmision.Year}";

    /// <summary>Para Doc2 firma: "San Borja, 25 de mayo del 2026."</summary>
    public string FechaEmisionDoc2 =>
        $"San Borja, {FechaEmision.Day} de {_meses[FechaEmision.Month]} del {FechaEmision.Year}.";

    /// <summary>Para Doc2 antecedentes: "30 de abril del 2026"</summary>
    public string FechaNotificacionStr =>
        $"{FechaNotificacionOS.Day} de {_meses[FechaNotificacionOS.Month]} del {FechaNotificacionOS.Year}";

    private string GetOrdinal(string[] arr)
    {
        var idx = Math.Clamp(NumeroEntregable, 0, arr.Length - 1);
        return arr[idx];
    }
}

public class GitRepo
{
    public string Nombre { get; set; } = "";
    public string Url    { get; set; } = "";
}

public class AnexoItem
{
    /// <summary>Texto descriptivo del ítem (bullet de evidencia)</summary>
    public string Texto { get; set; } = "";

    /// <summary>URL/ruta del PDF final del anexo (hipervínculo en Doc2). Se actualiza al generar.</summary>
    public string UrlAnexo { get; set; } = "";

    /// <summary>
    /// Nombre del archivo .csv o .xlsx dentro de <see cref="CarpetaTabla"/> (p. ej. carpeta <c>ExcelCSV</c>).
    /// Anexo 1: p. ej. Actividades.xlsx.
    /// </summary>
    public string ArchivoTabla { get; set; } = "";

    /// <summary>
    /// Subcarpeta con el CSV/Excel de la tabla (p. ej. <c>ExcelCSV</c>). Separada de los PDF de evidencia.
    /// </summary>
    public string CarpetaTabla { get; set; } = "";

    /// <summary>
    /// Subcarpeta con PDFs de evidencia (relativa a CarpetaEntregable), p. ej. Task, Meet, Bugs.
    /// </summary>
    public string CarpetaEvidencias { get; set; } = "";

    /// <summary>Si es false, el Word solo lleva título (p. ej. anexo de repositorios GIT).</summary>
    public bool IncluirTabla { get; set; } = true;

    /// <summary>Excel (por defecto) o PDFs de reunión para la tabla del anexo.</summary>
    public FuenteTablaAnexo FuenteTabla { get; set; } = FuenteTablaAnexo.Excel;
}
