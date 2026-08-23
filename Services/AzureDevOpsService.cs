using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using InformesMensuales.Models;
using PdfSharpCore.Drawing;
using PdfSharpCore.Pdf;

namespace InformesMensuales.Services;

public record AzureDevOpsPrintResult(bool Ok, string? RutaArchivo, string? Titulo, int? WorkItemId, string? Error)
{
    public static AzureDevOpsPrintResult Exito(string ruta, string titulo, int id) => new(true, ruta, titulo, id, null);
    public static AzureDevOpsPrintResult Falla(string error) => new(false, null, null, null, error);
}

/// <summary>Resumen de un work item encontrado por <see cref="AzureDevOpsService.BuscarWorkItemsAsync"/>.</summary>
public record WorkItemResumen(int Id, string Titulo, string TipoWorkItem);

/// <summary>
/// Descarga un work item de Azure DevOps (on-prem, MINEDU) vía REST API (autenticado con
/// el PAT) y arma un PDF propio con sus campos e historial de comentarios, usando PdfSharpCore.
/// (Replicar pixel-a-pixel el botón "Print" del navegador exigiría credenciales de dominio
/// que esta app no puede manejar; este PDF trae la misma información en un formato propio.)
/// </summary>
public class AzureDevOpsService
{
    private readonly IHttpClientFactory _httpFactory;
    private readonly IConfiguration _config;
    private readonly ILogger<AzureDevOpsService> _logger;

    private static readonly XFont FontTitulo = new("Arial", 16, XFontStyle.Bold);
    private static readonly XFont FontEtiqueta = new("Arial", 9, XFontStyle.Bold);
    private static readonly XFont FontValor = new("Arial", 9, XFontStyle.Regular);
    private static readonly XFont FontSeccion = new("Arial", 11, XFontStyle.Bold);
    private static readonly XFont FontComentarioMeta = new("Arial", 9, XFontStyle.BoldItalic);
    private static readonly XFont FontComentarioTexto = new("Arial", 9, XFontStyle.Regular);

    private const double Margen = 40;
    private const double AnchoPagina = 595; // A4 en puntos
    private const double AltoPagina = 842;

    public AzureDevOpsService(IHttpClientFactory httpFactory, IConfiguration config, ILogger<AzureDevOpsService> logger)
    {
        _httpFactory = httpFactory;
        _config = config;
        _logger = logger;
    }

    private string BaseUrl => (_config["AzureDevOps:BaseUrl"] ?? "").TrimEnd('/');
    private string Collection => _config["AzureDevOps:Collection"] ?? "";

    private string ObtenerPat()
    {
        // Cadena de respaldo: User Secrets/appsettings → variable de entorno → archivo en el perfil.
        // Los User Secrets no siempre cargan (p. ej. el exe lanzado directo corre como Production),
        // así que el archivo ~/.azdo_pat garantiza que el PAT esté disponible en cualquier modo.
        var pat = _config["AzureDevOps:Pat"];

        if (string.IsNullOrWhiteSpace(pat))
            pat = Environment.GetEnvironmentVariable("AZDO_PAT");

        if (string.IsNullOrWhiteSpace(pat))
        {
            var rutaPat = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".azdo_pat");
            if (File.Exists(rutaPat))
                pat = File.ReadAllText(rutaPat).Trim();
        }

        if (string.IsNullOrWhiteSpace(pat))
            throw new InvalidOperationException(
                "No hay un PAT de Azure DevOps configurado. Guárdalo en el archivo .azdo_pat de tu perfil de usuario " +
                @"(C:\Users\<usuario>\.azdo_pat) o ejecuta en la carpeta del proyecto: " +
                "dotnet user-secrets set \"AzureDevOps:Pat\" \"<tu-token>\"");
        return pat;
    }

    /// <summary>Acepta un ID numérico o una URL de work item y devuelve el ID.</summary>
    public static int ParseWorkItemId(string idOUrl)
    {
        idOUrl = idOUrl.Trim();
        var m = Regex.Match(idOUrl, @"(?:_workitems/edit/|[?&]id=)(\d+)");
        if (m.Success) return int.Parse(m.Groups[1].Value);
        if (int.TryParse(idOUrl, out var id)) return id;
        throw new ArgumentException($"No se pudo interpretar el ID o URL del work item: '{idOUrl}'");
    }

    private static string SanitizarNombreArchivo(string texto)
    {
        var invalidos = Path.GetInvalidFileNameChars().Concat(['/', '\\', ':']).Distinct();
        var sb = new StringBuilder(texto);
        foreach (var c in invalidos)
            sb.Replace(c, '_');
        return sb.ToString();
    }

    private HttpClient CrearHttpClient(string pat)
    {
        var client = _httpFactory.CreateClient("AzureDevOps");
        var auth = Convert.ToBase64String(Encoding.ASCII.GetBytes($":{pat}"));
        client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Basic", auth);
        return client;
    }

    private sealed record CampoWorkItem(string Etiqueta, string Valor);

    /// <summary>Un fragmento de comentario: o bien texto plano, o bien la URL de una imagen adjunta.</summary>
    private sealed record ComentarioParte(string? Texto, string? ImagenUrl);
    private sealed record ComentarioWorkItem(string Autor, DateTime? Fecha, List<ComentarioParte> Partes);

    private sealed record WorkItemDetalle(
        int Id,
        string Titulo,
        string TipoWorkItem,
        List<CampoWorkItem> Campos,
        List<ComentarioWorkItem> Comentarios,
        Dictionary<string, byte[]> Imagenes);

    /// <summary>Campos técnicos que no aportan valor en el PDF (ids internos, contadores de enlaces, etc.).</summary>
    private static readonly HashSet<string> CamposOmitidos = new(StringComparer.OrdinalIgnoreCase)
    {
        "System.Id", "System.Rev", "System.AreaId", "System.NodeName", "System.AuthorizedAs",
        "System.AuthorizedDate", "System.Watermark", "System.RevisedDate", "System.PersonId",
        "System.ExternalLinkCount", "System.HyperLinkCount", "System.RelatedLinkCount",
        "System.RemoteLinkCount", "System.AttachedFileCount", "System.BoardColumn",
        "System.BoardColumnDone", "System.BoardLane", "System.CommentCount",
        "Microsoft.VSTS.Common.StackRank", "System.Title", "System.WorkItemType", "System.History",
    };

    private async Task<Dictionary<string, string>> ObtenerNombresCamposAsync(string pat)
    {
        var client = CrearHttpClient(pat);
        var uri = $"{BaseUrl}/{Collection}/_apis/wit/fields?api-version=6.0";
        using var resp = await client.GetAsync(uri);
        var mapa = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (!resp.IsSuccessStatusCode) return mapa;

        var json = await resp.Content.ReadAsStringAsync();
        using var doc = JsonDocument.Parse(json);
        foreach (var f in doc.RootElement.GetProperty("value").EnumerateArray())
        {
            var refName = f.GetProperty("referenceName").GetString();
            var name = f.GetProperty("name").GetString();
            if (refName is not null && name is not null)
                mapa[refName] = name;
        }
        return mapa;
    }

    private async Task<List<ComentarioWorkItem>> ObtenerComentariosAsync(int id, string pat)
    {
        // La API de comentarios (_apis/wit/workItems/{id}/comments) no existe en esta versión
        // on-prem de Azure DevOps Server: se usa el endpoint de revisiones, donde cada comentario
        // queda registrado como el campo System.History de la revisión en que se escribió.
        var client = CrearHttpClient(pat);
        var uri = $"{BaseUrl}/{Collection}/_apis/wit/workitems/{id}/revisions?api-version=6.0";
        using var resp = await client.GetAsync(uri);
        var lista = new List<ComentarioWorkItem>();
        if (!resp.IsSuccessStatusCode) return lista;

        var json = await resp.Content.ReadAsStringAsync();
        using var doc = JsonDocument.Parse(json);
        if (!doc.RootElement.TryGetProperty("value", out var revisiones)) return lista;

        foreach (var rev in revisiones.EnumerateArray())
        {
            if (!rev.TryGetProperty("fields", out var fields)) continue;
            var textoHtml = fields.TryGetProperty("System.History", out var h) ? h.GetString() ?? "" : "";
            if (string.IsNullOrWhiteSpace(textoHtml)) continue;

            var autor = fields.TryGetProperty("System.ChangedBy", out var cb) && cb.TryGetProperty("displayName", out var dn)
                ? dn.GetString() ?? "" : "";
            DateTime? fecha = fields.TryGetProperty("System.ChangedDate", out var cd) && cd.TryGetDateTime(out var dt) ? dt : null;
            lista.Add(new ComentarioWorkItem(autor, fecha, ParsearHtmlEnPartes(textoHtml)));
        }
        return lista;
    }

    /// <summary>
    /// Separa el HTML de un comentario en fragmentos de texto plano e imágenes adjuntas
    /// (&lt;img src="..."&gt;), preservando el orden en que aparecen.
    /// </summary>
    private static List<ComentarioParte> ParsearHtmlEnPartes(string html)
    {
        var partes = new List<ComentarioParte>();
        if (string.IsNullOrWhiteSpace(html)) return partes;

        var pos = 0;
        foreach (Match m in Regex.Matches(html, @"<img[^>]+src=[""']([^""']+)[""'][^>]*/?>", RegexOptions.IgnoreCase))
        {
            if (m.Index > pos)
            {
                var texto = HtmlATexto(html[pos..m.Index]);
                if (!string.IsNullOrWhiteSpace(texto)) partes.Add(new ComentarioParte(texto, null));
            }
            partes.Add(new ComentarioParte(null, WebUtility.HtmlDecode(m.Groups[1].Value)));
            pos = m.Index + m.Length;
        }
        if (pos < html.Length)
        {
            var resto = HtmlATexto(html[pos..]);
            if (!string.IsNullOrWhiteSpace(resto)) partes.Add(new ComentarioParte(resto, null));
        }
        return partes;
    }

    private static string HtmlATexto(string html)
    {
        if (string.IsNullOrWhiteSpace(html)) return "";
        var sinTags = Regex.Replace(html, @"<(br|/p|/div|/li)\s*/?>", "\n", RegexOptions.IgnoreCase);
        sinTags = Regex.Replace(sinTags, "<[^>]+>", "");
        var decodificado = WebUtility.HtmlDecode(sinTags);
        return Regex.Replace(decodificado, @"\n{3,}", "\n\n").Trim();
    }

    /// <summary>Descarga (autenticado con el PAT) cada imagen adjunta referenciada en los comentarios.</summary>
    private async Task<Dictionary<string, byte[]>> DescargarImagenesAsync(List<ComentarioWorkItem> comentarios, string pat)
    {
        var client = CrearHttpClient(pat);
        var resultado = new Dictionary<string, byte[]>();
        foreach (var url in comentarios.SelectMany(c => c.Partes)
                     .Where(p => p.ImagenUrl is not null)
                     .Select(p => p.ImagenUrl!)
                     .Distinct())
        {
            try
            {
                var urlCompleta = url.StartsWith("http", StringComparison.OrdinalIgnoreCase) ? url : $"{BaseUrl}{url}";
                using var resp = await client.GetAsync(urlCompleta);
                if (resp.IsSuccessStatusCode)
                    resultado[url] = await resp.Content.ReadAsByteArrayAsync();
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "No se pudo descargar la imagen adjunta: {Url}", url);
            }
        }
        return resultado;
    }

    private async Task<WorkItemDetalle> ObtenerDetalleAsync(int id, string pat)
    {
        var client = CrearHttpClient(pat);
        var uri = $"{BaseUrl}/{Collection}/_apis/wit/workitems/{id}?api-version=6.0";
        using var resp = await client.GetAsync(uri);
        if (!resp.IsSuccessStatusCode)
            throw new InvalidOperationException($"Azure DevOps respondió {(int)resp.StatusCode} al consultar el work item {id}.");

        var json = await resp.Content.ReadAsStringAsync();
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;
        var fields = root.GetProperty("fields");
        var titulo = fields.GetProperty("System.Title").GetString() ?? $"WorkItem {id}";
        var tipo = fields.TryGetProperty("System.WorkItemType", out var t) ? t.GetString() ?? "Task" : "Task";

        var nombresCampos = await ObtenerNombresCamposAsync(pat);
        var comentarios = await ObtenerComentariosAsync(id, pat);
        var imagenes = await DescargarImagenesAsync(comentarios, pat);

        var campos = new List<CampoWorkItem>();
        foreach (var prop in fields.EnumerateObject())
        {
            if (CamposOmitidos.Contains(prop.Name)) continue;

            string? valor = prop.Value.ValueKind switch
            {
                JsonValueKind.String => prop.Value.GetString(),
                JsonValueKind.Number => prop.Value.GetRawText(),
                JsonValueKind.Object when prop.Value.TryGetProperty("displayName", out var dn) => dn.GetString(),
                _ => null,
            };
            if (string.IsNullOrWhiteSpace(valor)) continue;

            // Varios campos (Description, Repro Steps, Acceptance Criteria, etc.) guardan HTML enriquecido.
            if (valor.Contains('<') && valor.Contains('>'))
                valor = HtmlATexto(valor);
            if (string.IsNullOrWhiteSpace(valor)) continue;

            if (DateTime.TryParse(valor, out var fecha) && valor.Contains('T'))
                valor = fecha.ToString("dd/MM/yyyy h:mm tt");

            var etiqueta = nombresCampos.TryGetValue(prop.Name, out var nombre) ? nombre : HumanizarNombreCampo(prop.Name);
            campos.Add(new CampoWorkItem(etiqueta, valor));
        }
        campos = campos.OrderBy(c => c.Etiqueta, StringComparer.OrdinalIgnoreCase).ToList();

        return new WorkItemDetalle(id, titulo, tipo, campos, comentarios, imagenes);
    }

    private static string HumanizarNombreCampo(string refName)
    {
        var corto = refName.Contains('.') ? refName[(refName.LastIndexOf('.') + 1)..] : refName;
        return Regex.Replace(corto, "(?<!^)([A-Z])", " $1");
    }

    /// <summary>
    /// Decide la subcarpeta del entregable donde va el PDF, según el tipo/título del work item:
    /// reuniones (Teams) → Meet, pruebas unitarias → Unit Test, bugs → Bugs, el resto → Task.
    /// </summary>
    private static string DeterminarSubcarpeta(string tipoWorkItem, string titulo)
    {
        var t = titulo.ToUpperInvariant();
        if (t.Contains("TEST UNIT")) return "Unit Test";
        if (t.Contains("TEAMS")) return "Meet";
        if (tipoWorkItem.Equals("Bug", StringComparison.OrdinalIgnoreCase) || t.Contains("BUG"))
            return "Bugs";
        return "Task";
    }

    /// <summary>
    /// Busca work items por Assigned To (nombre exacto o la macro "@Me" = usuario del PAT) y rango de fecha.
    /// Los Bug no registran Start Date/Finish Date en este equipo: para esos se usa la fecha del
    /// último cambio (Changed Date, que se actualiza con cada comentario/discusión) en vez de Start Date.
    /// </summary>
    public async Task<List<WorkItemResumen>> BuscarWorkItemsAsync(string assignedTo, DateTime desde, DateTime? hasta)
    {
        var pat = ObtenerPat();
        var client = CrearHttpClient(pat);

        var hastaStr = (hasta ?? desde).ToString("yyyy-MM-dd");
        var desdeStr = desde.ToString("yyyy-MM-dd");
        var condicionFecha =
            $"(([System.WorkItemType] <> 'Bug' AND [Microsoft.VSTS.Scheduling.StartDate] >= '{desdeStr}' AND [Microsoft.VSTS.Scheduling.StartDate] <= '{hastaStr}') " +
            $"OR ([System.WorkItemType] = 'Bug' AND [System.ChangedDate] >= '{desdeStr}' AND [System.ChangedDate] <= '{hastaStr}'))";

        // Nota: no se filtra por [System.TeamProject]: la colección "SIAGIE" contiene varios
        // Team Projects (p. ej. "SIAGIE" y "APP SIAGIE") y el usuario tiene tareas asignadas en ambos;
        // la consulta ya está scopeada a nivel de colección, así que busca en todos por igual.
        var condiciones = new List<string> { condicionFecha };
        if (!string.IsNullOrWhiteSpace(assignedTo))
        {
            var valor = assignedTo.Trim().Equals("@Me", StringComparison.OrdinalIgnoreCase)
                ? "@Me"
                : $"'{assignedTo.Replace("'", "''")}'";
            condiciones.Add($"[System.AssignedTo] = {valor}");
        }

        var wiql = $"SELECT [System.Id] FROM WorkItems WHERE {string.Join(" AND ", condiciones)} ORDER BY [System.ChangedDate] DESC";
        var uriWiql = $"{BaseUrl}/{Collection}/_apis/wit/wiql?api-version=6.0";
        var contenido = new StringContent(JsonSerializer.Serialize(new { query = wiql }), Encoding.UTF8, "application/json");
        using var resp = await client.PostAsync(uriWiql, contenido);
        if (!resp.IsSuccessStatusCode)
            throw new InvalidOperationException($"Azure DevOps respondió {(int)resp.StatusCode} al buscar work items.");

        var json = await resp.Content.ReadAsStringAsync();
        using var doc = JsonDocument.Parse(json);
        var ids = doc.RootElement.GetProperty("workItems").EnumerateArray()
            .Select(w => w.GetProperty("id").GetInt32())
            .ToList();
        if (ids.Count == 0) return [];

        var uriBatch = $"{BaseUrl}/{Collection}/_apis/wit/workitems?ids={string.Join(",", ids)}" +
                        "&fields=System.Id,System.Title,System.WorkItemType&api-version=6.0";
        using var respBatch = await client.GetAsync(uriBatch);
        respBatch.EnsureSuccessStatusCode();
        var jsonBatch = await respBatch.Content.ReadAsStringAsync();
        using var docBatch = JsonDocument.Parse(jsonBatch);

        var orden = ids.Select((id, idx) => (id, idx)).ToDictionary(x => x.id, x => x.idx);
        var resultado = docBatch.RootElement.GetProperty("value").EnumerateArray()
            .Select(wi =>
            {
                var f = wi.GetProperty("fields");
                return new WorkItemResumen(
                    wi.GetProperty("id").GetInt32(),
                    f.GetProperty("System.Title").GetString() ?? "",
                    f.TryGetProperty("System.WorkItemType", out var t) ? t.GetString() ?? "Task" : "Task");
            })
            .OrderBy(r => orden.GetValueOrDefault(r.Id, int.MaxValue))
            .ToList();
        return resultado;
    }

    /// <summary>Categorías disponibles para la tabla CSV, iguales a las que deciden la carpeta del PDF.</summary>
    public static readonly string[] CategoriasCsvDisponibles = ["Task", "Bugs", "Unit Test", "Meet"];

    /// <summary>
    /// Genera una tabla CSV (mismas columnas que la exportación manual de Azure Boards) filtrada
    /// por Assigned To, rango de fechas y <paramref name="categoria"/> (Task, Bugs, Unit Test o Meet
    /// — la misma clasificación que decide la carpeta del PDF, para que tabla y evidencias coincidan).
    /// Por defecto genera <c>ExcelCSV\Actividades.csv</c> (Anexo 1); para otros anexos (ej. Anexo 4 con
    /// evidencias de Bugs) indica <paramref name="categoria"/> y opcionalmente <paramref name="nombreArchivo"/>.
    /// </summary>
    public async Task<string> GenerarActividadesCsvAsync(MineduDatos datos, string assignedTo, DateTime desde, DateTime? hasta,
        string categoria = "Task", string? nombreArchivo = null)
    {
        if (string.IsNullOrWhiteSpace(datos.CarpetaEntregable))
            throw new InvalidOperationException("Indica primero la carpeta del entregable.");

        var pat = ObtenerPat();
        var client = CrearHttpClient(pat);

        var desdeStr = desde.ToString("yyyy-MM-dd");
        var hastaStr = (hasta ?? desde).ToString("yyyy-MM-dd");
        // Se traen Task y Bug del rango (sin filtrar el tipo en WIQL) y se clasifica en cliente con
        // DeterminarSubcarpeta, la MISMA lógica que decide dónde va el PDF de cada work item, para que
        // la tabla y las evidencias adjuntas siempre coincidan. Tampoco se filtra por [System.TeamProject]:
        // la colección contiene varios Team Projects (p. ej. "SIAGIE" y "APP SIAGIE") con tareas del usuario.
        var condicionFecha =
            $"(([System.WorkItemType] <> 'Bug' AND [Microsoft.VSTS.Scheduling.StartDate] >= '{desdeStr}' AND [Microsoft.VSTS.Scheduling.StartDate] <= '{hastaStr}') " +
            $"OR ([System.WorkItemType] = 'Bug' AND [System.ChangedDate] >= '{desdeStr}' AND [System.ChangedDate] <= '{hastaStr}'))";
        var condiciones = new List<string> { condicionFecha };
        if (!string.IsNullOrWhiteSpace(assignedTo))
        {
            var valor = assignedTo.Trim().Equals("@Me", StringComparison.OrdinalIgnoreCase)
                ? "@Me"
                : $"'{assignedTo.Replace("'", "''")}'";
            condiciones.Add($"[System.AssignedTo] = {valor}");
        }

        var wiql = $"SELECT [System.Id] FROM WorkItems WHERE {string.Join(" AND ", condiciones)} ORDER BY [Microsoft.VSTS.Scheduling.StartDate]";
        var uriWiql = $"{BaseUrl}/{Collection}/_apis/wit/wiql?api-version=6.0";
        var contenido = new StringContent(JsonSerializer.Serialize(new { query = wiql }), Encoding.UTF8, "application/json");
        using var resp = await client.PostAsync(uriWiql, contenido);
        if (!resp.IsSuccessStatusCode)
            throw new InvalidOperationException($"Azure DevOps respondió {(int)resp.StatusCode} al buscar work items.");

        var json = await resp.Content.ReadAsStringAsync();
        using var doc = JsonDocument.Parse(json);
        var ids = doc.RootElement.GetProperty("workItems").EnumerateArray()
            .Select(w => w.GetProperty("id").GetInt32())
            .ToList();

        var carpetaExcelCsv = Path.Combine(datos.CarpetaEntregable.Trim(), "ExcelCSV");
        Directory.CreateDirectory(carpetaExcelCsv);
        var archivo = string.IsNullOrWhiteSpace(nombreArchivo)
            ? (categoria == "Task" ? "Actividades.csv" : $"{categoria.Replace(" ", "")}.csv")
            : nombreArchivo;
        var ruta = Path.Combine(carpetaExcelCsv, archivo);

        var lineas = new List<string> { "ID,Work Item Type,Title,Assigned To,State,Start Date,Finish Date" };
        var totalCategoria = 0;
        if (ids.Count > 0)
        {
            var uriBatch = $"{BaseUrl}/{Collection}/_apis/wit/workitems?ids={string.Join(",", ids)}" +
                            "&fields=System.Id,System.WorkItemType,System.Title,System.AssignedTo,System.State," +
                            "Microsoft.VSTS.Scheduling.StartDate,Microsoft.VSTS.Scheduling.FinishDate&api-version=6.0";
            using var respBatch = await client.GetAsync(uriBatch);
            respBatch.EnsureSuccessStatusCode();
            var jsonBatch = await respBatch.Content.ReadAsStringAsync();
            using var docBatch = JsonDocument.Parse(jsonBatch);

            var orden = ids.Select((id, idx) => (id, idx)).ToDictionary(x => x.id, x => x.idx);
            var filas = docBatch.RootElement.GetProperty("value").EnumerateArray()
                .Select(wi =>
                {
                    var f = wi.GetProperty("fields");
                    var id = wi.GetProperty("id").GetInt32();
                    var tipo = f.TryGetProperty("System.WorkItemType", out var t) ? t.GetString() ?? "" : "";
                    var titulo = f.TryGetProperty("System.Title", out var ti) ? ti.GetString() ?? "" : "";
                    var asignado = "";
                    if (f.TryGetProperty("System.AssignedTo", out var a))
                    {
                        var display = a.TryGetProperty("displayName", out var dn) ? dn.GetString() ?? "" : "";
                        var unico = a.TryGetProperty("uniqueName", out var un) ? un.GetString() ?? "" : "";
                        asignado = string.IsNullOrEmpty(unico) ? display : $"{display} <{unico}>";
                    }
                    var estado = f.TryGetProperty("System.State", out var st) ? st.GetString() ?? "" : "";
                    var inicio = f.TryGetProperty("Microsoft.VSTS.Scheduling.StartDate", out var sd) && sd.TryGetDateTime(out var dtStart)
                        ? dtStart.ToString("d/M/yyyy H:mm:ss") : "";
                    var fin = f.TryGetProperty("Microsoft.VSTS.Scheduling.FinishDate", out var fd) && fd.TryGetDateTime(out var dtFin)
                        ? dtFin.ToString("d/M/yyyy H:mm:ss") : "";
                    return (Orden: orden.GetValueOrDefault(id, int.MaxValue), Tipo: tipo, Titulo: titulo,
                        Linea: string.Join(",", new[] { id.ToString(), tipo, titulo, asignado, estado, inicio, fin }
                            .Select(CsvEscapar)));
                })
                .Where(x => DeterminarSubcarpeta(x.Tipo, x.Titulo) == categoria)
                .OrderBy(x => x.Orden)
                .Select(x => x.Linea)
                .ToList();
            totalCategoria = filas.Count;
            lineas.AddRange(filas);
        }

        await File.WriteAllLinesAsync(ruta, lineas, new UTF8Encoding(true));
        _logger.LogInformation("{Archivo} generado con {N} fila(s) (categoría {Cat}) en {Ruta}", archivo, totalCategoria, categoria, ruta);
        return ruta;
    }

    private static string CsvEscapar(string valor) => $"\"{valor.Replace("\"", "\"\"")}\"";

    /// <summary>
    /// Genera un PDF con el detalle del work item (título, campos e historial de comentarios,
    /// obtenidos vía REST API con el PAT) y lo guarda en la subcarpeta del entregable que
    /// corresponde según su categoría (Task, Bugs, Unit Test o Meet).
    /// </summary>
    public async Task<AzureDevOpsPrintResult> ImprimirWorkItemComoPdfAsync(MineduDatos datos, string idOUrl)
    {
        if (string.IsNullOrWhiteSpace(datos.CarpetaEntregable))
            return AzureDevOpsPrintResult.Falla("Indica primero la carpeta del entregable.");

        int id;
        try { id = ParseWorkItemId(idOUrl); }
        catch (Exception ex) { return AzureDevOpsPrintResult.Falla(ex.Message); }

        string pat;
        try { pat = ObtenerPat(); }
        catch (Exception ex) { return AzureDevOpsPrintResult.Falla(ex.Message); }

        WorkItemDetalle detalle;
        try { detalle = await ObtenerDetalleAsync(id, pat); }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error consultando work item {Id}", id);
            return AzureDevOpsPrintResult.Falla($"No se pudo obtener el work item {id}: {ex.Message}");
        }

        try
        {
            var pdfBytes = GenerarPdf(detalle);

            var subcarpeta = DeterminarSubcarpeta(detalle.TipoWorkItem, detalle.Titulo);
            var carpetaDestino = Path.Combine(datos.CarpetaEntregable.Trim(), subcarpeta);
            Directory.CreateDirectory(carpetaDestino);
            var nombreArchivo = $"{detalle.TipoWorkItem} {detalle.Id}_ {SanitizarNombreArchivo(detalle.Titulo)}.pdf";
            var ruta = Path.Combine(carpetaDestino, nombreArchivo);
            await File.WriteAllBytesAsync(ruta, pdfBytes);

            _logger.LogInformation("Work item {Id} exportado a PDF en {Ruta}", id, ruta);
            return AzureDevOpsPrintResult.Exito(ruta, detalle.Titulo, detalle.Id);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Error generando PDF del work item {Id}", id);
            return AzureDevOpsPrintResult.Falla($"No se pudo generar el PDF del work item {id}: {ex.Message}");
        }
    }

    // ─────────────────────────────────────────────────────────────────────
    //  Render del PDF (PdfSharpCore)
    // ─────────────────────────────────────────────────────────────────────

    private static byte[] GenerarPdf(WorkItemDetalle d)
    {
        using var document = new PdfDocument();
        var page = document.AddPage();
        page.Width = XUnit.FromPoint(AnchoPagina);
        page.Height = XUnit.FromPoint(AltoPagina);
        var gfx = XGraphics.FromPdfPage(page);
        double y = Margen;
        double anchoUtil = AnchoPagina - 2 * Margen;

        void NuevaPaginaSiFalta(double alturaNecesaria)
        {
            if (y + alturaNecesaria <= AltoPagina - Margen) return;
            page = document.AddPage();
            page.Width = XUnit.FromPoint(AnchoPagina);
            page.Height = XUnit.FromPoint(AltoPagina);
            gfx = XGraphics.FromPdfPage(page);
            y = Margen;
        }

        // Título
        var tituloCompleto = $"{d.TipoWorkItem} {d.Id} - {d.Titulo}";
        foreach (var linea in AjustarLineas(gfx, tituloCompleto, FontTitulo, anchoUtil))
        {
            NuevaPaginaSiFalta(FontTitulo.Height * 1.2);
            gfx.DrawString(linea, FontTitulo, XBrushes.Black, new XPoint(Margen, y + FontTitulo.Height));
            y += FontTitulo.Height * 1.2;
        }
        y += 14;

        // Campos, insertando "Historial" en su posición alfabética (igual que el Print de Azure DevOps)
        var insertado = false;
        foreach (var campo in d.Campos)
        {
            if (!insertado && d.Comentarios.Count > 0 && string.Compare(campo.Etiqueta, "Historial", StringComparison.OrdinalIgnoreCase) > 0)
            {
                DibujarHistorial(ref gfx, ref y, d.Comentarios, d.Imagenes, anchoUtil, NuevaPaginaSiFalta);
                insertado = true;
            }
            DibujarCampo(ref gfx, ref y, campo, anchoUtil, NuevaPaginaSiFalta);
        }
        if (!insertado && d.Comentarios.Count > 0)
            DibujarHistorial(ref gfx, ref y, d.Comentarios, d.Imagenes, anchoUtil, NuevaPaginaSiFalta);

        using var ms = new MemoryStream();
        document.Save(ms);
        return ms.ToArray();
    }

    private static void DibujarCampo(ref XGraphics gfx, ref double y, CampoWorkItem campo, double anchoUtil, Action<double> nuevaPaginaSiFalta)
    {
        var anchoEtiqueta = gfx.MeasureString($"{campo.Etiqueta}: ", FontEtiqueta).Width;
        var lineas = AjustarLineas(gfx, campo.Valor, FontValor, anchoUtil - anchoEtiqueta);

        nuevaPaginaSiFalta(FontValor.Height * 1.2);
        gfx.DrawString($"{campo.Etiqueta}:", FontEtiqueta, XBrushes.Black, new XPoint(Margen, y + FontValor.Height));
        gfx.DrawString(lineas.Count > 0 ? lineas[0] : "", FontValor, XBrushes.Black, new XPoint(Margen + anchoEtiqueta, y + FontValor.Height));
        y += FontValor.Height * 1.2;

        for (var i = 1; i < lineas.Count; i++)
        {
            nuevaPaginaSiFalta(FontValor.Height * 1.2);
            gfx.DrawString(lineas[i], FontValor, XBrushes.Black, new XPoint(Margen, y + FontValor.Height));
            y += FontValor.Height * 1.2;
        }
        y += 4;
    }

    private static void DibujarHistorial(ref XGraphics gfx, ref double y,
        List<ComentarioWorkItem> comentarios, Dictionary<string, byte[]> imagenes, double anchoUtil, Action<double> nuevaPaginaSiFalta)
    {
        nuevaPaginaSiFalta(FontSeccion.Height * 1.2);
        gfx.DrawString("Historial:", FontSeccion, XBrushes.Black, new XPoint(Margen, y + FontSeccion.Height));
        y += FontSeccion.Height * 1.4;

        foreach (var c in comentarios)
        {
            var meta = $"{(c.Fecha?.ToString("dd/MM/yyyy h:mm tt") ?? "")} {c.Autor}:".Trim();
            foreach (var lineaMeta in AjustarLineas(gfx, meta, FontComentarioMeta, anchoUtil))
            {
                nuevaPaginaSiFalta(FontComentarioMeta.Height * 1.2);
                gfx.DrawString(lineaMeta, FontComentarioMeta, XBrushes.Black, new XPoint(Margen, y + FontComentarioMeta.Height));
                y += FontComentarioMeta.Height * 1.2;
            }

            foreach (var parte in c.Partes)
            {
                if (parte.ImagenUrl is not null)
                {
                    if (imagenes.TryGetValue(parte.ImagenUrl, out var bytes))
                        DibujarImagen(ref gfx, ref y, bytes, anchoUtil - 10, nuevaPaginaSiFalta);
                    continue;
                }

                foreach (var parrafo in parte.Texto!.Split('\n'))
                {
                    if (string.IsNullOrWhiteSpace(parrafo)) { y += 6; continue; }
                    foreach (var linea in AjustarLineas(gfx, parrafo, FontComentarioTexto, anchoUtil - 10))
                    {
                        nuevaPaginaSiFalta(FontComentarioTexto.Height * 1.2);
                        gfx.DrawString(linea, FontComentarioTexto, XBrushes.Black, new XPoint(Margen + 10, y + FontComentarioTexto.Height));
                        y += FontComentarioTexto.Height * 1.2;
                    }
                }
            }
            y += 8;
        }
    }

    /// <summary>Dibuja una imagen adjunta (escalada para no exceder el ancho ni el alto útil de una página).</summary>
    private static void DibujarImagen(ref XGraphics gfx, ref double y, byte[] bytes, double anchoMax, Action<double> nuevaPaginaSiFalta)
    {
        try
        {
            using var msImg = new MemoryStream(bytes);
            var ximg = XImage.FromStream(() => msImg);
            var escala = Math.Min(1.0, anchoMax / ximg.PointWidth);
            var ancho = ximg.PointWidth * escala;
            var alto = ximg.PointHeight * escala;

            var altoMaxPagina = AltoPagina - 2 * Margen;
            if (alto > altoMaxPagina)
            {
                var factor = altoMaxPagina / alto;
                alto *= factor;
                ancho *= factor;
            }

            nuevaPaginaSiFalta(alto + 8);
            gfx.DrawImage(ximg, Margen + 10, y, ancho, alto);
            y += alto + 8;
        }
        catch
        {
            // Si la imagen no se puede decodificar, se omite sin interrumpir el resto del PDF.
        }
    }

    /// <summary>Ajusta el texto a líneas que no excedan <paramref name="anchoMax"/>, respetando saltos de línea existentes.</summary>
    private static List<string> AjustarLineas(XGraphics gfx, string texto, XFont font, double anchoMax)
    {
        var lineas = new List<string>();
        if (string.IsNullOrEmpty(texto)) return lineas;

        foreach (var parrafo in texto.Split('\n'))
        {
            if (parrafo.Length == 0) { lineas.Add(""); continue; }

            var actual = new StringBuilder();
            foreach (var palabra in parrafo.Split(' '))
            {
                var candidato = actual.Length == 0 ? palabra : actual + " " + palabra;
                if (actual.Length == 0 || gfx.MeasureString(candidato, font).Width <= anchoMax)
                {
                    actual.Clear();
                    actual.Append(candidato);
                }
                else
                {
                    lineas.Add(actual.ToString());
                    actual.Clear();
                    actual.Append(palabra);
                }
            }
            lineas.Add(actual.ToString());
        }
        return lineas;
    }
}
