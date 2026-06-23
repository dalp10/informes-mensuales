using System.Globalization;
using System.Text.RegularExpressions;

namespace InformesMensuales.Services;

/// <summary>Limpia y mejora textos extraídos de PDFs de reuniones Azure Boards.</summary>
internal static class ReunionTextoHelper
{
    /// <summary>Máximo de oraciones en la columna Descripción principal.</summary>
    private const int MaxOracionesDescripcion = 2;

    /// <summary>Máximo de caracteres en Descripción (estilo informe MINEDU).</summary>
    private const int MaxCharsDescripcion = 320;

    /// <summary>Máximo de frases de acuerdo a listar.</summary>
    private const int MaxFrasesAcuerdos = 3;

    /// <summary>Máximo de caracteres en Acuerdos sostenidos.</summary>
    private const int MaxCharsAcuerdos = 340;

    private const int MaxCharsPorAcuerdo = 130;

    private static readonly string[] PrefijosRuido =
    [
        @"(?i)^Descripci[oó]n de la tarea\s*:\s*",
        @"(?i)^de la tarea\s*:\s*",
        @"(?i)^Description\s*:\s*",
        @"(?i)^Detalle\s*:\s*",
        @"(?i)^Objetivo\s*:\s*",
    ];

    /// <summary>Azure Boards: Finish Date: 05/20/2026 12:00 AM (formato MM/dd/yyyy)</summary>
    private static readonly Regex RxFinishDate = new(
        @"(?i)Finish\s+Date\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})",
        RegexOptions.Compiled);

    private static readonly Regex RxStartDate = new(
        @"(?i)Start\s+Date\s*:\s*(\d{1,2})/(\d{1,2})/(\d{4})",
        RegexOptions.Compiled);

    private static readonly string[] FormatosFechaAzure =
    [
        "M/d/yyyy", "MM/dd/yyyy", "M/d/yy", "MM/dd/yy",
    ];

    private static readonly Regex RxAcuerdosEnTexto = new(
        @"(?i)(?:Se acord[oó]|Qued[oó] (?:definido|establecido|pendiente)|" +
        @"(?:Revisi[oó]n|Implementaci[oó]n|Definici[oó]n|Actualizaci[oó]n|Priorizaci[oó]n|" +
        @"Asignaci[oó]n|Identificaci[oó]n|An[aá]lisis|Depuraci[oó]n|Correcci[oó]n|Validaci[oó]n)" +
        @"[^.!?]{10,}[.!?])",
        RegexOptions.Compiled);

    public static string LimpiarTitulo(string titulo)
    {
        titulo = titulo.Replace('_', ' ').Trim(' ', '-', '–', '—');
        titulo = NormalizarEspacios(titulo);
        titulo = Regex.Replace(titulo, @"\s+-\s*$", "");
        return titulo;
    }

    /// <summary>
    /// Obtiene la fecha para la tabla: primero <c>Finish Date</c> del PDF, luego nombre de archivo, luego otras fechas.
    /// </summary>
    public static string ExtraerFechaPreferida(string textoPdf, string? fechaDesdeNombre = null)
    {
        var finish = ExtraerFechaCampoAzure(textoPdf, RxFinishDate);
        if (!string.IsNullOrEmpty(finish))
            return finish;

        var start = ExtraerFechaCampoAzure(textoPdf, RxStartDate);
        if (!string.IsNullOrEmpty(start))
            return start;

        if (!string.IsNullOrWhiteSpace(fechaDesdeNombre))
        {
            var desdeNombre = NormalizarFecha(fechaDesdeNombre);
            if (!string.IsNullOrEmpty(desdeNombre))
                return desdeNombre;
        }

        return NormalizarFecha(BuscarPrimeraFechaEnTexto(textoPdf));
    }

    /// <summary>Lee Finish Date del PDF y devuelve solo dd/MM/yyyy (sin hora).</summary>
    public static string ExtraerFechaFinishDate(string texto)
        => ExtraerFechaCampoAzure(texto, RxFinishDate);

    /// <summary>
    /// Azure DevOps exporta fechas como MM/dd/yyyy (ej. 05/20/2026 = 20 de mayo).
    /// Se convierte a dd/MM/yyyy para la tabla del informe.
    /// </summary>
    private static string ExtraerFechaCampoAzure(string texto, Regex patron)
    {
        if (string.IsNullOrWhiteSpace(texto)) return "";

        var m = patron.Match(texto);
        if (!m.Success) return "";

        var token = $"{m.Groups[1].Value}/{m.Groups[2].Value}/{m.Groups[3].Value}";

        if (DateTime.TryParseExact(token, FormatosFechaAzure, CultureInfo.InvariantCulture,
                DateTimeStyles.None, out var dt))
            return dt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);

        // MM/dd manual: grupo1 = mes, grupo2 = día
        var mes  = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
        var dia  = int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
        var anio = int.Parse(m.Groups[3].Value, CultureInfo.InvariantCulture);

        if (mes is >= 1 and <= 12 && dia is >= 1 and <= 31)
        {
            try
            {
                return new DateTime(anio, mes, dia)
                    .ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
            }
            catch { /* siguiente fallback */ }
        }

        return "";
    }

    private static string? BuscarPrimeraFechaEnTexto(string texto)
    {
        var m = Regex.Match(texto, @"\b(\d{1,2}/\d{1,2}/\d{4})\b");
        return m.Success ? m.Groups[1].Value : null;
    }

    public static string NormalizarFecha(string? fecha)
    {
        if (string.IsNullOrWhiteSpace(fecha)) return "";

        var f = fecha.Trim();
        string[] formatos =
        [
            "dd/MM/yyyy", "d/M/yyyy", "dd/MM/yy", "d/M/yy",
            "MM/dd/yyyy", "M/d/yyyy",
            "yyyy-MM-dd",
        ];

        foreach (var fmt in formatos)
        {
            if (DateTime.TryParseExact(f, fmt, CultureInfo.InvariantCulture,
                    DateTimeStyles.None, out var dt))
                return dt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
        }

        if (DateTime.TryParse(f, CultureInfo.GetCultureInfo("es-PE"),
                DateTimeStyles.None, out var dtEs))
            return dtEs.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);

        var m = Regex.Match(f, @"(\d{1,2})/(\d{1,2})/(\d{4})");
        if (m.Success)
        {
            var a = int.Parse(m.Groups[1].Value);
            var b = int.Parse(m.Groups[2].Value);
            var y = int.Parse(m.Groups[3].Value);
            // Preferir día/mes (Perú): si el primero > 12, es día
            var (dia, mes) = a > 12 ? (a, b) : b > 12 ? (b, a) : (a, b);
            if (mes is >= 1 and <= 12 && dia is >= 1 and <= 31)
                return new DateTime(y, mes, dia).ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
        }

        return f;
    }

    public static (string Descripcion, string Acuerdos) ExtraerYMejorar(
        string textoPdf, string titulo, string? fechaReunion = null)
    {
        var texto = NormalizarEspacios(textoPdf);
        titulo = LimpiarTitulo(titulo);

        var descRaw = ExtraerBloque(texto,
            ["Descripción de la tarea", "Description", "Descripción principal", "Detalle de la reunión"],
            ["Acuerdos sostenidos", "Acuerdos", "Comentarios", "Discussion", "History", "System Info"]);

        var acuRaw = ExtraerBloque(texto,
            ["Acuerdos sostenidos", "Acuerdos:", "Comentarios relevantes", "Discussion", "History"],
            ["System Info", "Attachments", "Links", "Related Work", "Tags"]);

        if (string.IsNullOrWhiteSpace(descRaw))
            descRaw = ExtraerOracionReunion(texto);

        if (string.IsNullOrWhiteSpace(acuRaw) || EsTextoDuplicado(acuRaw, descRaw))
            acuRaw = ExtraerAcuerdosPorPatrones(texto);

        if (EsTextoDuplicado(acuRaw, descRaw))
            acuRaw = ExtraerAcuerdosPorPatrones(texto, excluir: descRaw);

        var descripcion = ResumirDescripcion(MejorarDescripcion(descRaw, titulo));
        var acuerdos    = ResumirAcuerdos(MejorarAcuerdos(acuRaw, descripcion));

        return (descripcion, acuerdos);
    }

    private static string ExtraerBloque(string texto, string[] inicios, string[] fines)
    {
        foreach (var ini in inicios)
        {
            var idx = IndexOfIgnoreCase(texto, ini);
            if (idx < 0) continue;

            var start = idx + ini.Length;
            while (start < texto.Length && ": \t".Contains(texto[start]))
                start++;

            var end = texto.Length;
            foreach (var fin in fines)
            {
                var fidx = IndexOfIgnoreCase(texto, fin, start);
                if (fidx > start && fidx < end)
                    end = fidx;
            }

            var slice = LimpiarPrefijos(texto[start..end].Trim());
            if (slice.Length > 50)
                return slice;
        }

        return "";
    }

    private static string ExtraerOracionReunion(string texto)
    {
        var patrones = new[]
        {
            @"(?i)Se llev[oó] a cabo una sesi[oó]n[^.!?]+[.!?]",
            @"(?i)Particip(?:ar|ó) en la reuni[oó]n[^.!?]+[.!?]",
            @"(?i)(?:Implementar|Analizar|Atender|Coordinar)[^.!?]{40,}[.!?]",
        };

        foreach (var p in patrones)
        {
            var m = Regex.Match(texto, p);
            if (m.Success)
                return LimpiarPrefijos(m.Value);
        }

        return ExtraerParrafoLargo(texto, 0);
    }

    private static string ExtraerAcuerdosPorPatrones(string texto, string? excluir = null)
    {
        var matches = RxAcuerdosEnTexto.Matches(texto)
            .Select(m => LimpiarPrefijos(m.Value.Trim()))
            .Where(s => s.Length > 25)
            .Where(s => excluir is null || !EsTextoDuplicado(s, excluir))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .Take(MaxFrasesAcuerdos)
            .ToList();

        if (matches.Count == 0)
            return "";

        return string.Join("; ", matches);
    }

    private static string MejorarDescripcion(string raw, string titulo)
    {
        raw = LimpiarPrefijos(raw);
        raw = Regex.Replace(raw, @"\(\d{1,2}:\d{2}:\d{2}\)", "").Trim();
        raw = NormalizarEspacios(raw);

        if (string.IsNullOrWhiteSpace(raw))
            return GenerarDescripcionDesdeTitulo(titulo);

        if (!char.IsUpper(raw[0]))
            raw = char.ToUpper(raw[0]) + raw[1..];

        if (raw.Length < 120 &&
            !Regex.IsMatch(raw, @"^(Participar|Implementar|Analizar|Atender|Realizar|Se llev|Coordinar)",
                RegexOptions.IgnoreCase))
        {
            if (titulo.Contains("REUNI", StringComparison.OrdinalIgnoreCase) ||
                titulo.Contains("TEAMS", StringComparison.OrdinalIgnoreCase))
                raw = $"Participar en la reunión técnica para alinear requerimientos y aspectos técnicos del {titulo}.";
            else if (titulo.Contains("PLANIFIC", StringComparison.OrdinalIgnoreCase))
                raw = "Participar en la sesión de planificación y coordinación del equipo SIAGIE.";
            else if (titulo.Contains("BUG", StringComparison.OrdinalIgnoreCase))
                raw = "Analizar y atender las incidencias (bugs) reportadas en el periodo.";
        }

        if (!raw.EndsWith('.'))
            raw += ".";

        return raw;
    }

    private static string MejorarAcuerdos(string raw, string descripcion)
    {
        raw = LimpiarPrefijos(raw);
        raw = NormalizarEspacios(raw);

        if (string.IsNullOrWhiteSpace(raw) || EsTextoDuplicado(raw, descripcion))
            return "";

        // Unir frases repetidas al inicio de la descripción
        if (descripcion.Length > 60 &&
            raw.StartsWith(descripcion[..Math.Min(60, descripcion.Length)], StringComparison.OrdinalIgnoreCase))
            return "";

        raw = Regex.Replace(raw, @"\(\d{1,2}:\d{2}:\d{2}\)", "").Trim();

        if (!raw.EndsWith('.'))
            raw += ".";

        return raw;
    }

    private static string GenerarDescripcionDesdeTitulo(string titulo)
    {
        if (titulo.Contains("REUNI", StringComparison.OrdinalIgnoreCase))
            return $"Participar en la reunión técnica: {titulo}.";
        if (titulo.Contains("PLANIFIC", StringComparison.OrdinalIgnoreCase))
            return $"Participar en la sesión de planificación y coordinación: {titulo}.";
        if (titulo.Contains("BUG", StringComparison.OrdinalIgnoreCase))
            return $"Analizar, diagnosticar y atender las incidencias (bugs) reportadas: {titulo}.";
        return $"Desarrollar las actividades correspondientes a: {titulo}.";
    }

    private static string LimpiarPrefijos(string s)
    {
        foreach (var p in PrefijosRuido)
            s = Regex.Replace(s, p, "");
        return NormalizarEspacios(s);
    }

    private static bool EsTextoDuplicado(string a, string b)
    {
        if (string.IsNullOrWhiteSpace(a) || string.IsNullOrWhiteSpace(b)) return false;
        a = NormalizarEspacios(a);
        b = NormalizarEspacios(b);
        if (a.Equals(b, StringComparison.OrdinalIgnoreCase)) return true;

        var min = Math.Min(a.Length, b.Length);
        if (min < 80) return false;
        var prefijo = Math.Min(120, min);
        return a[..prefijo].Equals(b[..prefijo], StringComparison.OrdinalIgnoreCase);
    }

    private static string ExtraerParrafoLargo(string texto, int indice)
    {
        var parrafos = Regex.Split(NormalizarEspacios(texto), @"(?<=[.!?])\s+")
            .Select(LimpiarPrefijos)
            .Where(p => p.Length > 100)
            .Where(p => !p.StartsWith("Task ", StringComparison.OrdinalIgnoreCase))
            .Where(p => !Regex.IsMatch(p, @"^(ID|State|Area|Iteration|Assigned|Work Item)\b", RegexOptions.IgnoreCase))
            .ToList();

        return indice < parrafos.Count ? parrafos[indice] : "";
    }

    private static int IndexOfIgnoreCase(string text, string value, int start = 0)
        => text.IndexOf(value, start, StringComparison.OrdinalIgnoreCase);

    private static string NormalizarEspacios(string s)
        => Regex.Replace(s, @"\s+", " ").Trim();

    private static string ResumirDescripcion(string texto)
        => ResumirPorOraciones(texto, MaxOracionesDescripcion, MaxCharsDescripcion);

    private static string ResumirAcuerdos(string texto)
    {
        if (string.IsNullOrWhiteSpace(texto)) return "";

        // Si ya viene como frases separadas por ";", acortar cada una
        if (texto.Contains(';'))
        {
            var partes = texto.Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries)
                .Take(MaxFrasesAcuerdos)
                .Select(p => ResumirPorOraciones(p, 1, MaxCharsPorAcuerdo))
                .Where(p => p.Length > 0)
                .ToList();
            return UnirConLimite(partes, "; ", MaxCharsAcuerdos);
        }

        var frases = RxAcuerdosEnTexto.Matches(texto)
            .Select(m => ResumirPorOraciones(LimpiarPrefijos(m.Value.Trim()), 1, MaxCharsPorAcuerdo))
            .Where(s => s.Length > 20)
            .Take(MaxFrasesAcuerdos)
            .ToList();

        if (frases.Count >= 2)
            return UnirConLimite(frases, "; ", MaxCharsAcuerdos);

        return ResumirPorOraciones(texto, MaxFrasesAcuerdos, MaxCharsAcuerdos);
    }

    private static string ResumirPorOraciones(string texto, int maxOraciones, int maxChars)
    {
        if (string.IsNullOrWhiteSpace(texto)) return "";

        var oraciones = DividirOraciones(texto);
        var sb = new System.Text.StringBuilder();

        foreach (var oracion in oraciones.Take(maxOraciones))
        {
            var fragmento = oracion.Trim();
            if (fragmento.Length == 0) continue;

            var separador = sb.Length == 0 ? "" : " ";
            if (sb.Length + separador.Length + fragmento.Length > maxChars)
            {
                var restante = maxChars - sb.Length - separador.Length;
                if (restante > 40)
                    sb.Append(separador).Append(TruncarEnPalabra(fragmento, restante));
                break;
            }

            sb.Append(separador).Append(fragmento);
        }

        var resultado = sb.ToString().Trim();
        if (resultado.Length == 0)
            resultado = TruncarEnPalabra(texto, maxChars);

        if (!resultado.EndsWith('.') && !resultado.EndsWith('…'))
            resultado += ".";

        return resultado;
    }

    private static List<string> DividirOraciones(string texto)
    {
        return Regex.Split(NormalizarEspacios(texto), @"(?<=[.!?])\s+")
            .Select(LimpiarPrefijos)
            .Where(o => o.Length > 15)
            .Where(o => !Regex.IsMatch(o, @"^(ID|State|Area|Iteration|Assigned|Work Item|Microsoft Teams)\b",
                RegexOptions.IgnoreCase))
            .ToList();
    }

    private static string UnirConLimite(IEnumerable<string> partes, string separador, int maxTotal)
    {
        var sb = new System.Text.StringBuilder();
        foreach (var p in partes)
        {
            var add = sb.Length == 0 ? p : separador + p;
            if (sb.Length + add.Length > maxTotal) break;
            sb.Append(add);
        }

        var r = sb.ToString().Trim();
        if (r.Length > 0 && !r.EndsWith('.'))
            r += ".";
        return r;
    }

    private static string TruncarEnPalabra(string texto, int max)
    {
        if (texto.Length <= max) return texto;
        var corte = texto.LastIndexOf(' ', Math.Min(max, texto.Length - 1));
        if (corte < max / 2) corte = max;
        return texto[..corte].TrimEnd(',', ';', ' ') + "…";
    }
}
