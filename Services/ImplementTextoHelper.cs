using System.Globalization;
using System.Text.RegularExpressions;

namespace InformesMensuales.Services;

/// <summary>Texto resumido para anexos Implements / desarrollo (3 columnas).</summary>
internal static class ImplementTextoHelper
{
    internal const char SepTituloCuerpo = '\u001e';

    private const int MaxOracionesCuerpo = 2;
    private const int MaxCharsCuerpo = 420;

    private static readonly string[] PrefijosRuido =
    [
        @"(?i)^Descripci[oó]n de la tarea\s*:\s*",
        @"(?i)^Description\s*:\s*",
        @"(?i)^de la tarea\s*:\s*",
    ];

    public static string LimpiarTituloDesdeArchivo(string titulo)
    {
        titulo = titulo.Replace('_', ' ').Trim(' ', '-', '–');
        titulo = Regex.Replace(titulo, @"\s+", " ").Trim();
        titulo = Regex.Replace(titulo, @"\s+-\s*$", "");
        return titulo;
    }

    public static string ExtraerCuerpoDescripcion(string textoPdf)
    {
        if (string.IsNullOrWhiteSpace(textoPdf)) return "";

        var bloque = ExtraerBloque(textoPdf,
            ["Descripción de la tarea", "Description", "Descripción"],
            ["Discussion", "Comentarios", "System Info", "History", "Acuerdos"]);

        if (string.IsNullOrWhiteSpace(bloque))
            bloque = ExtraerParrafoTecnico(textoPdf);

        bloque = LimpiarPrefijos(bloque);
        bloque = Regex.Replace(bloque, @"\(\d{1,2}:\d{2}:\d{2}\)", "").Trim();

        return ResumirCuerpo(bloque);
    }

    /// <summary>Celda Descripción: título + separador + cuerpo (Word aplica negrita al título).</summary>
    public static string FormatearCeldaDescripcion(string titulo, string cuerpo)
    {
        titulo = LimpiarTituloDesdeArchivo(titulo);
        cuerpo = ResumirCuerpo(cuerpo);

        if (string.IsNullOrWhiteSpace(cuerpo))
            cuerpo = "Desarrollo y documentación de la actividad asignada en el periodo del entregable.";

        return $"{titulo}{SepTituloCuerpo}{cuerpo}";
    }

    private static string ResumirCuerpo(string texto)
    {
        if (string.IsNullOrWhiteSpace(texto)) return "";

        var oraciones = Regex.Split(texto.Trim(), @"(?<=[.!?])\s+")
            .Select(LimpiarPrefijos)
            .Where(o => o.Length > 40)
            .Where(o => !Regex.IsMatch(o, @"^(ID|State|Area|Assigned|Task|Work Item)\b", RegexOptions.IgnoreCase))
            .Take(MaxOracionesCuerpo)
            .ToList();

        var sb = new System.Text.StringBuilder();
        foreach (var o in oraciones)
        {
            if (sb.Length + o.Length + 1 > MaxCharsCuerpo) break;
            if (sb.Length > 0) sb.Append(' ');
            sb.Append(o);
        }

        var r = sb.ToString().Trim();
        if (r.Length > 0 && !r.EndsWith('.'))
            r += ".";
        return r;
    }

    private static string ExtraerBloque(string texto, string[] inicios, string[] fines)
    {
        foreach (var ini in inicios)
        {
            var idx = texto.IndexOf(ini, StringComparison.OrdinalIgnoreCase);
            if (idx < 0) continue;

            var start = idx + ini.Length;
            while (start < texto.Length && ": \t".Contains(texto[start]))
                start++;

            var end = texto.Length;
            foreach (var fin in fines)
            {
                var fidx = texto.IndexOf(fin, start, StringComparison.OrdinalIgnoreCase);
                if (fidx > start && fidx < end)
                    end = fidx;
            }

            var slice = LimpiarPrefijos(texto[start..end].Trim());
            if (slice.Length > 50)
                return slice;
        }

        return "";
    }

    private static string ExtraerParrafoTecnico(string texto)
    {
        var m = Regex.Match(texto,
            @"(?i)(?:Se (?:implement|desarroll|corrig|ajust|resolv)|Soluci[oó]n de|Resoluci[oó]n de|Correcci[oó]n de)[^.!?]{30,}[.!?]");
        return m.Success ? LimpiarPrefijos(m.Value) : "";
    }

    private static string LimpiarPrefijos(string s)
    {
        foreach (var p in PrefijosRuido)
            s = Regex.Replace(s, p, "");
        return Regex.Replace(s, @"\s+", " ").Trim();
    }
}
