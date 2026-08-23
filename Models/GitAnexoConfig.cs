namespace InformesMensuales.Models;

/// <summary>Datos del ANEXO GIT (evidencia de repositorio + capturas).</summary>
public class GitAnexoConfig
{
    /// <summary>URL del repositorio GIT (hipervínculo en el Word).</summary>
    public string UrlGit { get; set; } = "https://git.minedu.gob.pe/DESARROLLADOR231_USI";

    /// <summary>Si está activo, se usa <see cref="RutaWordExistente"/> tal cual (con su propio formato)
    /// en vez de generar el ANEXO 7 desde la plantilla + imágenes.</summary>
    public bool UsarWordExistente { get; set; }

    /// <summary>Ruta del .docx ya elaborado por el usuario para el ANEXO 7.</summary>
    public string RutaWordExistente { get; set; } = "";
}
