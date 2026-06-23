namespace InformesMensuales.Models;

/// <summary>Perfil local del consultor (repos, sufijo, OS habitual).</summary>
public class PerfilUsuario
{
    public string Nombre { get; set; } = "Predeterminado";
    public string NumeroOS { get; set; } = "";
    public string SufijoUsuarioEntregable { get; set; } = "";
    public string NombreUnificadoPersonal { get; set; } = "";
    public string NombreServicioCorto { get; set; } = "";
    public List<GitRepo> Repositorios { get; set; } = [];
}
