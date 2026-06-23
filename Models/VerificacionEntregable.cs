namespace InformesMensuales.Models;

public enum ChecklistEstado
{
    Ok,
    Advertencia,
    Error,
    Info,
}

public class VerificacionEntregableResult
{
    public bool CarpetaExiste { get; set; }
    public List<ChecklistItem> Items { get; set; } = [];
    public List<string> ErroresFormulario { get; set; } = [];
    public int TotalOk => Items.Count(i => i.Estado == ChecklistEstado.Ok);
    public int Total => Items.Count;
}

public class ValidacionFormularioResult
{
    public bool EsValido { get; set; }
    public List<string> Errores { get; set; } = [];
}
