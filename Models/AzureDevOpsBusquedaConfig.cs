namespace InformesMensuales.Models;

/// <summary>Filtros de búsqueda de Azure DevOps (Assigned To + rango de fechas), persistidos con el entregable.</summary>
public class AzureDevOpsBusquedaConfig
{
    /// <summary>Nombre exacto o la macro "@Me" (usuario del PAT configurado).</summary>
    public string AssignedTo { get; set; } = "@Me";

    public DateTime? FechaDesde { get; set; } = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1);

    public DateTime? FechaHasta { get; set; } = DateTime.Today;

    /// <summary>Si está activo, "Generar todo" trae automáticamente el Actividades.csv y los PDF de
    /// Azure DevOps (Task/Bugs/Unit Test/Meet) antes de generar los anexos.</summary>
    public bool IncluirEnFlujoCompleto { get; set; }
}
