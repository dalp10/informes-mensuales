using InformesMensuales.Models;

namespace InformesMensuales.Services;

public class EntregableFlujoService
{
    private readonly CarpetaEntregableService _carpetas;
    private readonly EntregableValidacionService _validacion;
    private readonly AnexoGeneratorService _anexos;
    private readonly MineduDocumentService _documentos;
    private readonly EntregableUnificadoService _unificado;
    private readonly GeneracionLogService _log;
    private readonly AzureDevOpsService _azdo;
    private readonly ILogger<EntregableFlujoService> _logger;

    public EntregableFlujoService(
        CarpetaEntregableService carpetas,
        EntregableValidacionService validacion,
        AnexoGeneratorService anexos,
        MineduDocumentService documentos,
        EntregableUnificadoService unificado,
        GeneracionLogService log,
        AzureDevOpsService azdo,
        ILogger<EntregableFlujoService> logger)
    {
        _carpetas   = carpetas;
        _validacion = validacion;
        _anexos     = anexos;
        _documentos = documentos;
        _unificado  = unificado;
        _log        = log;
        _azdo       = azdo;
        _logger     = logger;
    }

    public async Task<FlujoCompletoResult> EjecutarAsync(
        MineduDatos datos,
        IProgress<FlujoCompletoResult>? progress = null,
        bool crearEstructura = true,
        CancellationToken ct = default)
    {
        var result = new FlujoCompletoResult();
        void Report(int pct, string paso, bool ok, string? detalle = null)
        {
            result.Porcentaje = pct;
            result.Pasos.Add(new FlujoCompletoPaso { Nombre = paso, Ok = ok, Detalle = detalle });
            progress?.Report(result);
        }

        // Pasos largos: se agregan como "en curso" y se actualizan en vivo para que el usuario
        // vea qué se está haciendo (p. ej. "Imprimiendo PDF 45/80…") en lugar de una barra congelada.
        FlujoCompletoPaso Comenzar(int pct, string paso, string detalle)
        {
            var p = new FlujoCompletoPaso { Nombre = paso, Ok = true, Detalle = detalle };
            result.Porcentaje = pct;
            result.Pasos.Add(p);
            progress?.Report(result);
            return p;
        }

        void Actualizar(FlujoCompletoPaso p, int pct, string detalle)
        {
            p.Detalle = detalle;
            result.Porcentaje = pct;
            progress?.Report(result);
        }

        void Terminar(FlujoCompletoPaso p, int pct, bool ok, string? detalle)
        {
            p.Ok = ok;
            p.Detalle = detalle;
            result.Porcentaje = pct;
            progress?.Report(result);
        }

        try
        {
            _log.Escribir(datos.CarpetaEntregable, "Inicio flujo completo.");

            var form = _validacion.ValidarFormulario(datos, requiereSinad: true);
            if (!form.EsValido)
            {
                result.Error = string.Join(" ", form.Errores);
                Report(5, "Validar formulario", false, result.Error);
                return result;
            }
            Report(10, "Validar formulario", true);

            ct.ThrowIfCancellationRequested();

            if (crearEstructura)
            {
                var est = _carpetas.CrearEstructura(datos.CarpetaEntregable);
                Report(15, "Crear subcarpetas", est.Ok, est.Ok ? string.Join(", ", est.Creadas) : est.Error);
                if (!est.Ok)
                {
                    result.Error = est.Error;
                    return result;
                }
            }

            ct.ThrowIfCancellationRequested();

            if (datos.Azdo.IncluirEnFlujoCompleto && datos.Azdo.FechaDesde.HasValue)
            {
                // Va ANTES del pre-flight/verificación: si Anexo 1 (u otro) espera Actividades.csv
                // o PDFs de Azure DevOps, deben existir antes de que el pre-flight los valide.
                // No debe bloquear el resto del flujo si Azure DevOps no responde: es una
                // automatización opcional, no un requisito para generar el entregable.
                var pasoAzdo = Comenzar(16, "Azure DevOps", "Generando ExcelCSV\\Actividades.csv…");
                try
                {
                    await _azdo.GenerarActividadesCsvAsync(datos, datos.Azdo.AssignedTo, datos.Azdo.FechaDesde.Value, datos.Azdo.FechaHasta);

                    Actualizar(pasoAzdo, 17, "Buscando work items del rango…");
                    var items = await _azdo.BuscarWorkItemsAsync(datos.Azdo.AssignedTo, datos.Azdo.FechaDesde.Value, datos.Azdo.FechaHasta);

                    var exitos = 0;
                    for (var i = 0; i < items.Count; i++)
                    {
                        ct.ThrowIfCancellationRequested();
                        var item = items[i];
                        // 17% → 24% mientras avanza el lote, con el ticket actual visible.
                        var pct = 17 + (int)((i + 1) / (double)Math.Max(items.Count, 1) * 7);
                        Actualizar(pasoAzdo, pct, $"Imprimiendo PDF {i + 1}/{items.Count}: {item.TipoWorkItem} {item.Id} — {item.Titulo}");
                        var r = await _azdo.ImprimirWorkItemComoPdfAsync(datos, item.Id.ToString());
                        if (r.Ok) exitos++;
                    }
                    Terminar(pasoAzdo, 24, true, $"Actividades.csv + {exitos}/{items.Count} PDF(s)");
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex)
                {
                    _logger.LogWarning(ex, "Azure DevOps: no se pudo completar la automatización del flujo completo");
                    Terminar(pasoAzdo, 24, false, "No se pudo traer datos de Azure DevOps: " + ex.Message);
                }
            }

            var ver = _validacion.VerificarCarpeta(datos);
            Report(25, "Verificar carpeta", ver.CarpetaExiste, $"{ver.TotalOk}/{ver.Total} listos");
            if (!ver.CarpetaExiste)
            {
                result.Error = "La carpeta del entregable no existe.";
                return result;
            }
            var erroresPreflight = ver.Items
                .Where(i => i.Estado == ChecklistEstado.Error)
                .Take(5)
                .Select(i => $"{i.Titulo}: {i.Detalle}")
                .ToList();
            if (erroresPreflight.Count > 0)
            {
                result.Error = "Pre-flight bloqueado. Corrige: " + string.Join(" | ", erroresPreflight);
                Report(30, "Pre-flight", false, result.Error);
                _log.Escribir(datos.CarpetaEntregable, result.Error);
                return result;
            }
            Report(30, "Pre-flight", true, "Sin bloqueos críticos.");

            ct.ThrowIfCancellationRequested();

            var pasoAnexos = Comenzar(32, "Generar anexos", "Generando ANEXO 1…N (tablas, evidencias y conversión a PDF)…");
            var anexos = await _anexos.GenerarTodosAsync(datos);
            Terminar(pasoAnexos, 50, anexos.Ok,
                anexos.Ok ? $"{anexos.Detalles.Count} anexo(s)" : string.Join("; ", anexos.Errores));
            if (!anexos.Ok && anexos.Errores.Count > 0)
                _log.Escribir(datos.CarpetaEntregable, "Anexos con errores: " + string.Join("; ", anexos.Errores));

            ct.ThrowIfCancellationRequested();

            var pasoCarta = Comenzar(55, "Carta de elevación", "Generando Word y convirtiendo a PDF…");
            var docx1 = await _documentos.GenerarCartaElevacionAsync(datos);
            _documentos.GuardarDocxEnCarpetaEntregable(datos, datos.NombreArchivoCartaElevacionDocx, docx1);
            var r1 = await _documentos.GenerarCartaElevacionPdfAsync(datos);
            var ruta1 = _documentos.GuardarPdfEnCarpetaEntregable(datos, datos.NombreArchivoCartaElevacionPdf, r1);
            Terminar(pasoCarta, 65, ruta1 is not null || r1.Bytes.Length > 0, ruta1);

            ct.ThrowIfCancellationRequested();

            var pasoEntregable = Comenzar(68, "Entregable producto", "Generando Word y convirtiendo a PDF…");
            var docx8 = await _documentos.GenerarEntregableAsync(datos);
            _documentos.GuardarDocxEnCarpetaEntregable(datos, datos.NombreArchivoEntregableProductoDocx, docx8);
            var r8 = await _documentos.GenerarEntregablePdfAsync(datos);
            var ruta8 = _documentos.GuardarPdfEnCarpetaEntregable(datos, datos.NombreArchivoEntregableProductoPdf, r8);
            Terminar(pasoEntregable, 75, ruta8 is not null || r8.Bytes.Length > 0, ruta8);

            ct.ThrowIfCancellationRequested();

            var lista = _unificado.ListarPdfDisponibles(datos);
            if (lista.Count == 0)
            {
                result.Error = "No hay PDFs para unificar.";
                Report(90, "PDF unificado", false, result.Error);
                return result;
            }

            var pasoUni = Comenzar(80, "PDF unificado", $"Uniendo {lista.Count} PDF(s) en el entregable único…");
            var uni = _unificado.Unificar(datos, lista);
            Terminar(pasoUni, 95, uni.Ok, uni.RutaPdf);
            if (!uni.Ok)
            {
                result.Error = uni.Error;
                return result;
            }

            result.Ok = true;
            result.RutaPdfUnificado = uni.RutaPdf;
            result.Porcentaje = 100;
            _log.Escribir(datos.CarpetaEntregable, $"Flujo completo OK. Unificado: {uni.RutaPdf}");
            progress?.Report(result);
            return result;
        }
        catch (OperationCanceledException)
        {
            result.Error = "Operación cancelada.";
            _log.Escribir(datos.CarpetaEntregable, result.Error);
            return result;
        }
        catch (Exception ex)
        {
            result.Error = ex.Message;
            _log.Escribir(datos.CarpetaEntregable, "Error flujo: " + ex.Message);
            return result;
        }
    }
}
