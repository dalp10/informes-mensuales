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

    public EntregableFlujoService(
        CarpetaEntregableService carpetas,
        EntregableValidacionService validacion,
        AnexoGeneratorService anexos,
        MineduDocumentService documentos,
        EntregableUnificadoService unificado,
        GeneracionLogService log)
    {
        _carpetas   = carpetas;
        _validacion = validacion;
        _anexos     = anexos;
        _documentos = documentos;
        _unificado  = unificado;
        _log        = log;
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

            var anexos = await _anexos.GenerarTodosAsync(datos);
            Report(50, "Generar anexos", anexos.Ok,
                anexos.Ok ? $"{anexos.Detalles.Count} anexo(s)" : string.Join("; ", anexos.Errores));
            if (!anexos.Ok && anexos.Errores.Count > 0)
                _log.Escribir(datos.CarpetaEntregable, "Anexos con errores: " + string.Join("; ", anexos.Errores));

            ct.ThrowIfCancellationRequested();

            var r1 = await _documentos.GenerarCartaElevacionPdfAsync(datos);
            var ruta1 = _documentos.GuardarPdfEnCarpetaEntregable(datos, datos.NombreArchivoCartaElevacionPdf, r1);
            Report(65, "Carta de elevación", ruta1 is not null || r1.Bytes.Length > 0, ruta1);

            ct.ThrowIfCancellationRequested();

            var r8 = await _documentos.GenerarEntregablePdfAsync(datos);
            var ruta8 = _documentos.GuardarPdfEnCarpetaEntregable(datos, datos.NombreArchivoEntregableProductoPdf, r8);
            Report(75, "Entregable producto", ruta8 is not null || r8.Bytes.Length > 0, ruta8);

            ct.ThrowIfCancellationRequested();

            var lista = _unificado.ListarPdfDisponibles(datos);
            if (lista.Count == 0)
            {
                result.Error = "No hay PDFs para unificar.";
                Report(90, "PDF unificado", false, result.Error);
                return result;
            }

            var uni = _unificado.Unificar(datos, lista);
            Report(95, "PDF unificado", uni.Ok, uni.RutaPdf);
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
