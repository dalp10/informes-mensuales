using System.Text.Json;
using InformesMensuales.Models;
using InformesMensuales.Services;
using Microsoft.AspNetCore.Components;
using Microsoft.AspNetCore.Components.Forms;
using Microsoft.JSInterop;

namespace InformesMensuales.Components.Pages;

public partial class InformeMinedu : ComponentBase, IDisposable
{
    protected enum MineduTab { Inicio, Datos, Evidencias, Documentos, Unificado }

    [Inject] private MineduDocumentService MineduService { get; set; } = null!;
    [Inject] private AnexoGeneratorService AnexoService { get; set; } = null!;
    [Inject] private EntregableUnificadoService UnificadoService { get; set; } = null!;
    [Inject] private EntregableValidacionService ValidacionService { get; set; } = null!;
    [Inject] private MineduPersistenciaService PersistenciaService { get; set; } = null!;
    [Inject] private ExploradorWindowsService ExploradorService { get; set; } = null!;
    [Inject] private CarpetaEntregableService CarpetaService { get; set; } = null!;
    [Inject] private EntregableFlujoService FlujoService { get; set; } = null!;
    [Inject] private GeneracionLogService GeneracionLog { get; set; } = null!;
    [Inject] private VistaPreviaCsvService VistaPreviaService { get; set; } = null!;
    [Inject] private EmpaquetadoEntregableService EmpaquetadoService { get; set; } = null!;
    [Inject] private SalidasMantenimientoService SalidasService { get; set; } = null!;
    [Inject] private PerfilUsuarioService PerfilService { get; set; } = null!;
    [Inject] private AzureDevOpsService AzdoService { get; set; } = null!;
    [Inject] private IJSRuntime JS { get; set; } = null!;
    [Inject] private ILogger<InformeMinedu> Logger { get; set; } = null!;

    private readonly MineduDatos _datos = new()
    {
        FechaEmision        = DateTime.Today,
        FechaNotificacionOS = DateTime.Today.AddDays(-25),
    };

    private MineduTab _tab = MineduTab.Inicio;
    private bool _generando;
    private bool _generandoAnexos;
    private int _docActual;
    private string? _anexoPasoActual;
    private string? _docPasoActual;
    private string _error = "";
    private string _info = "";
    private bool _convirtioAPdf;
    private List<ResultadoDoc> _resultados = [];
    private AnexoGeneracionResult? _resultadoAnexos;
    private string _mensajeSonar = "";
    private string _mensajeGit = "";
    private bool _unificando;
    private EntregableUnificadoResult? _resultadoUnificado;
    private string _mensajeCarpeta = "";
    private List<PdfUnificadoItem> _pdfUnificadoLista = [];
    private string _mensajeListaUnificado = "";
    private VerificacionEntregableResult? _verificacion;
    private bool _verificando;
    private readonly List<string> _actividadLog = [];
    private List<string> _carpetasRecientes = [];
    private int? _evidenciaExpandida;
    private DotNetObjectReference<InformeMinedu>? _dotNetRef;
    private Timer? _autosaveTimer;
    private bool _pdfDragInit;
    private bool _flujoCompletoEnCurso;
    private FlujoCompletoResult? _flujoCompleto;
    private int _pasoWizard = 1;
    private string _carpetaCopiarOrigen = "";
    private VistaPreviaCsvResult? _vistaPreviaCsv;
    private bool _cargandoVistaPrevia;
    private string _perfilSeleccionado = "Predeterminado";
    private List<string> _perfilesDisponibles = [];
    private List<MesDisponible> _mesesDisponibles = [];
    private bool _cambiandoMes;

    private record MesDisponible(string Nombre, string Ruta, bool TieneConfig);
    private string _azdoIdOUrl = "";
    private bool _azdoImprimiendo;
    private bool _azdoOk;
    private string _azdoMensaje = "";
    private string? _azdoUltimaRuta;
    private bool _azdoBuscando;
    private bool _azdoBusquedaOk;
    private string _azdoMensajeBusqueda = "";
    private List<AzdoResultadoItem> _azdoResultados = [];
    private bool _azdoImprimiendoLote;
    private int _azdoProgresoLote;
    private int _azdoTotalLote;
    private string _azdoMensajeLote = "";
    private bool _azdoGenerandoCsv;
    private bool _azdoCsvOk;
    private string _azdoMensajeCsv = "";
    private string _azdoCategoriaCsv = "Task";
    private string _azdoNombreArchivoCsv = "";

    private class AzdoResultadoItem(WorkItemResumen item)
    {
        public WorkItemResumen Item { get; } = item;
        public bool Seleccionado { get; set; } = true;
    }

    protected override async Task OnAfterRenderAsync(bool firstRender)
    {
        if (firstRender)
        {
            _dotNetRef = DotNetObjectReference.Create(this);
            await CargarBorradorYNavegadorAsync();
            CargarMesesDisponibles();
            _perfilesDisponibles = PerfilService.ListarNombres();
            if (_perfilesDisponibles.Count == 0)
                _perfilesDisponibles = ["Predeterminado"];
            try
            {
                await JS.InvokeVoidAsync("informesMinedu.initShortcuts", _dotNetRef);
            }
            catch { /* ignorar */ }
            var cap = PdfConversionService.ObtenerCapacidad();
            LogActividad(cap.PuedePdf
                ? $"PDF: {cap.Descripcion}"
                : "PDF: instala LibreOffice para generar PDF automáticamente.");

            // Autoguardado periódico del borrador: para no perder lo escrito si se cierra
            // la pestaña o falla la conexión sin haber usado una acción que ya guarda (carpeta,
            // generar documento, etc.).
            _autosaveTimer = new Timer(async _ => await InvokeAsync(GuardarBorradorAsync),
                null, TimeSpan.FromSeconds(20), TimeSpan.FromSeconds(20));
        }

        if (_tab == MineduTab.Unificado && _pdfUnificadoLista.Count > 0 && !_pdfDragInit)
        {
            _pdfDragInit = true;
            try
            {
                await JS.InvokeVoidAsync("informesMinedu.initPdfDragDrop", "pdf-unificado-list", _dotNetRef);
            }
            catch { /* ignorar si JS no cargó */ }
        }
    }

    public void Dispose()
    {
        _dotNetRef?.Dispose();
        _autosaveTimer?.Dispose();
    }

    [JSInvokable]
    public void OnPdfDragDrop(int fromIndex, int toIndex) => MoverPdfArrastrado(fromIndex, toIndex);

    private async Task CargarBorradorYNavegadorAsync()
    {
        try
        {
            _carpetasRecientes = await JS.InvokeAsync<List<string>>("informesMinedu.getRecentFolders") ?? [];
            var draft = await JS.InvokeAsync<string?>("informesMinedu.loadDatosDraft");
            if (!string.IsNullOrWhiteSpace(draft))
            {
                using var doc = JsonDocument.Parse(draft);
                var root = doc.RootElement;
                if (root.TryGetProperty("datos", out var datosEl))
                {
                    var datos = datosEl.Deserialize<MineduDatos>();
                    if (datos is not null)
                        AplicarDatos(datos);
                }
                else
                {
                    var legacy = JsonSerializer.Deserialize<MineduDatos>(draft);
                    if (legacy is not null)
                        AplicarDatos(legacy);
                }
                if (root.TryGetProperty("pdfUnificado", out var pdfEl))
                {
                    var pdfs = pdfEl.Deserialize<List<PdfUnificadoItem>>();
                    if (pdfs?.Count > 0)
                        _pdfUnificadoLista = pdfs;
                }
                LogActividad("Borrador restaurado (formulario y lista PDF).");
            }
        }
        catch { /* localStorage no disponible */ }
    }

    private void IrTab(MineduTab tab)
    {
        _tab = tab;
        _error = "";
    }

    private async Task ToastAsync(string msg, string type = "info")
    {
        try { await JS.InvokeVoidAsync("informesMinedu.toast", msg, type); }
        catch { _info = msg; }
    }

    private void LogActividad(string msg)
    {
        var linea = $"{DateTime.Now:HH:mm:ss} — {msg}";
        _actividadLog.Insert(0, linea);
        if (_actividadLog.Count > 40)
            _actividadLog.RemoveAt(_actividadLog.Count - 1);
        GeneracionLog.Escribir(_datos.CarpetaEntregable, msg);
    }

    private void NormalizarCarpetasTablaEvidencias()
    {
        foreach (var ev in _datos.Evidencias)
            ev.CarpetaTabla = AnexoGeneratorService.NormalizarCarpetaTabla(ev.CarpetaTabla);
    }

    private async Task VerificarCarpetaAsync()
    {
        _verificando = true;
        _verificacion = null;
        _error = "";
        try
        {
            NormalizarCarpetasTablaEvidencias();
            var form = ValidacionService.ValidarFormulario(_datos);
            _verificacion = ValidacionService.VerificarCarpeta(_datos);
            if (!form.EsValido)
                _error = string.Join(" ", form.Errores);
            LogActividad($"Verificación: {_verificacion.TotalOk}/{_verificacion.Total} listos.");
            await ToastAsync("Carpeta verificada.", "success");
        }
        finally
        {
            _verificando = false;
        }
    }

    private async Task UsarCarpetaReciente(string ruta)
    {
        _datos.CarpetaEntregable = ruta;
        await GuardarBorradorAsync();
        CargarMesesDisponibles();
        await VerificarCarpetaAsync();
    }

    /// <summary>Escanea las carpetas hermanas de la carpeta actual (los meses del año).</summary>
    private void CargarMesesDisponibles()
    {
        _mesesDisponibles = [];
        try
        {
            var actual = _datos.CarpetaEntregable?.Trim();
            if (string.IsNullOrWhiteSpace(actual)) return;
            var padre = Path.GetDirectoryName(actual.TrimEnd('\\'));
            if (padre is null || !Directory.Exists(padre)) return;

            _mesesDisponibles = Directory.GetDirectories(padre)
                .OrderBy(Directory.GetCreationTime)
                .Select(d => new MesDisponible(
                    Path.GetFileName(d),
                    d,
                    File.Exists(PersistenciaService.RutaConfig(d))))
                .ToList();
        }
        catch { /* unidad no disponible: sin selector de meses */ }
    }

    /// <summary>
    /// Cambia al mes elegido: guarda automáticamente la config del mes actual en su carpeta
    /// (para no perder lo editado) y carga la config del mes destino si existe.
    /// </summary>
    private async Task CambiarMesAsync(string ruta)
    {
        if (string.IsNullOrWhiteSpace(ruta) ||
            string.Equals(ruta.TrimEnd('\\'), _datos.CarpetaEntregable?.Trim().TrimEnd('\\'), StringComparison.OrdinalIgnoreCase))
            return;

        _cambiandoMes = true;
        try
        {
            var carpetaActual = _datos.CarpetaEntregable?.Trim() ?? "";
            if (Directory.Exists(carpetaActual))
            {
                try
                {
                    await PersistenciaService.GuardarEnCarpetaAsync(carpetaActual, _datos, _pdfUnificadoLista);
                    LogActividad($"Config de {Path.GetFileName(carpetaActual)} guardada antes de cambiar de mes.");
                }
                catch (Exception ex)
                {
                    Logger.LogWarning(ex, "No se pudo guardar la config del mes actual antes de cambiar");
                }
            }

            var cfg = await PersistenciaService.CargarDesdeCarpetaAsync(ruta);
            if (cfg is not null)
            {
                AplicarDatos(cfg.Datos);
                _pdfUnificadoLista = cfg.PdfUnificado?.Count > 0 ? cfg.PdfUnificado : [];
                await ToastAsync($"Configuración de {Path.GetFileName(ruta)} cargada.", "success");
            }
            else
            {
                _pdfUnificadoLista = [];
                await ToastAsync($"{Path.GetFileName(ruta)} no tiene configuración guardada; se mantienen los datos actuales. Ajusta fechas y número de informe.", "warning");
            }

            _datos.CarpetaEntregable = ruta;
            _verificacion = null;
            _resultadoAnexos = null;
            _resultadoUnificado = null;
            _flujoCompleto = null;
            await GuardarBorradorAsync();
            CargarMesesDisponibles();
            LogActividad($"Mes activo: {Path.GetFileName(ruta)}");
        }
        finally
        {
            _cambiandoMes = false;
        }
    }

    private async Task GuardarBorradorAsync()
    {
        try
        {
            var json = JsonSerializer.Serialize(new
            {
                datos         = _datos,
                pdfUnificado  = _pdfUnificadoLista,
            });
            await JS.InvokeVoidAsync("informesMinedu.saveDatosDraft", json);
            if (!string.IsNullOrWhiteSpace(_datos.CarpetaEntregable))
                await JS.InvokeVoidAsync("informesMinedu.addRecentFolder", _datos.CarpetaEntregable.Trim());
            _carpetasRecientes = await JS.InvokeAsync<List<string>>("informesMinedu.getRecentFolders") ?? [];
        }
        catch { /* ignorar */ }
    }

    private async Task GuardarConfigEnCarpetaAsync()
    {
        _error = "";
        try
        {
            NormalizarCarpetasTablaEvidencias();
            await PersistenciaService.GuardarEnCarpetaAsync(_datos.CarpetaEntregable, _datos, _pdfUnificadoLista);
            LogActividad("Config guardada en entregable.config.json");
            await ToastAsync("Configuración guardada en la carpeta.", "success");
        }
        catch (Exception ex)
        {
            _error = ex.Message;
            await ToastAsync(ex.Message, "danger");
        }
    }

    private async Task CargarConfigDesdeCarpetaAsync()
    {
        _error = "";
        try
        {
            var cfg = await PersistenciaService.CargarDesdeCarpetaAsync(_datos.CarpetaEntregable);
            if (cfg is null)
            {
                await ToastAsync("No hay entregable.config.json en la carpeta.", "warning");
                return;
            }
            AplicarDatos(cfg.Datos);
            if (cfg.PdfUnificado?.Count > 0)
                _pdfUnificadoLista = cfg.PdfUnificado;
            LogActividad("Config cargada desde carpeta.");
            await ToastAsync("Configuración cargada.", "success");
            StateHasChanged();
        }
        catch (Exception ex)
        {
            _error = ex.Message;
        }
    }

    private void AplicarDatos(MineduDatos src)
    {
        _datos.CarpetaEntregable = src.CarpetaEntregable;
        _datos.NumeroInforme = src.NumeroInforme;
        _datos.NumeroEntregable = src.NumeroEntregable;
        _datos.NumeroOS = src.NumeroOS;
        _datos.NumeroSinad = src.NumeroSinad;
        _datos.Anio = src.Anio;
        _datos.FechaEmision = src.FechaEmision;
        _datos.FechaNotificacionOS = src.FechaNotificacionOS;
        _datos.NombreServicioCorto = src.NombreServicioCorto;
        _datos.DescripcionServicio = src.DescripcionServicio;
        _datos.SloganAnio = src.SloganAnio;
        _datos.SharePointUrl = src.SharePointUrl;
        _datos.Evidencias = src.Evidencias;
        NormalizarCarpetasTablaEvidencias();
        _datos.ActividadesBullets = src.ActividadesBullets;
        _datos.Repositorios = src.Repositorios;
        _datos.Sonar = src.Sonar;
        _datos.Git = src.Git;
        _datos.Azdo = src.Azdo;
        _datos.SufijoUsuarioEntregable = src.SufijoUsuarioEntregable;
        _datos.NombreUnificadoPersonal = src.NombreUnificadoPersonal;
    }

    private void AbrirCarpetaEntregable()
    {
        if (!ExploradorService.AbrirCarpeta(_datos.CarpetaEntregable))
            _error = "No se pudo abrir la carpeta (verifica la ruta).";
    }

    private void AbrirRuta(string? ruta)
    {
        if (string.IsNullOrWhiteSpace(ruta)) return;
        if (!ExploradorService.AbrirArchivo(ruta) && !ExploradorService.AbrirCarpeta(ruta))
            _error = "No se pudo abrir en el explorador.";
    }

    private static string ClaseChecklist(ChecklistEstado e) => e switch
    {
        ChecklistEstado.Ok => "minedu-check--ok",
        ChecklistEstado.Advertencia => "minedu-check--warn",
        ChecklistEstado.Error => "minedu-check--err",
        _ => "minedu-check--neutral",
    };

    private static string IconoFuente(FuenteTablaAnexo f) => f switch
    {
        FuenteTablaAnexo.Excel => "bi-table",
        FuenteTablaAnexo.PdfReuniones => "bi-people",
        FuenteTablaAnexo.PdfImplements => "bi-tools",
        FuenteTablaAnexo.PdfUnitTest => "bi-clipboard-check",
        FuenteTablaAnexo.SonarImagenes => "bi-graph-up",
        FuenteTablaAnexo.GitImagenes => "bi-git",
        FuenteTablaAnexo.SoloPdfsEvidencia => "bi-file-pdf",
        _ => "bi-paperclip",
    };

    private static string TabIcon(MineduTab tab) => tab switch
    {
        MineduTab.Inicio => "bi-house-door",
        MineduTab.Datos => "bi-journal-text",
        MineduTab.Evidencias => "bi-paperclip",
        MineduTab.Documentos => "bi-file-earmark-word",
        MineduTab.Unificado => "bi-collection",
        _ => "bi-circle",
    };

    private static string TabLabel(MineduTab tab) => tab switch
    {
        MineduTab.Inicio => "Inicio",
        MineduTab.Datos => "Datos",
        MineduTab.Evidencias => "Anexos",
        MineduTab.Documentos => "Documentos",
        MineduTab.Unificado => "Unificado",
        _ => tab.ToString(),
    };

    private int PorcentajeVerificacion =>
        _verificacion is null || _verificacion.Total == 0
            ? 0
            : (int)Math.Round(100.0 * _verificacion.TotalOk / _verificacion.Total);

    private int PorcentajeFlujo => _flujoCompleto?.Porcentaje ?? 0;

    private string ClaseEstadoTab(MineduTab tab) => EstadoTab(tab) switch
    {
        TabEstadoVisual.Ok => "minedu-tab-status minedu-tab-status--ok",
        TabEstadoVisual.Warn => "minedu-tab-status minedu-tab-status--warn",
        TabEstadoVisual.Err => "minedu-tab-status minedu-tab-status--err",
        _ => "",
    };

    private enum TabEstadoVisual { None, Ok, Warn, Err }

    private TabEstadoVisual EstadoTab(MineduTab tab) => tab switch
    {
        MineduTab.Inicio => _verificacion is null
            ? TabEstadoVisual.None
            : _verificacion.TotalOk == _verificacion.Total ? TabEstadoVisual.Ok : TabEstadoVisual.Warn,
        MineduTab.Datos => ValidacionService.ValidarFormulario(_datos).EsValido
            ? TabEstadoVisual.Ok
            : TabEstadoVisual.Warn,
        MineduTab.Evidencias => _datos.Evidencias.Count > 0 ? TabEstadoVisual.Ok : TabEstadoVisual.Warn,
        MineduTab.Documentos => _resultados.Any() ? TabEstadoVisual.Ok : TabEstadoVisual.None,
        MineduTab.Unificado => _resultadoUnificado?.Ok == true ? TabEstadoVisual.Ok : TabEstadoVisual.None,
        _ => TabEstadoVisual.None,
    };

    private async Task SeleccionarCarpetaAsync()
    {
        var ruta = ExploradorService.SeleccionarCarpeta("Carpeta del entregable", _datos.CarpetaEntregable);
        if (string.IsNullOrWhiteSpace(ruta))
            return;
        _datos.CarpetaEntregable = ruta;
        await GuardarBorradorAsync();
        LogActividad($"Carpeta seleccionada: {ruta}");
    }

    private void SeleccionarCarpetaCopiarOrigen()
    {
        var ruta = ExploradorService.SeleccionarCarpeta("Carpeta del mes anterior", _carpetaCopiarOrigen);
        if (string.IsNullOrWhiteSpace(ruta))
            return;
        _carpetaCopiarOrigen = ruta;
    }

    private async Task CrearEstructuraCarpetasAsync()
    {
        var r = CarpetaService.CrearEstructura(_datos.CarpetaEntregable);
        if (r.Ok)
        {
            await ToastAsync($"Subcarpetas listas ({r.Creadas.Count}).", "success");
            LogActividad("Estructura de carpetas creada.");
        }
        else
            _error = r.Error ?? "No se pudo crear la estructura.";
    }

    private async Task CopiarDesdeCarpetaAnteriorAsync()
    {
        if (string.IsNullOrWhiteSpace(_carpetaCopiarOrigen))
        {
            _error = "Indica la carpeta del mes anterior.";
            return;
        }

        var hayDatosCargados = !string.IsNullOrWhiteSpace(_datos.CarpetaEntregable) || _datos.Evidencias.Count > 0;
        if (hayDatosCargados)
        {
            var confirmar = await JS.InvokeAsync<bool>("confirm",
                "Esto reemplazará los datos actuales del formulario (evidencias, actividades, etc.) con los de la carpeta indicada. La carpeta del entregable actual se conserva. ¿Continuar?");
            if (!confirmar) return;
        }

        try
        {
            var cfg = await PersistenciaService.CargarDesdeCarpetaAsync(_carpetaCopiarOrigen);
            if (cfg is null)
            {
                await ToastAsync("No hay entregable.config.json en esa carpeta.", "warning");
                return;
            }
            // Se conserva la carpeta del entregable ACTUAL: "copiar config" trae ajustes del mes
            // anterior para reusarlos en el mes nuevo, no debe cambiar a qué carpeta apunta la app.
            var carpetaActual = _datos.CarpetaEntregable;
            AplicarDatos(cfg.Datos);
            _datos.CarpetaEntregable = carpetaActual;
            if (cfg.PdfUnificado?.Count > 0)
                _pdfUnificadoLista = cfg.PdfUnificado;
            await ToastAsync("Datos copiados. Ajusta número de informe y fechas.", "success");
            LogActividad($"Config copiada desde {_carpetaCopiarOrigen}");
        }
        catch (Exception ex)
        {
            _error = ex.Message;
        }
    }

    private async Task CargarVistaPreviaCsvAsync()
    {
        _cargandoVistaPrevia = true;
        _vistaPreviaCsv = null;
        try
        {
            _vistaPreviaCsv = VistaPreviaService.ObtenerVistaPrevia(_datos);
        }
        finally
        {
            _cargandoVistaPrevia = false;
        }
    }

    private void AbrirItemChecklist(ChecklistItem it)
    {
        if (string.IsNullOrWhiteSpace(it.RutaAbrir))
            return;
        if (!ExploradorService.AbrirArchivo(it.RutaAbrir) && !ExploradorService.AbrirCarpeta(it.RutaAbrir))
            _error = "No se pudo abrir la ruta indicada.";
    }

    private bool _confirmVisible;
    private string _confirmAccion = "";
    private TaskCompletionSource<bool>? _confirmTcs;

    /// <summary>
    /// Confirma con el usuario la carpeta/mes antes de generar o sobrescribir archivos —
    /// para no repetir el error de generar/sobrescribir el mes equivocado por confusión.
    /// Muestra un modal propio (no el confirm() nativo del navegador).
    /// </summary>
    private Task<bool> ConfirmarCarpetaAsync(string accion)
    {
        _confirmAccion = accion;
        _confirmTcs = new TaskCompletionSource<bool>();
        _confirmVisible = true;
        StateHasChanged();
        return _confirmTcs.Task;
    }

    private void ResolverConfirmacion(bool resultado)
    {
        _confirmVisible = false;
        _confirmTcs?.TrySetResult(resultado);
        _confirmTcs = null;
    }

    private async Task GenerarFlujoCompletoAsync()
    {
        if (!await ConfirmarCarpetaAsync("generar el entregable completo")) return;

        _error = "";
        _flujoCompleto = null;
        _flujoCompletoEnCurso = true;
        NormalizarCarpetasTablaEvidencias();
        try
        {
            var progress = new Progress<FlujoCompletoResult>(p =>
            {
                _flujoCompleto = p;
                InvokeAsync(StateHasChanged);
            });
            _flujoCompleto = await FlujoService.EjecutarAsync(_datos, progress, crearEstructura: true);
            if (_flujoCompleto.Ok)
            {
                _resultadoUnificado = EntregableUnificadoResult.Exito(
                    _flujoCompleto.RutaPdfUnificado ?? "",
                    0,
                    []);
                _pdfUnificadoLista = UnificadoService.ListarPdfDisponibles(_datos);
                await GuardarBorradorAsync();
                await ToastAsync("Entregable completo generado.", "success");
            }
            else
                _error = _flujoCompleto.Error ?? "El flujo terminó con errores.";
        }
        catch (Exception ex)
        {
            _error = ex.Message;
        }
        finally
        {
            _flujoCompletoEnCurso = false;
        }
    }

    private async Task RefrescarEntregableProductoAsync()
    {
        if (!Directory.Exists(_datos.CarpetaEntregable?.Trim()))
        {
            _error = "La carpeta no existe.";
            return;
        }
        _generando = true;
        _docActual = 2;
        try
        {
            var result = await MineduService.GenerarEntregablePdfAsync(_datos);
            var nombre = _datos.NombreArchivoEntregableProductoPdf;
            _mensajeCarpeta = MensajeGuardadoEnCarpeta(
                MineduService.GuardarPdfEnCarpetaEntregable(_datos, nombre, result),
                nombre, result.EsPdf);
            LogActividad("Entregable producto actualizado (hipervínculos y campos).");
            await ToastAsync("Entregable del producto actualizado.", "success");
        }
        catch (Exception ex)
        {
            _error = ex.Message;
        }
        finally
        {
            _generando = false;
            _docActual = 0;
        }
    }

    private async Task CrearZipEntregableAsync()
    {
        var r = EmpaquetadoService.CrearZip(_datos, _pdfUnificadoLista);
        if (r.Ok)
        {
            await ToastAsync($"ZIP creado: {Path.GetFileName(r.RutaZip)}", "success");
            LogActividad($"ZIP: {r.RutaZip}");
            if (!string.IsNullOrWhiteSpace(r.RutaManifest))
                LogActividad($"Manifest SHA256: {r.RutaManifest}");
            if (r.RutaZip is not null)
                ExploradorService.AbrirCarpeta(r.RutaZip);
        }
        else
            _error = r.Error ?? "No se pudo crear el ZIP.";
    }

    private async Task ArchivarSalidasAsync()
    {
        var r = SalidasService.ArchivarSalidas(_datos.CarpetaEntregable);
        if (!r.Ok)
        {
            _error = r.Error ?? "No se pudo archivar salidas.";
            return;
        }

        LogActividad($"Salidas archivadas: {r.Archivados.Count} archivo(s).");
        await ToastAsync($"Archivadas {r.Archivados.Count} salidas.", "success");
        if (!string.IsNullOrWhiteSpace(r.CarpetaDestino))
            ExploradorService.AbrirCarpeta(r.CarpetaDestino);
    }

    private async Task GuardarPerfilAsync()
    {
        var perfil = PerfilService.DesdeMinedu(_datos, _perfilSeleccionado);
        await PerfilService.GuardarAsync(perfil);
        _perfilesDisponibles = PerfilService.ListarNombres();
        await ToastAsync("Perfil guardado.", "success");
    }

    private async Task CargarPerfilAsync()
    {
        var perfil = await PerfilService.CargarAsync(_perfilSeleccionado);
        if (perfil is null)
        {
            await ToastAsync("Perfil no encontrado.", "warning");
            return;
        }
        PerfilService.AplicarAMinedu(perfil, _datos);
        await GuardarBorradorAsync();
        await ToastAsync("Perfil aplicado.", "success");
    }

    private void AvanzarWizard()
    {
        if (_pasoWizard < 4) _pasoWizard++;
        if (_pasoWizard == 2 && string.IsNullOrWhiteSpace(_datos.CarpetaEntregable))
            _error = "Indica la carpeta antes de continuar.";
    }

    private void RetrocederWizard() { if (_pasoWizard > 1) _pasoWizard--; }

    private bool PuedeGenerarDocumentos()
    {
        var v = ValidacionService.ValidarFormulario(_datos);
        return v.EsValido && Directory.Exists(_datos.CarpetaEntregable?.Trim() ?? "");
    }

    private void AgregarEvidencia() => _datos.Evidencias.Add(new AnexoItem());
    private void AgregarRepo() => _datos.Repositorios.Add(new GitRepo());

    private void QuitarRepo(int i)
    {
        if (i >= 0 && i < _datos.Repositorios.Count)
            _datos.Repositorios.RemoveAt(i);
    }

    private void SeleccionarWordSonarExistente()
    {
        var ruta = ExploradorService.SeleccionarArchivo(
            "Selecciona el .docx del ANEXO 6 ya elaborado",
            "Documentos Word (*.docx)|*.docx",
            _datos.Sonar.RutaWordExistente);
        if (string.IsNullOrWhiteSpace(ruta)) return;
        _datos.Sonar.RutaWordExistente = ruta;
    }

    private void SeleccionarWordGitExistente()
    {
        var ruta = ExploradorService.SeleccionarArchivo(
            "Selecciona el .docx del ANEXO 7 ya elaborado",
            "Documentos Word (*.docx)|*.docx",
            _datos.Git.RutaWordExistente);
        if (string.IsNullOrWhiteSpace(ruta)) return;
        _datos.Git.RutaWordExistente = ruta;
    }

    private async Task SubirImagenesSonar(InputFileChangeEventArgs e)
    {
        _mensajeSonar = "";
        if (string.IsNullOrWhiteSpace(_datos.CarpetaEntregable))
        {
            _mensajeSonar = "Indica primero la carpeta del entregable.";
            return;
        }
        var dir = Path.Combine(_datos.CarpetaEntregable, "Sonar");
        Directory.CreateDirectory(dir);
        var archivos = e.GetMultipleFiles(20).ToList();
        if (archivos.Count == 0) return;
        var guardados = 0;
        foreach (var file in archivos)
        {
            var destino = Path.Combine(dir, file.Name);
            await using var entrada = file.OpenReadStream(maxAllowedSize: 15 * 1024 * 1024);
            await using var salida = File.Create(destino);
            await entrada.CopyToAsync(salida);
            guardados++;
        }
        var total = SonarAnexoBuilderService.ListarImagenesCarpeta(_datos.CarpetaEntregable, "Sonar").Count;
        _mensajeSonar = $"✅ {guardados} archivo(s). Total: {total} imagen(es).";
        LogActividad(_mensajeSonar);
    }

    private async Task SubirImagenesGit(InputFileChangeEventArgs e)
    {
        _mensajeGit = "";
        if (string.IsNullOrWhiteSpace(_datos.CarpetaEntregable))
        {
            _mensajeGit = "Indica primero la carpeta del entregable.";
            return;
        }
        var dir = Path.Combine(_datos.CarpetaEntregable, "Git");
        Directory.CreateDirectory(dir);
        var archivos = e.GetMultipleFiles(20).ToList();
        if (archivos.Count == 0) return;
        var guardados = 0;
        foreach (var file in archivos)
        {
            var destino = Path.Combine(dir, file.Name);
            await using var entrada = file.OpenReadStream(maxAllowedSize: 15 * 1024 * 1024);
            await using var salida = File.Create(destino);
            await entrada.CopyToAsync(salida);
            guardados++;
        }
        var total = GitAnexoBuilderService.ListarImagenesCarpeta(_datos.CarpetaEntregable, "Git").Count;
        _mensajeGit = $"✅ {guardados} archivo(s). Total: {total} imagen(es).";
        LogActividad(_mensajeGit);
    }

    private void CargarListaPdfUnificado()
    {
        _mensajeListaUnificado = "";
        _resultadoUnificado = null;
        _pdfUnificadoLista = UnificadoService.ListarPdfDisponibles(_datos);
        _pdfDragInit = false;
        if (_pdfUnificadoLista.Count == 0)
            _mensajeListaUnificado = "No hay PDF en la carpeta (raíz).";
        else
            LogActividad($"Lista PDF: {_pdfUnificadoLista.Count} archivo(s).");
    }

    private void RestaurarOrdenPdfUnificado() => CargarListaPdfUnificado();
    private void MarcarTodosPdfUnificado() { foreach (var p in _pdfUnificadoLista) p.Incluido = true; }
    private void DesmarcarTodosPdfUnificado() { foreach (var p in _pdfUnificadoLista) p.Incluido = false; }

    private void CambiarInclusionPdf(int idx, ChangeEventArgs e)
    {
        if (idx >= 0 && idx < _pdfUnificadoLista.Count)
            _pdfUnificadoLista[idx].Incluido = (bool)(e.Value ?? false);
    }

    private void MoverPdfUnificado(int idx, int delta)
    {
        var nuevo = idx + delta;
        if (nuevo < 0 || nuevo >= _pdfUnificadoLista.Count) return;
        var item = _pdfUnificadoLista[idx];
        _pdfUnificadoLista.RemoveAt(idx);
        _pdfUnificadoLista.Insert(nuevo, item);
        RenumerarOrdenPdfUnificado();
    }

    private void MoverPdfArrastrado(int from, int to)
    {
        if (from < 0 || from >= _pdfUnificadoLista.Count || to < 0 || to >= _pdfUnificadoLista.Count)
            return;
        var item = _pdfUnificadoLista[from];
        _pdfUnificadoLista.RemoveAt(from);
        _pdfUnificadoLista.Insert(to, item);
        RenumerarOrdenPdfUnificado();
        StateHasChanged();
    }

    private void RenumerarOrdenPdfUnificado()
    {
        for (var i = 0; i < _pdfUnificadoLista.Count; i++)
            _pdfUnificadoLista[i].Orden = i;
    }

    private async Task UnificarEntregable()
    {
        _error = "";
        _resultadoUnificado = null;
        var form = ValidacionService.ValidarFormulario(_datos, requiereSinad: true);
        if (!form.EsValido)
        {
            _error = string.Join(" ", form.Errores);
            IrTab(MineduTab.Datos);
            return;
        }
        if (_pdfUnificadoLista.Count == 0)
            CargarListaPdfUnificado();
        if (!_pdfUnificadoLista.Any(p => p.Incluido))
        {
            _error = "Marca al menos un PDF en la lista.";
            return;
        }
        RenumerarOrdenPdfUnificado();
        _unificando = true;
        try
        {
            _resultadoUnificado = UnificadoService.Unificar(_datos, _pdfUnificadoLista);
            if (_resultadoUnificado.Ok)
            {
                LogActividad($"PDF unificado: {_resultadoUnificado.TotalPdf} archivos.");
                await ToastAsync("Entregable único generado.", "success");
            }
            else
                _error = _resultadoUnificado.Error ?? "Error al unificar.";
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "Error unificando");
            _error = ex.Message;
        }
        finally
        {
            _unificando = false;
        }
    }

    private async Task GenerarAnexos()
    {
        if (!await ConfirmarCarpetaAsync("generar los anexos")) return;

        _error = "";
        _resultadoAnexos = null;
        NormalizarCarpetasTablaEvidencias();
        var form = ValidacionService.ValidarFormulario(_datos);
        if (!form.EsValido)
        {
            _error = string.Join(" ", form.Errores);
            return;
        }
        if (!Directory.Exists(_datos.CarpetaEntregable.Trim()))
        {
            _error = "La carpeta del entregable no existe.";
            return;
        }
        _generandoAnexos = true;
        _anexoPasoActual = "Preparando anexos…";
        try
        {
            var progress = new Progress<string>(msg =>
            {
                _anexoPasoActual = msg;
                InvokeAsync(StateHasChanged);
            });
            _resultadoAnexos = await AnexoService.GenerarTodosAsync(_datos, progress);
            LogActividad(_resultadoAnexos.Ok ? "Anexos generados OK." : "Anexos con advertencias.");
            await ToastAsync(_resultadoAnexos.Ok ? "Anexos listos." : "Anexos con avisos.", _resultadoAnexos.Ok ? "success" : "warning");
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "Error generando anexos");
            _error = "Error al generar anexos: " + ex.Message;
        }
        finally
        {
            _generandoAnexos = false;
            _anexoPasoActual = null;
        }
    }

    private async Task Generar(int doc)
    {
        if (!PuedeGenerarDocumentos())
        {
            _error = "Completa los datos y verifica la carpeta antes de generar.";
            return;
        }
        if (!await ConfirmarCarpetaAsync(doc == 1 ? "generar la Carta de elevación" : "generar el Entregable del producto"))
            return;
        if (!PdfConversionService.ObtenerCapacidad().PuedePdf)
            await ToastAsync("Sin LibreOffice/Word: se generará .docx.", "warning");

        _error = "";
        _mensajeCarpeta = "";
        _resultados = [];
        _generando = true;
        _docActual = doc;
        try
        {
            ConversionResult result;
            string nombre;
            string nombreCarpeta;
            if (doc == 1)
            {
                _docPasoActual = "Generando Word de la Carta de elevación…";
                StateHasChanged();
                var docxBytes = await MineduService.GenerarCartaElevacionAsync(_datos);
                MineduService.GuardarDocxEnCarpetaEntregable(_datos, _datos.NombreArchivoCartaElevacionDocx, docxBytes);
                _docPasoActual = "Convirtiendo a PDF…";
                StateHasChanged();
                result = await MineduService.GenerarCartaElevacionPdfAsync(_datos);
                nombreCarpeta = _datos.NombreArchivoCartaElevacionPdf;
                nombre = result.EsPdf ? nombreCarpeta : $"1_CartaElevacion_{_datos.NumeroInforme}_{_datos.Anio}{result.Extension}";
            }
            else
            {
                _docPasoActual = "Generando Word del Entregable del producto…";
                StateHasChanged();
                var docxBytes = await MineduService.GenerarEntregableAsync(_datos);
                MineduService.GuardarDocxEnCarpetaEntregable(_datos, _datos.NombreArchivoEntregableProductoDocx, docxBytes);
                _docPasoActual = "Convirtiendo a PDF…";
                StateHasChanged();
                result = await MineduService.GenerarEntregablePdfAsync(_datos);
                nombreCarpeta = _datos.NombreArchivoEntregableProductoPdf;
                nombre = result.EsPdf ? nombreCarpeta : $"8_Entregable_{_datos.OrdinalTitle}_{_datos.Anio}{result.Extension}";
            }
            _docPasoActual = "Guardando en la carpeta del entregable…";
            StateHasChanged();
            _convirtioAPdf = result.EsPdf;
            _resultados.Add(new ResultadoDoc(nombre, result.Bytes, result.MimeType, result.EsPdf));
            _mensajeCarpeta = MensajeGuardadoEnCarpeta(
                MineduService.GuardarPdfEnCarpetaEntregable(_datos, nombreCarpeta, result),
                nombreCarpeta, result.EsPdf);
            LogActividad($"Documento {doc} generado.");
            await GuardarBorradorAsync();
            await ToastAsync("Documento generado.", "success");
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "Error generando doc {D}", doc);
            _error = "Error: " + ex.Message;
        }
        finally
        {
            _generando = false;
            _docActual = 0;
            _docPasoActual = null;
        }
    }

    private async Task GenerarAmbos()
    {
        if (!PuedeGenerarDocumentos()) { _error = "Completa datos y carpeta."; return; }
        if (!await ConfirmarCarpetaAsync("generar ambos documentos")) return;
        _error = "";
        _mensajeCarpeta = "";
        _resultados = [];
        _generando = true;
        _docActual = 3;
        try
        {
            _docPasoActual = "Generando Word de ambos documentos…";
            StateHasChanged();
            var docxResultados = await Task.WhenAll(
                MineduService.GenerarCartaElevacionAsync(_datos),
                MineduService.GenerarEntregableAsync(_datos));
            MineduService.GuardarDocxEnCarpetaEntregable(_datos, _datos.NombreArchivoCartaElevacionDocx, docxResultados[0]);
            MineduService.GuardarDocxEnCarpetaEntregable(_datos, _datos.NombreArchivoEntregableProductoDocx, docxResultados[1]);

            _docPasoActual = "Convirtiendo ambos a PDF…";
            StateHasChanged();
            var resultados = await Task.WhenAll(
                MineduService.GenerarCartaElevacionPdfAsync(_datos),
                MineduService.GenerarEntregablePdfAsync(_datos));
            var r1 = resultados[0];
            var r2 = resultados[1];
            var nombre1 = _datos.NombreArchivoCartaElevacionPdf;
            var nombre8 = _datos.NombreArchivoEntregableProductoPdf;
            _docPasoActual = "Guardando en la carpeta del entregable…";
            StateHasChanged();
            _convirtioAPdf = r1.EsPdf || r2.EsPdf;
            _resultados =
            [
                new(r1.EsPdf ? nombre1 : $"1_CartaElevacion_{_datos.NumeroInforme}_{_datos.Anio}{r1.Extension}", r1.Bytes, r1.MimeType, r1.EsPdf),
                new(r2.EsPdf ? nombre8 : $"8_Entregable_{_datos.OrdinalTitle}_{_datos.Anio}{r2.Extension}", r2.Bytes, r2.MimeType, r2.EsPdf),
            ];
            var msg1 = MensajeGuardadoEnCarpeta(MineduService.GuardarPdfEnCarpetaEntregable(_datos, nombre1, r1), nombre1, r1.EsPdf);
            var msg2 = MensajeGuardadoEnCarpeta(MineduService.GuardarPdfEnCarpetaEntregable(_datos, nombre8, r2), nombre8, r2.EsPdf);
            _mensajeCarpeta = string.Join(" ", new[] { msg1, msg2 }.Where(m => !string.IsNullOrWhiteSpace(m)));
            await GuardarBorradorAsync();
            await ToastAsync("Ambos documentos generados.", "success");
        }
        catch (Exception ex)
        {
            _error = "Error: " + ex.Message;
        }
        finally
        {
            _generando = false;
            _docActual = 0;
            _docPasoActual = null;
        }
    }

    private async Task Descargar(ResultadoDoc r)
    {
        var b64 = Convert.ToBase64String(r.Bytes);
        await JS.InvokeVoidAsync("downloadFileFromBase64", r.Nombre, r.MimeType, b64);
    }

    private static string MensajeGuardadoEnCarpeta(string? ruta, string nombreArchivo, bool esPdf)
    {
        if (ruta is not null) return $"Guardado en carpeta: {nombreArchivo}";
        if (!esPdf) return $"No se guardó {nombreArchivo} (requiere PDF / LibreOffice).";
        return "";
    }

    /// <summary>Verifica que la carpeta del entregable esté indicada y exista en disco.</summary>
    private bool ValidarCarpetaEntregable(out string mensajeError)
    {
        if (string.IsNullOrWhiteSpace(_datos.CarpetaEntregable))
        {
            mensajeError = "Indica primero la carpeta del entregable.";
            return false;
        }
        if (!Directory.Exists(_datos.CarpetaEntregable.Trim()))
        {
            mensajeError = "La carpeta del entregable no existe. Ve a la pestaña Inicio y usa \"Crear carpetas\".";
            return false;
        }
        mensajeError = "";
        return true;
    }

    /// <summary>Verifica que el rango de fechas de búsqueda de Azure DevOps sea coherente.</summary>
    private bool ValidarRangoFechasAzdo(out string mensajeError)
    {
        var desde = _datos.Azdo.FechaDesde;
        var hastaNullable = _datos.Azdo.FechaHasta;
        if (desde is null)
        {
            mensajeError = "Indica la fecha 'desde'.";
            return false;
        }
        if (hastaNullable.HasValue && hastaNullable.Value.Date < desde.Value.Date)
        {
            mensajeError = "La fecha 'hasta' no puede ser anterior a 'desde'.";
            return false;
        }
        var hasta = hastaNullable ?? desde.Value;
        if ((hasta.Date - desde.Value.Date).TotalDays > 366)
        {
            mensajeError = "El rango de fechas es muy amplio (máx. 1 año). Acótalo para no traer resultados de más.";
            return false;
        }
        mensajeError = "";
        return true;
    }

    private async Task ImprimirWorkItemAzureDevOpsAsync()
    {
        if (!ValidarCarpetaEntregable(out var errorCarpeta))
        {
            _azdoOk = false;
            _azdoMensaje = errorCarpeta;
            return;
        }
        _azdoImprimiendo = true;
        _azdoMensaje = "";
        _azdoUltimaRuta = null;
        try
        {
            var r = await AzdoService.ImprimirWorkItemComoPdfAsync(_datos, _azdoIdOUrl);
            _azdoOk = r.Ok;
            if (r.Ok)
            {
                _azdoUltimaRuta = r.RutaArchivo;
                _azdoMensaje = $"PDF guardado: {Path.GetFileName(r.RutaArchivo)}";
                LogActividad($"Azure DevOps: work item {r.WorkItemId} impreso a PDF.");
                await ToastAsync("Work item impreso a PDF.", "success");
            }
            else
            {
                _azdoMensaje = r.Error ?? "No se pudo generar el PDF.";
            }
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "Error imprimiendo work item de Azure DevOps");
            _azdoOk = false;
            _azdoMensaje = "Error: " + ex.Message;
        }
        finally
        {
            _azdoImprimiendo = false;
        }
    }

    private void MarcarTodosResultadosAzdo(bool valor)
    {
        foreach (var r in _azdoResultados) r.Seleccionado = valor;
    }

    private async Task BuscarWorkItemsAzureDevOpsAsync()
    {
        _azdoBuscando = true;
        _azdoMensajeBusqueda = "";
        _azdoResultados = [];
        _azdoMensajeLote = "";
        try
        {
            if (!ValidarRangoFechasAzdo(out var errorFechas))
            {
                _azdoBusquedaOk = false;
                _azdoMensajeBusqueda = errorFechas;
                return;
            }
            var items = await AzdoService.BuscarWorkItemsAsync(_datos.Azdo.AssignedTo, _datos.Azdo.FechaDesde!.Value, _datos.Azdo.FechaHasta);
            _azdoResultados = items.Select(i => new AzdoResultadoItem(i)).ToList();
            _azdoBusquedaOk = true;
            _azdoMensajeBusqueda = items.Count == 0
                ? "Sin resultados para esos filtros."
                : $"{items.Count} work item(s) encontrado(s).";
            LogActividad($"Azure DevOps: búsqueda con {items.Count} resultado(s).");
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "Error buscando work items de Azure DevOps");
            _azdoBusquedaOk = false;
            _azdoMensajeBusqueda = "Error: " + ex.Message;
        }
        finally
        {
            _azdoBuscando = false;
        }
    }

    private const int UmbralConfirmacionLote = 20;

    private async Task ImprimirSeleccionadosAzureDevOpsAsync()
    {
        if (!ValidarCarpetaEntregable(out var errorCarpeta))
        {
            _azdoMensajeLote = errorCarpeta;
            return;
        }
        var seleccionados = _azdoResultados.Where(r => r.Seleccionado).ToList();
        if (seleccionados.Count == 0) return;

        if (seleccionados.Count > UmbralConfirmacionLote)
        {
            var confirmar = await JS.InvokeAsync<bool>("confirm",
                $"Vas a generar {seleccionados.Count} PDF(s). Esto puede tardar varios minutos. ¿Continuar?");
            if (!confirmar) return;
        }

        _azdoImprimiendoLote = true;
        _azdoTotalLote = seleccionados.Count;
        _azdoProgresoLote = 0;
        _azdoMensajeLote = "";
        var exitos = 0;
        var fallos = new List<string>();
        try
        {
            foreach (var item in seleccionados)
            {
                _azdoProgresoLote++;
                StateHasChanged();
                var r = await AzdoService.ImprimirWorkItemComoPdfAsync(_datos, item.Item.Id.ToString());
                if (r.Ok) exitos++;
                else fallos.Add($"{item.Item.Id}: {r.Error}");
            }
            _azdoMensajeLote = $"{exitos}/{seleccionados.Count} PDF(s) generado(s)." +
                (fallos.Count > 0 ? "\nErrores:\n" + string.Join("\n", fallos) : "");
            LogActividad($"Azure DevOps: lote impreso ({exitos}/{seleccionados.Count}).");
            await ToastAsync(fallos.Count == 0 ? "Lote impreso." : "Lote impreso con errores.", fallos.Count == 0 ? "success" : "warning");
        }
        finally
        {
            _azdoImprimiendoLote = false;
        }
    }

    private async Task GenerarActividadesCsvAsync()
    {
        if (!ValidarCarpetaEntregable(out var errorCarpeta))
        {
            _azdoCsvOk = false;
            _azdoMensajeCsv = errorCarpeta;
            return;
        }
        if (!ValidarRangoFechasAzdo(out var errorFechas))
        {
            _azdoCsvOk = false;
            _azdoMensajeCsv = errorFechas;
            return;
        }
        _azdoGenerandoCsv = true;
        _azdoMensajeCsv = "";
        try
        {
            var nombreArchivo = string.IsNullOrWhiteSpace(_azdoNombreArchivoCsv) ? null : _azdoNombreArchivoCsv.Trim();
            var ruta = await AzdoService.GenerarActividadesCsvAsync(_datos, _datos.Azdo.AssignedTo, _datos.Azdo.FechaDesde!.Value,
                _datos.Azdo.FechaHasta, _azdoCategoriaCsv, nombreArchivo);
            _azdoCsvOk = true;
            _azdoMensajeCsv = $"CSV generado: {ruta}";
            LogActividad($"Azure DevOps: CSV generado ({_azdoCategoriaCsv}).");
            await ToastAsync("CSV generado.", "success");
        }
        catch (Exception ex)
        {
            Logger.LogError(ex, "Error generando CSV de Azure DevOps");
            _azdoCsvOk = false;
            _azdoMensajeCsv = "Error: " + ex.Message;
        }
        finally
        {
            _azdoGenerandoCsv = false;
        }
    }

    private record ResultadoDoc(string Nombre, byte[] Bytes, string MimeType, bool EsPdf);
}
