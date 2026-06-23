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
    private bool _pdfDragInit;
    private bool _flujoCompletoEnCurso;
    private FlujoCompletoResult? _flujoCompleto;
    private int _pasoWizard = 1;
    private string _carpetaCopiarOrigen = "";
    private VistaPreviaCsvResult? _vistaPreviaCsv;
    private bool _cargandoVistaPrevia;
    private string _perfilSeleccionado = "Predeterminado";
    private List<string> _perfilesDisponibles = [];

    protected override async Task OnAfterRenderAsync(bool firstRender)
    {
        if (firstRender)
        {
            _dotNetRef = DotNetObjectReference.Create(this);
            await CargarBorradorYNavegadorAsync();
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

    public void Dispose() => _dotNetRef?.Dispose();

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
        await VerificarCarpetaAsync();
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
        try
        {
            var cfg = await PersistenciaService.CargarDesdeCarpetaAsync(_carpetaCopiarOrigen);
            if (cfg is null)
            {
                await ToastAsync("No hay entregable.config.json en esa carpeta.", "warning");
                return;
            }
            AplicarDatos(cfg.Datos);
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

    private async Task GenerarFlujoCompletoAsync()
    {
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
        try
        {
            _resultadoAnexos = await AnexoService.GenerarTodosAsync(_datos);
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
        }
    }

    private async Task Generar(int doc)
    {
        if (!PuedeGenerarDocumentos())
        {
            _error = "Completa los datos y verifica la carpeta antes de generar.";
            return;
        }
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
                result = await MineduService.GenerarCartaElevacionPdfAsync(_datos);
                nombreCarpeta = _datos.NombreArchivoCartaElevacionPdf;
                nombre = result.EsPdf ? nombreCarpeta : $"1_CartaElevacion_{_datos.NumeroInforme}_{_datos.Anio}{result.Extension}";
            }
            else
            {
                result = await MineduService.GenerarEntregablePdfAsync(_datos);
                nombreCarpeta = _datos.NombreArchivoEntregableProductoPdf;
                nombre = result.EsPdf ? nombreCarpeta : $"8_Entregable_{_datos.OrdinalTitle}_{_datos.Anio}{result.Extension}";
            }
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
        }
    }

    private async Task GenerarAmbos()
    {
        if (!PuedeGenerarDocumentos()) { _error = "Completa datos y carpeta."; return; }
        _error = "";
        _mensajeCarpeta = "";
        _resultados = [];
        _generando = true;
        _docActual = 3;
        try
        {
            var resultados = await Task.WhenAll(
                MineduService.GenerarCartaElevacionPdfAsync(_datos),
                MineduService.GenerarEntregablePdfAsync(_datos));
            var r1 = resultados[0];
            var r2 = resultados[1];
            var nombre1 = _datos.NombreArchivoCartaElevacionPdf;
            var nombre8 = _datos.NombreArchivoEntregableProductoPdf;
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

    private record ResultadoDoc(string Nombre, byte[] Bytes, string MimeType, bool EsPdf);
}
