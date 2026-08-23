using InformesMensuales.Components;
using InformesMensuales.Services;

var builder = WebApplication.CreateBuilder(args);

// User Secrets solo se cargan solos en Development; la app también se lanza como exe
// (entorno Production) y el PAT de Azure DevOps debe estar disponible igual.
builder.Configuration.AddUserSecrets<InformesMensuales.Components.App>(optional: true);

// ── Servicios de generación de informes ──────────────────────────────
builder.Services.AddScoped<ExcelReaderService>();
builder.Services.AddScoped<PdfReaderService>();
builder.Services.AddScoped<WordTemplateService>();
builder.Services.AddScoped<PdfConversionService>();
builder.Services.AddScoped<InformeGeneratorService>();
builder.Services.AddScoped<MineduDocumentService>();
builder.Services.AddScoped<TablaArchivoReaderService>();
builder.Services.AddScoped<MeetReunionPdfExtractor>();
builder.Services.AddScoped<ImplementPdfExtractor>();
builder.Services.AddScoped<UnitTestPdfExtractor>();
builder.Services.AddScoped<PdfMergeService>();
builder.Services.AddScoped<SonarAnexoBuilderService>();
builder.Services.AddScoped<GitAnexoBuilderService>();
builder.Services.AddScoped<EntregableUnificadoService>();
builder.Services.AddScoped<EntregableValidacionService>();
builder.Services.AddScoped<MineduPersistenciaService>();
builder.Services.AddScoped<ExploradorWindowsService>();
builder.Services.AddScoped<GeneracionLogService>();
builder.Services.AddScoped<CarpetaEntregableService>();
builder.Services.AddScoped<EntregableFlujoService>();
builder.Services.AddScoped<PerfilUsuarioService>();
builder.Services.AddScoped<EmpaquetadoEntregableService>();
builder.Services.AddScoped<VistaPreviaCsvService>();
builder.Services.AddScoped<SalidasMantenimientoService>();
builder.Services.AddScoped<AnexoGeneratorService>();
builder.Services.AddScoped<AzureDevOpsService>();
builder.Services.AddHttpClient("AzureDevOps")
    .ConfigurePrimaryHttpMessageHandler(() => new HttpClientHandler
    {
        // El servidor on-prem de Minedu usa un certificado emitido por su propia CA interna (OTIC),
        // no confiable por el almacén de Windows de esta máquina.
        ServerCertificateCustomValidationCallback = HttpClientHandler.DangerousAcceptAnyServerCertificateValidator,
    });

builder.Services.Configure<Microsoft.AspNetCore.Http.Features.FormOptions>(o =>
{
    o.MultipartBodyLengthLimit = 100 * 1024 * 1024;
});

// ── Blazor ────────────────────────────────────────────────────────────
// Crear plantilla de demo al arrancar si no existe
var carpetaPlantillas = Path.Combine(builder.Environment.ContentRootPath, "plantillas");
InformesMensuales.Services.PlantillaDemoService.CrearSiNoExiste(carpetaPlantillas);

builder.Services.AddRazorComponents()
    .AddInteractiveServerComponents();

var app = builder.Build();

// Configure the HTTP request pipeline.
if (!app.Environment.IsDevelopment())
{
    app.UseExceptionHandler("/Error", createScopeForErrors: true);
}
app.UseStatusCodePagesWithReExecute("/not-found", createScopeForStatusCodePages: true);
app.UseAntiforgery();

app.MapStaticAssets();
app.MapRazorComponents<App>()
    .AddInteractiveServerRenderMode();

app.Run();
