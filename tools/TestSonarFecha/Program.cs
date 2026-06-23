using System.IO.Compression;
using InformesMensuales.Models;
using InformesMensuales.Services;
using Microsoft.Extensions.Logging.Abstractions;

var root = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", ".."));
var env = new FakeEnv(root);
var svc = new SonarAnexoBuilderService(env, NullLogger<SonarAnexoBuilderService>.Instance);

var datos = new MineduDatos { Sonar = { FechaEmision = new DateTime(2026, 5, 25) } };
var res = svc.Generar(6, "EVIDENCIA SONAR", datos, []);
if (!res.Ok) { Console.WriteLine("FAIL: " + res.Error); return 1; }

var outPath = Path.Combine(root, "_test_anexo6_out.docx");
await File.WriteAllBytesAsync(outPath, res.Bytes);

using var z = ZipFile.OpenRead(outPath);
var xml = new StreamReader(z.GetEntry("word/document.xml")!.Open()).ReadToEnd();
var ok = xml.Contains("25 de mayo de 2026", StringComparison.Ordinal);
var bad = xml.Contains("21 de abril de 2026", StringComparison.Ordinal);
Console.WriteLine($"mayo={ok} abril={bad}");
return ok && !bad ? 0 : 2;

file sealed class FakeEnv(string root) : Microsoft.AspNetCore.Hosting.IWebHostEnvironment
{
    public string ApplicationName { get; set; } = "test";
    public Microsoft.Extensions.FileProviders.IFileProvider ContentRootFileProvider { get; set; } = null!;
    public string ContentRootPath { get; set; } = root;
    public string EnvironmentName { get; set; } = "Development";
    public Microsoft.Extensions.FileProviders.IFileProvider WebRootFileProvider { get; set; } = null!;
    public string WebRootPath { get; set; } = root;
}
