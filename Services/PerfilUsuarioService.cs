using System.Text.Json;
using InformesMensuales.Models;

namespace InformesMensuales.Services;

public class PerfilUsuarioService
{
    private static readonly JsonSerializerOptions JsonOpts = new() { WriteIndented = true };

    private readonly string _carpetaPerfiles;

    public PerfilUsuarioService(IWebHostEnvironment env)
    {
        _carpetaPerfiles = Path.Combine(env.ContentRootPath, "perfiles");
        Directory.CreateDirectory(_carpetaPerfiles);
    }

    public string RutaPerfil(string nombre) =>
        Path.Combine(_carpetaPerfiles, Sanitizar(nombre) + ".json");

    public List<string> ListarNombres()
    {
        if (!Directory.Exists(_carpetaPerfiles))
            return [];
        return Directory.GetFiles(_carpetaPerfiles, "*.json")
            .Select(f => Path.GetFileNameWithoutExtension(f))
            .OrderBy(n => n, StringComparer.OrdinalIgnoreCase)
            .ToList();
    }

    public async Task<PerfilUsuario?> CargarAsync(string nombre)
    {
        var ruta = RutaPerfil(nombre);
        if (!File.Exists(ruta))
            return null;
        var json = await File.ReadAllTextAsync(ruta);
        return JsonSerializer.Deserialize<PerfilUsuario>(json, JsonOpts);
    }

    public async Task GuardarAsync(PerfilUsuario perfil)
    {
        var ruta = RutaPerfil(perfil.Nombre);
        var json = JsonSerializer.Serialize(perfil, JsonOpts);
        await File.WriteAllTextAsync(ruta, json);
    }

    public void AplicarAMinedu(PerfilUsuario perfil, MineduDatos datos)
    {
        if (!string.IsNullOrWhiteSpace(perfil.NumeroOS))
            datos.NumeroOS = perfil.NumeroOS;
        if (!string.IsNullOrWhiteSpace(perfil.SufijoUsuarioEntregable))
            datos.SufijoUsuarioEntregable = perfil.SufijoUsuarioEntregable;
        if (!string.IsNullOrWhiteSpace(perfil.NombreUnificadoPersonal))
            datos.NombreUnificadoPersonal = perfil.NombreUnificadoPersonal;
        if (!string.IsNullOrWhiteSpace(perfil.NombreServicioCorto))
            datos.NombreServicioCorto = perfil.NombreServicioCorto;
        if (perfil.Repositorios.Count > 0)
            datos.Repositorios = perfil.Repositorios;
    }

    public PerfilUsuario DesdeMinedu(MineduDatos datos, string nombre) => new()
    {
        Nombre                   = nombre,
        NumeroOS                 = datos.NumeroOS,
        SufijoUsuarioEntregable  = datos.SufijoUsuarioEntregable,
        NombreUnificadoPersonal  = datos.NombreUnificadoPersonal,
        NombreServicioCorto      = datos.NombreServicioCorto,
        Repositorios             = datos.Repositorios.Select(r => new GitRepo { Nombre = r.Nombre, Url = r.Url }).ToList(),
    };

    private static string Sanitizar(string nombre) =>
        string.Join("_", nombre.Split(Path.GetInvalidFileNameChars(), StringSplitOptions.RemoveEmptyEntries)).Trim();
}
