namespace InformesMensuales.Services;

/// <summary>Abre carpetas/archivos en el Explorador de Windows (servidor Blazor).</summary>
public class ExploradorWindowsService
{
    /// <summary>Diálogo nativo de carpeta (en el equipo donde corre la app).</summary>
    public string? SeleccionarCarpeta(string? descripcion = null, string? rutaInicial = null)
    {
        if (!OperatingSystem.IsWindows())
            return null;

        try
        {
            var desc = (descripcion ?? "Seleccionar carpeta del entregable")
                .Replace("'", "''", StringComparison.Ordinal);
            var init = string.IsNullOrWhiteSpace(rutaInicial) || !Directory.Exists(rutaInicial)
                ? ""
                : $"$fb.SelectedPath = '{rutaInicial.Trim().Replace("'", "''", StringComparison.Ordinal)}';";

            var ps = $@"
Add-Type -AssemblyName System.Windows.Forms
[System.Windows.Forms.Application]::EnableVisualStyles()
$fb = New-Object System.Windows.Forms.FolderBrowserDialog
$fb.Description = '{desc}'
$fb.ShowNewFolderButton = $true
{init}
if ($fb.ShowDialog() -eq 'OK') {{ $fb.SelectedPath }}
";

            var psi = new System.Diagnostics.ProcessStartInfo
            {
                FileName               = "powershell.exe",
                Arguments              = $"-NoProfile -STA -Command \"{ps.Replace("\"", "\\\"")}\"",
                RedirectStandardOutput = true,
                RedirectStandardError  = true,
                UseShellExecute        = false,
                CreateNoWindow         = true,
            };

            using var proc = System.Diagnostics.Process.Start(psi);
            if (proc is null)
                return null;

            var output = proc.StandardOutput.ReadToEnd().Trim();
            proc.WaitForExit(120_000);
            return string.IsNullOrWhiteSpace(output) ? null : output;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>Diálogo nativo de archivo (en el equipo donde corre la app).</summary>
    public string? SeleccionarArchivo(string? descripcion = null, string? filtro = null, string? rutaInicial = null)
    {
        if (!OperatingSystem.IsWindows())
            return null;

        try
        {
            var filtroDialogo = string.IsNullOrWhiteSpace(filtro)
                ? "Todos los archivos (*.*)|*.*"
                : filtro.Replace("'", "''", StringComparison.Ordinal);
            var initDir = !string.IsNullOrWhiteSpace(rutaInicial) && Directory.Exists(Path.GetDirectoryName(rutaInicial) ?? rutaInicial)
                ? $"$fd.InitialDirectory = '{(Path.GetDirectoryName(rutaInicial) ?? rutaInicial)!.Replace("'", "''", StringComparison.Ordinal)}';"
                : "";

            var ps = $@"
Add-Type -AssemblyName System.Windows.Forms
[System.Windows.Forms.Application]::EnableVisualStyles()
$fd = New-Object System.Windows.Forms.OpenFileDialog
$fd.Filter = '{filtroDialogo}'
$fd.Title = '{(descripcion ?? "Seleccionar archivo").Replace("'", "''", StringComparison.Ordinal)}'
{initDir}
if ($fd.ShowDialog() -eq 'OK') {{ $fd.FileName }}
";

            var psi = new System.Diagnostics.ProcessStartInfo
            {
                FileName               = "powershell.exe",
                Arguments              = $"-NoProfile -STA -Command \"{ps.Replace("\"", "\\\"")}\"",
                RedirectStandardOutput = true,
                RedirectStandardError  = true,
                UseShellExecute        = false,
                CreateNoWindow         = true,
            };

            using var proc = System.Diagnostics.Process.Start(psi);
            if (proc is null)
                return null;

            var output = proc.StandardOutput.ReadToEnd().Trim();
            proc.WaitForExit(120_000);
            return string.IsNullOrWhiteSpace(output) ? null : output;
        }
        catch
        {
            return null;
        }
    }

    public bool AbrirCarpeta(string? ruta)
    {
        if (!OperatingSystem.IsWindows() || string.IsNullOrWhiteSpace(ruta))
            return false;

        var carpeta = ruta.Trim();
        if (File.Exists(carpeta))
            carpeta = Path.GetDirectoryName(carpeta) ?? carpeta;

        if (!Directory.Exists(carpeta))
            return false;

        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
        {
            FileName        = "explorer.exe",
            Arguments       = $"\"{carpeta}\"",
            UseShellExecute = true,
        });
        return true;
    }

    public bool AbrirArchivo(string? ruta)
    {
        if (!OperatingSystem.IsWindows() || string.IsNullOrWhiteSpace(ruta) || !File.Exists(ruta.Trim()))
            return false;

        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
        {
            FileName        = ruta.Trim(),
            UseShellExecute = true,
        });
        return true;
    }
}
