namespace InformesMensuales.Models;

/// <summary>Origen de los datos de la tabla del anexo.</summary>
public enum FuenteTablaAnexo
{
    /// <summary>CSV o Excel en carpeta <c>ExcelCSV</c> (<see cref="AnexoItem.ArchivoTabla"/>).</summary>
    Excel = 0,

    /// <summary>PDFs de reunión en carpeta Meet (tabla de 5 columnas).</summary>
    PdfReuniones = 1,

    /// <summary>PDFs en carpeta Implements (tabla: ID, Fecha cierre, Descripción).</summary>
    PdfImplements = 2,

    /// <summary>Imágenes SonarQube: Word completo desde plantilla + capturas en carpeta.</summary>
    SonarImagenes = 3,

    /// <summary>Imágenes GIT: plantilla ANEXO 7 + capturas en carpeta Git.</summary>
    GitImagenes = 4,

    /// <summary>PDFs en carpeta Unit Test (tabla: ID, Fecha, Descripción).</summary>
    PdfUnitTest = 5,

    /// <summary>Solo título Word + PDFs de evidencia (p. ej. carpeta Bugs).</summary>
    SoloPdfsEvidencia = 6,
}
