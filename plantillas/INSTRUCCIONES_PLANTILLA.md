# Instrucciones para crear tu plantilla Word

## ¿Dónde guardar la plantilla?
Guarda tu archivo como: `plantillas/informe_mensual.docx`

---

## Marcadores de texto disponibles

Escribe estos textos en cualquier parte del documento Word:

| Marcador             | Reemplazado por                         |
|----------------------|------------------------------------------|
| `{{EMPRESA}}`        | Nombre de la empresa                    |
| `{{MES}}`            | Mes del informe (ej: Mayo)              |
| `{{AÑO}}`            | Año del informe (ej: 2026)              |
| `{{ANO}}`            | Alias sin tilde para {{AÑO}}            |
| `{{RESPONSABLE}}`    | Nombre del responsable                  |
| `{{FECHA}}`          | Fecha de generación (dd/mm/yyyy)        |
| `{{TOTAL_VENTAS}}`   | Total ventas en soles (ej: 15,000.00)  |
| `{{TOTAL_GASTOS}}`   | Total gastos en soles                   |
| `{{UTILIDAD}}`       | Utilidad = Ventas - Gastos              |
| `{{RESUMEN_PDF}}`    | Texto extraído de los PDFs subidos      |
| `{{OBSERVACIONES}}`  | Observaciones ingresadas en el formulario|

---

## Imágenes del PDF

Pon el marcador en un párrafo propio (sin más texto):

```
{{IMAGEN_1}}   ← Primera imagen encontrada en los PDFs
{{IMAGEN_2}}   ← Segunda imagen
{{IMAGEN_3}}   ← Tercera imagen
```

El párrafo completo se reemplazará con la imagen.

---

## Tablas de Ventas

Crea una tabla en Word con esta estructura:

| **Descripción**  | **Categoría**  | **Monto**  | **Fecha**      |
|------------------|----------------|------------|----------------|
| `{{#VENTAS}}`    | `{{CATEGORIA}}`| `{{MONTO}}`| `{{FECHA_VENTA}}`|

- La fila que tiene `{{#VENTAS}}` en la primera celda es la fila PLANTILLA.
- Se clonará una vez por cada fila de la hoja "Ventas" del Excel.
- Los demás marcadores se reemplazan en cada fila clonada.

---

## Tablas de Gastos

| **Descripción**  | **Proveedor**    | **Monto**  | **Comprobante**   |
|------------------|------------------|------------|-------------------|
| `{{#GASTOS}}`    | `{{PROVEEDOR}}`  | `{{MONTO}}`| `{{COMPROBANTE}}` |

- Igual que ventas pero con `{{#GASTOS}}` como marcador de fila.

---

## Estructura del Excel

### Hoja "Ventas" (columnas reconocidas automáticamente):
- `Descripcion` / `Producto` / `Concepto` / `Item`
- `Categoria` / `Tipo` / `Rubro`
- `Monto` / `Importe` / `Total` / `Precio` / `Venta`
- `Fecha` / `Date`

### Hoja "Gastos":
- `Descripcion` / `Concepto` / `Item` / `Detalle`
- `Proveedor` / `Empresa` / `Emisor`
- `Monto` / `Importe` / `Total` / `Gasto`
- `Comprobante` / `Numero` / `Factura`

Los nombres de columna se detectan automáticamente (sin importar mayúsculas/minúsculas).

---

## Conversión a PDF

El sistema intenta convertir usando:
1. **LibreOffice** (recomendado, gratuito) → Instalar desde https://www.libreoffice.org/
2. **Microsoft Word** (si está instalado en el servidor)
3. Si ninguno está disponible → descarga el `.docx` relleno

### Instalar LibreOffice en Windows:
```
winget install TheDocumentFoundation.LibreOffice
```
Luego reinicia la aplicación.
