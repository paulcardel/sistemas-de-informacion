# Objetos de Excel
ThisWorkbook es el libro que contiene el código, no necesariamente el libro activo. Worksheets("REGISTRO") selecciona la hoja por nombre. Set asigna una referencia a un objeto. Range("B11") y Cells(11,2) señalan la misma celda de esa hoja. Value devuelve el valor y puede devolver Date/Currency según el formato; Value2 no usa esos subtipos. ClearContents borra contenido, no formato. Califique Range/Cells con la hoja para evitar cambios en otra hoja activa.
Ejemplo independiente: `ThisWorkbook.Worksheets("REGISTRO").Cells(11, 2).Value = 200`. No ejecutar en datos reales.
