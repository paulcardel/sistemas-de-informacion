## E2 | Editor y objetos (25 min)
Programador > Visual Basic (Alt+F11 en Windows). Observe módulo grabado; Insertar > Módulo. Pegue E2. Sub es un procedimiento; ThisWorkbook identifica el libro con el código, Worksheet una hoja, Range una dirección y Cells(fila,columna) una celda. Set asigna una referencia a objeto. Ejecute ProbarObjetos con otra hoja activa.

**Comprobación:** Debe mostrar 200 y dejar REGISTRO!B11 vacía. ¿Qué celda representa Cells(11,2)?

### Bloque E2
```vb
Option Explicit

Public Sub ProbarObjetos()
    Dim hoja As Worksheet
    Set hoja = ThisWorkbook.Worksheets("REGISTRO")
    hoja.Range("B11").Value = 100
    hoja.Cells(11, 2).Value = 200
    MsgBox hoja.Range("B11").Value
    hoja.Range("B11").ClearContents
End Sub
```
