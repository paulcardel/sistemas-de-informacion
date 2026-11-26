## E5 | Registrar y limpiar (30 min)
Agregue E5a y E5b. Primero lea declaraciones y llamadas, luego identifique el If que impide escribir. El procedimiento valida antes de copiar, normaliza tipo, convierte monto, usa Cells para escribir y Range para limpiar. La fila siguiente se calcula automáticamente; las columnas de texto se formatean como texto. Compile ambos bloques juntos. Guarde el principal con seis filas. Desde Archivo > Guardar una copia (o Guardar como), cree Ensayo_E5.xlsm. En esa copia pruebe primero T02 con monto 0 (debe mantener 6 filas y campos), después T01 válido (7 filas; formulario vacío; B10 PENDIENTE). No ejecute ActualizarReporte todavía. No registre estas pruebas preliminares como T01–T02 oficiales. Cierre la copia y vuelva a abrir el principal con seis filas y código E5.

**Comprobación:** Explique por qué Exit Sub está antes de las escrituras y qué pasa si se ejecuta LimpiarEntrada antes.

### Bloque E5a
```vb
Public Sub RegistrarMovimiento()
    Dim entrada As Worksheet, datos As Worksheet
    Dim reporte As Worksheet, c As Range
    Dim mensaje As String, fila As Long
    Dim fecha As Date, tipo As String, monto As Currency
    Set entrada = ThisWorkbook.Worksheets("REGISTRO")
    Set datos = ThisWorkbook.Worksheets("MOVIMIENTOS")
    Set reporte = ThisWorkbook.Worksheets("REPORTE")
    For Each c In entrada.Range("B5:B9")
        If c.HasFormula Then
            MsgBox "Solo valores, no formulas.": Exit Sub
        End If
    Next c
    mensaje = ErrorCampos(entrada.Range("B5").Value, _
        entrada.Range("B6").Value2, entrada.Range("B7").Value2, _
        entrada.Range("B8").Value2, entrada.Range("B9").Value2)
    If mensaje <> "" Then
        MsgBox mensaje: Exit Sub
    End If
    fecha = CDate(entrada.Range("B5").Value)
    tipo = UCase$(Trim$(CStr(entrada.Range("B6").Value2)))
    monto = CCur(entrada.Range("B9").Value2)
    fila = UltimaFila(datos) + 1
    If fila > datos.Rows.Count Then
        MsgBox "No hay espacio.": Exit Sub
    End If
    datos.Cells(fila, 1).NumberFormat = "dd/mm/yyyy"
    datos.Range(datos.Cells(fila, 2), datos.Cells(fila, 4)).NumberFormat = "@"
    datos.Cells(fila, 5).NumberFormat = "#,##0.00"
    datos.Cells(fila, 1).Value = fecha
    datos.Cells(fila, 2).Value2 = tipo
    datos.Cells(fila, 3).Value2 = Trim$(CStr(entrada.Range("B7").Value2))
    datos.Cells(fila, 4).Value2 = Trim$(CStr(entrada.Range("B8").Value2))
    datos.Cells(fila, 5).Value2 = monto
    reporte.Range("B10").Value = "PENDIENTE"
    reporte.Range("B9").ClearContents
    LimpiarEntrada entrada
    MsgBox "Registrado. Actualice el reporte."
End Sub
```

### Bloque E5b
```vb
Private Sub LimpiarEntrada(ByVal hoja As Worksheet)
    hoja.Range("B5:B9").ClearContents
End Sub
```
