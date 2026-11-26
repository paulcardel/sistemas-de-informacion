## E6 | Recorrer y acumular (40 min)
En libro principal con seis filas y código E5, agregue E6. For recorre filas de 5 a última; For Each verifica si hay fórmulas. ErrorCampos reutiliza la misma regla. Los acumuladores locales empiezan en cero cada llamada; se escriben al terminar, nunca dentro del bucle. Ejecute ActualizarReporte dos veces sobre base. Si hay datos inválidos, B10 señala error y conserva valores anteriores. Si solo hay encabezados, For no entra.

**Comprobación:** BASE: 2400,1250,1150,6; B10 ACTUALIZADO en ambas ejecuciones. ¿Por qué no se duplican totales?

### Bloque E6
```vb
Public Sub ActualizarReporte()
    Dim datos As Worksheet, reporte As Worksheet
    Dim fila As Long, cantidad As Long, c As Range
    Dim ingresos As Currency, egresos As Currency, monto As Currency
    Dim tipo As String, mensaje As String
    Set datos = ThisWorkbook.Worksheets("MOVIMIENTOS")
    Set reporte = ThisWorkbook.Worksheets("REPORTE")
    reporte.Range("B10").Value = "PENDIENTE"
    reporte.Range("B9").ClearContents
    For fila = 5 To UltimaFila(datos)
        For Each c In datos.Range(datos.Cells(fila, 1), datos.Cells(fila, 5))
            If c.HasFormula Then
                reporte.Range("B10").Value = "ERROR FILA " & fila
                MsgBox "Formula en historial.": Exit Sub
            End If
        Next c
        mensaje = ErrorCampos(datos.Cells(fila, 1).Value, _
            datos.Cells(fila, 2).Value2, datos.Cells(fila, 3).Value2, _
            datos.Cells(fila, 4).Value2, datos.Cells(fila, 5).Value2)
        If mensaje <> "" Then
            reporte.Range("B10").Value = "ERROR FILA " & fila
            MsgBox mensaje & " Fila " & fila: Exit Sub
        End If
        tipo = UCase$(Trim$(CStr(datos.Cells(fila, 2).Value2)))
        monto = CCur(datos.Cells(fila, 5).Value2)
        If tipo = "INGRESO" Then
            ingresos = ingresos + monto
        Else
            egresos = egresos + monto
        End If
        cantidad = cantidad + 1
    Next fila
    reporte.Range("B5").Value2 = ingresos
    reporte.Range("B6").Value2 = egresos
    reporte.Range("B7").Value2 = ingresos - egresos
    reporte.Range("B8").Value2 = cantidad
    reporte.Range("B10").Value = "ACTUALIZADO"
End Sub
```
