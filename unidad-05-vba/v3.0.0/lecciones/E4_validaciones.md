## E4 | Validación y búsqueda de fila (40 min)
Lea las reglas del contrato. E4a es una función de apoyo con parámetros y retorno de texto: vacío significa válido. Separa validaciones y conversiones; VBA evalúa ambos lados de And/Or, por eso no convierta antes de validar. Fecha usa Value y monto Value2. E4b calcula la última fila ocupada en las cinco columnas, con For y acumulador máximo; evita sobrescribir una fila con fecha ausente. Agregue ambos bloques, compile (Depuración > Compilar VBAProject), guarde. Estas funciones privadas no aparecen en la lista Macros.

**Comprobación:** Explique qué retorna ErrorCampos si el tipo es OTRO; qué retorna UltimaFila con solo encabezados. Historial todavía 6 filas.

### Bloque E4a
```vb
Private Function ErrorCampos(ByVal fecha As Variant, _
    ByVal tipo As Variant, ByVal categoria As Variant, _
    ByVal concepto As Variant, ByVal monto As Variant) As String
    If IsError(fecha) Or IsError(tipo) Or IsError(categoria) _
        Or IsError(concepto) Or IsError(monto) Then
        ErrorCampos = "Celda con error.": Exit Function
    End If
    If VarType(fecha) <> vbDate Then
        ErrorCampos = "Ingrese una fecha de Excel.": Exit Function
    End If
    If fecha < DateSerial(2000, 1, 1) Or fecha >= DateSerial(2100, 1, 1) Then
        ErrorCampos = "Fecha fuera de 2000-2099.": Exit Function
    End If
    If CDbl(fecha) <> Fix(CDbl(fecha)) Then
        ErrorCampos = "Ingrese fecha sin hora.": Exit Function
    End If
    tipo = UCase$(Trim$(CStr(tipo)))
    If tipo <> "INGRESO" And tipo <> "EGRESO" Then
        ErrorCampos = "Tipo no valido.": Exit Function
    End If
    If Trim$(CStr(categoria)) = "" Or Trim$(CStr(concepto)) = "" Then
        ErrorCampos = "Complete categoria y concepto.": Exit Function
    End If
    If VarType(monto) <> vbDouble Then
        ErrorCampos = "Ingrese un numero en Excel.": Exit Function
    End If
    If monto <= 0 Or monto > 1000000 Then
        ErrorCampos = "Monto fuera de rango.": Exit Function
    End If
    If Abs(monto * 100 - Round(monto * 100, 0)) > 0.000001 Then
        ErrorCampos = "Maximo dos decimales.": Exit Function
    End If
End Function
```

### Bloque E4b
```vb
Private Function UltimaFila(ByVal hoja As Worksheet) As Long
    Dim col As Long, fila As Long
    UltimaFila = 4
    For col = 1 To 5
        If IsEmpty(hoja.Cells(hoja.Rows.Count, col).Value2) Then
            fila = hoja.Cells(hoja.Rows.Count, col).End(xlUp).Row
        Else
            fila = hoja.Rows.Count
        End If
        If fila > UltimaFila Then UltimaFila = fila
    Next col
End Function
```
