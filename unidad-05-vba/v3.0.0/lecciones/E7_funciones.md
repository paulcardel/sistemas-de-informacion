## E7 | Función personalizada (20 min)
Agregue E7 debajo del último End Sub. En ActualizarReporte busque exactamente la línea reporte.Range("B7").Value2 = ingresos - egresos y reemplácela por las dos líneas de E7-reemplazo. Compile. Ejecute. En una celda libre escriba =SaldoCaja(100;150) (coma si su Excel la exige); resultado -50; borre la prueba. Formula en VBA usa coma, y Calculate recalcula B7 incluso si el cálculo general es manual.

**Comprobación:** B7 conserva fórmula SaldoCaja y base 1150. ¿Qué distingue Sub de Function?

### Bloque E7
```vb
Public Function SaldoCaja(ByVal ingresos As Currency, _
    ByVal egresos As Currency) As Currency
    SaldoCaja = ingresos - egresos
End Function
```

### E7-reemplazo
```vb
    reporte.Range("B7").Formula = "=SaldoCaja(B5,B6)"
    reporte.Range("B7").Calculate
```
