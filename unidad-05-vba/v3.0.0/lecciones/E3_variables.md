## E3 | Variables y depuración (20 min)
En REGISTRO B9 escriba 250. Agregue E3 al módulo. Currency representa valores monetarios con cuatro decimales fijos; Long es para filas, String para texto, Date para fecha, Variant puede recibir distintos tipos. Value2 lee el número sin conversión por formato de moneda. Ejecute LeerMonto con 250 y 75 (solo números válidos). Para depurar sitúe cursor dentro de Sub y use F8/Depuración > Paso a paso; observe monto en ventana Locales. Borre B9 al terminar.

**Comprobación:** Muestre 250 y 75; describa diferencia entre variable y celda.

### Bloque E3
```vb
Public Sub LeerMonto()
    Dim monto As Currency
    monto = CCur(ThisWorkbook.Worksheets("REGISTRO").Range("B9").Value2)
    MsgBox monto
End Sub
```
