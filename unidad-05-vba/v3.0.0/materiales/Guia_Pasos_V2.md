# Taller práctico guiado V2 — Control de caja

Versión 2.0 | Sistemas de Información | Administración de Empresas Dual
Caso ficticio: registrar cobros/pagos y obtener un resumen acumulado de caja (no utilidad contable ni conciliación). Excel de escritorio Windows o Mac. No se requiere IA de pago. Trabaje en copia local autorizada, con macros habilitadas solo para archivos confiables según política institucional; nunca desactive protecciones globales. Sin datos reales, API, ActiveX ni UserForm.
**Contrato:** REGISTRO B5 fecha (fecha real de Excel, 2000–2099, sin hora), B6 tipo INGRESO/EGRESO, B7 categoría, B8 concepto, B9 monto numérico >0, hasta 1 000 000 USD y dos decimales; no fórmulas. Este límite y el intervalo de fechas son reglas didácticas. MOVIMIENTOS A4:E4 encabezados Fecha, Tipo, Categoría, Concepto, Monto USD; desde fila 5; datos contiguos. REPORTE B5 ingresos, B6 egresos, B7 saldo, B8 cantidad, B9 estado (reto), B10 vigencia. INICIO, PRUEBAS y BITACORA completan el libro. Base 6 filas, I=2400 E=1250 S=1150. El reporte solo se actualiza al ejecutar ActualizarReporte. PENDIENTE/ERROR significa no usar los indicadores anteriores. No editar historial salvo en copias de prueba. Las celdas B7:B8 del formulario se formatean como texto; no ingresar fórmulas. Si hay fórmulas en el historial, se rechazan. Solo se garantiza el flujo con libro íntegro, hojas sin protección y datos del taller.
**Regla de ensamblaje:** conserve FormatoReporteGrabado en su módulo original. Cree un único módulo estándar ControlCaja (renombre en Propiedades si desea). Copie cada bloque VBA debajo de End Sub/End Function anterior, nunca dentro. Option Explicit una sola vez en la primera línea del módulo. No pegue delimitadores ``` ni encabezados. E4 contiene dos funciones auxiliares guiadas: se estudian como rutinas reutilizables; no se exige memorizar su sintaxis. Compile después de terminar cada etapa; E5a y E5b deben estar ambos antes de compilar. E7 sustituye una línea, no crea otro ActualizarReporte.

## Ruta (360 minutos)
Clase 1 E0–E4 = 120; clase 2 E5–E8 = 120; casa E9–E11 = 120.

## E0 | Preparar el entorno (15 min)
Guardar como Sistema_Caja_Apellido.xlsm. Windows: Archivo > Opciones > Personalizar cinta > Programador. Mac: Excel > Configuración/Preferencias > Cinta y barra de herramientas. Si la institución bloquea macros, consulte al docente; no cambie políticas. Compruebe que el archivo se abre localmente en Excel de escritorio.

**Comprobación:** Muestre extensión .xlsm y pestaña Programador. ¿Por qué XLSX no conserva código VBA?

## E1 | Grabar y reproducir (20 min)
En REPORTE seleccione A4:B4. Programador > Grabar macro; nombre FormatoReporteGrabado; guardar en Este libro. Aplique negrita y un relleno distinto. Detenga. Cambie manualmente el formato, vuelva a seleccionar A4:B4 y ejecute desde Programador > Macros > FormatoReporteGrabado > Ejecutar. Conserve el código original; no lo reescriba.

**Comprobación:** Muestre código grabado y formato antes/después. ¿Qué acciones grabó Excel?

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

## E8 | Integrar y guardar (30 min)
Ejecute macros desde Programador > Macros; opcionalmente cree dos botones de formulario: REGISTRO RegistrarMovimiento y REPORTE ActualizarReporte. No se puntúan botones. Guarde y cierre/reabra. Conserve una copia base programada de 6 filas. En el principal ejecute BASE,T01–T06 EN ORDEN; llene PRUEBAS. Guarde copia del estado T06 para pruebas de casa.

**Comprobación:** 8 filas, 2650,1350,1300; B10 ACTUALIZADO. T02–T04 conservan entrada y 7 filas.

## E9 | Pruebas autónomas (60 min)
Parta del libro principal T06. Ejecute T07–T12 uno a uno reemplazando B5:B9; escriba observaciones. T13,T14,T15 se ejecutan en tres copias independientes del estado T06. En T14 borre solo contenido del historial (A5:E12 si hay 8 registros; hasta la última fila real si hay más), conserve encabezados y formato. T15 cambie tipo B5 a OTRO en copia. Después de T12, borre solo B5:B9 de REGISTRO en el principal (no borre el historial). No cambie los movimientos del principal.

**Comprobación:** T13 saldo 1299,99; T14 todos cero; T15 ERROR FILA 5 y cifras previas sin validar.

## E10 | Reto individual (40 min)
En el principal agregue una estructura If / ElseIf / Else al final de ActualizarReporte, justo ANTES de marcar B10 ACTUALIZADO. Escriba B9: SUPERAVIT si ingresos>egresos, DEFICIT si ingresos<egresos, EQUILIBRIO en otro caso. No se proporciona el código de este reto. Guarde el principal con el nuevo código. Cree tres copias independientes de ese libro; en cada copia borre SOLO A11:E12 de MOVIMIENTOS para restaurar las seis filas iniciales y ejecute ActualizarReporte. Luego realice R1, R2 y R3, cada uno en su copia. Anote también el estado B9 observado en la evidencia de cada prueba. Actualice el principal T06 para dejar estado SUPERAVIT.

**Comprobación:** R1 1150; R2 -850; R3 0. Explique por qué Currency ayuda al comparar saldos.

## E11 | Entregar (20 min)
Entregue un único .xlsm, principal con 8 filas, B10 ACTUALIZADO, y BITACORA y PRUEBAS completas. Inserte en BITACORA dos capturas como mínimo: grabación/reproducción (o evidencias antes/después) y depuración F8; indique celda o nombre de macro para el resto. No entregue el chat completo ni copias de ensayo.

**Comprobación:** Explique una línea elegida por el docente y muestre una prueba en vivo si se solicita.

## Matriz de pruebas
Teclee las fechas en REGISTRO con el formato reconocido por su Excel (no copie una fecha almacenada como texto). Escriba los números con el separador decimal local. Use PRUEBAS del Excel: columnas A:N contienen los casos y expectativas; O:T son resultados observados, V es evidencia (incluya B9 en R1–R3); U compara números, vigencia y entrada. Escriba los resultados sin símbolos de moneda. Desplace horizontalmente si es necesario; COINCIDE solo compara lo declarado, no demuestra ejecución. I=ingresos E=egresos S=saldo.

- BASE: Actualizar; — | — | (vacío) | (vacío) | —. Esperado: 6 filas, I=2400, E=1250, S=1150, ACTUALIZADO, entrada No aplica. Antes de registrar; seis filas.
- T01: Registrar y actualizar; 10/11/2026 | INGRESO | Ventas | Venta prueba | 250. Esperado: 7 filas, I=2650, E=1250, S=1400, ACTUALIZADO, entrada Vacía. Antes de actualizar: PENDIENTE; luego actualizar.
- T02: Registrar; 10/11/2026 | EGRESO | Insumos | Cero | 0. Esperado: 7 filas, I=2650, E=1250, S=1400, ACTUALIZADO, entrada Conservada. Rechaza; no cambia historial ni reporte.
- T03: Registrar; 10/11/2026 | OTRO | Ventas | Tipo inválido | 100. Esperado: 7 filas, I=2650, E=1250, S=1400, ACTUALIZADO, entrada Conservada. Rechaza.
- T04: Registrar; 10/11/2026 | EGRESO | (vacío) | Sin categoría | 100. Esperado: 7 filas, I=2650, E=1250, S=1400, ACTUALIZADO, entrada Conservada. Deje B7 vacía.
- T05: Registrar y actualizar; 11/11/2026 | EGRESO | Insumos | Compra prueba | 100. Esperado: 8 filas, I=2650, E=1350, S=1300, ACTUALIZADO, entrada Vacía. Antes de actualizar: PENDIENTE.
- T06: Actualizar dos veces; — | — | (vacío) | (vacío) | —. Esperado: 8 filas, I=2650, E=1350, S=1300, ACTUALIZADO, entrada No aplica. Mismos resultados.
- T07: Registrar; 11/11/2026 | EGRESO | Insumos | Texto | ABC. Esperado: 8 filas, I=2650, E=1350, S=1300, ACTUALIZADO, entrada Conservada. Rechaza.
- T08: Registrar; 11/11/2026 | EGRESO | Insumos | Negativo | -1. Esperado: 8 filas, I=2650, E=1350, S=1300, ACTUALIZADO, entrada Conservada. Rechaza.
- T09: Registrar; ABC | EGRESO | Insumos | Fecha inválida | 100. Esperado: 8 filas, I=2650, E=1350, S=1300, ACTUALIZADO, entrada Conservada. Rechaza.
- T10: Registrar; 11/11/2026 | EGRESO | Insumos | (vacío) | 100. Esperado: 8 filas, I=2650, E=1350, S=1300, ACTUALIZADO, entrada Conservada. Deje B8 vacía.
- T11: Registrar; 11/11/2026 | EGRESO | Insumos | Tres decimales | 1.234. Esperado: 8 filas, I=2650, E=1350, S=1300, ACTUALIZADO, entrada Conservada. Rechaza; revise barra de fórmulas.
- T12: Registrar; 11/11/2026 | EGRESO | Insumos | Fórmula | Escriba =1+1. Esperado: 8 filas, I=2650, E=1350, S=1300, ACTUALIZADO, entrada Conservada. Rechaza fórmula B9.
- T13: Registrar y actualizar; 11/11/2026 | EGRESO | Insumos | Centavos | 0.01. Esperado: 9 filas, I=2650, E=1350.01, S=1299.99, ACTUALIZADO, entrada Vacía. Saldo 1299,99; solo en copia de T06.
- T14: Actualizar copia vacía; — | — | (vacío) | (vacío) | —. Esperado: 0 filas, I=0, E=0, S=0, ACTUALIZADO, entrada No aplica. En copia T06 borrar contenido A5:E12; si hay más filas, hasta última fila real.
- T15: Actualizar copia dañada; — | — | (vacío) | (vacío) | —. Esperado: 8 filas, I=2650, E=1350, S=1300, ERROR FILA 5, entrada No aplica. En copia T06 cambie B5 de MOVIMIENTOS a OTRO. Conserva indicadores anteriores, no válidos para decidir.
- R1: Actualizar copia base; — | — | (vacío) | (vacío) | —. Esperado: 6 filas, I=2400, E=1250, S=1150, ACTUALIZADO, entrada No aplica. Estado SUPERAVIT.
- R2: Registrar y actualizar copia base; 12/11/2026 | EGRESO | Prueba | Déficit | 2000. Esperado: 7 filas, I=2400, E=3250, S=-850, ACTUALIZADO, entrada Vacía. Estado DEFICIT.
- R3: Registrar y actualizar copia base; 12/11/2026 | EGRESO | Prueba | Equilibrio | 1150. Esperado: 7 filas, I=2400, E=2400, S=0, ACTUALIZADO, entrada Vacía. Estado EQUILIBRIO.

## Referencias
Sílabo Sistemas de Información, 500/501–504. Walkenbach, Excel 2016 Bible (2016), capítulos 39–40 (ver índice). Microsoft Learn Range: https://learn.microsoft.com/office/vba/api/excel.range(object) y Value2: https://learn.microsoft.com/en-us/office/vba/api/excel.range.value2. Caso y datos ficticios de diseño docente.
