# Seleccionar un máximo de cinco páginas de anexos

## Principio

El límite aplica a **todo** el paquete de anexos adjunto al informe mensual. Los originales completos pueden permanecer en Drive, Gmail u Overleaf; las cinco páginas muestran solo lo esencial para sustentar el avance informado. La fuente íntegra debe poder consultarse por enlace o nombre exacto en el repositorio de evidencias.

## Método de selección

1. Agrupar actividades no duplicadas por producto contractual y determinar la **afirmación principal** verificable de cada una.
2. Buscar la evidencia primaria más cercana a la acción del profesional: correo que él envió, acta con asistencia, comentario suyo en documento, registro de prueba propio. Preferirla a copias sucesivas o descripciones de terceros.
3. Ponderar: relevancia para el producto, prueba de autoría/participación, fecha dentro de período, legibilidad y cobertura no redundante. Una evidencia sirve para varias afirmaciones solo si su contenido realmente las respalda.
4. Componer un PDF con secciones tituladas `Anexo N — [tema]`. El número es secuencial y debe coincidir con las referencias del informe. Si se reutiliza la secuencia histórica de cinco anexos, comprueba que todos aparezcan en el PDF aunque una sección se represente en un espacio pequeño.
5. Si un correo es la prueba central, preferir una **impresión auténtica de Gmail**. Si ocupa mucho, incluir una **referencia a la impresión íntegra** y un extracto fiel expresamente rotulado (no una recreación de Gmail, no una supuesta impresión original).
6. Usar tablas cronológicas compactas para seguimiento/bitácora: `Fecha | Interlocutor o línea | Acción propia | Resultado/estado | Fuente`. Evitar bloques largos de explicación y notas editoriales. Puedes incluir una captura pertinente, legible y datada.
7. Comprobar que ninguna página tiene texto cortado, fuentes diminutas ilegibles o enlaces quebrados. Si se supera el límite, quitar evidencia redundante o dejar solo su enlace externo **sin perder trazabilidad**. Nunca acortar con puntos suspensivos una cita como si fuera el mensaje completo.

## Distribución **orientativa**, no obligación

- Página 1: Seguimiento de desarrollo y reuniones técnicas (producto 1).
- Página 2: Extracto/documento del avance en desarrollo, enlace a bitácora o versiones (producto 1).
- Página 3: Borradores de artefactos científicos (producto 2), resumen de estado con enlace al documento completo.
- Página 4: Tabla de coordinación con stakeholders (producto 4).
- Página 5: Evidencia primaria complementaria (uno o dos correos/capturas clave que quepan legibles).

No reservar página para un producto sin actividad. Reducir o cambiar la distribución según las evidencias reales de cada mes.

## Entrega y prueba

- Archivo recomendado: `Anexos_VLIR_AAAA_MM_max5p.pdf`.
- Adjuntar el PDF principal separado del de anexos. No confundir 3 páginas de informe + 5 de anexos con un supuesto límite de cinco páginas de expediente total.
- Ejecutar: `python scripts/qa_expediente.py --informe informe.docx --anexos anexos.pdf --inicio AAAA-MM-DD --fin AAAA-MM-DD --contrato ID --max-paginas 5`.
- Inspeccionar las imágenes renderizadas antes de compartir.
- Mantener en Drive una tabla/índice con nombres exactos, enlaces y, cuando procede, referencias a correos originales. Excluir del PDF los datos personales innecesarios.
