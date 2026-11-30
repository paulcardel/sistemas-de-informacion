# Skill: informes VLIR-UOS Warmi Kallpa

Skill reutilizable que prepara informes mensuales de un contrato de servicios profesionales con fuentes documentales verificables: contrato, formulario institucional, Google Drive, Gmail, reuniones, Overleaf y evidencias presenciales declaradas.

## Contenido

- `skills/informes-vlir/SKILL.md`: procedimiento principal.
- `skills/informes-vlir/references/`: estructura de referencia de octubre, política de máximo 5 páginas de anexos, registro y deduplicación.
- `skills/informes-vlir/assets/`: plantillas vacías sin datos personales.
- `skills/informes-vlir/scripts/qa_expediente.py`: verificador local de páginas/fechas/denominaciones.

La skill **no** contiene correos privados, contratos, enlaces a documentos privados, datos de estudiantes ni contraseñas. La cuenta del usuario debe tener acceso por separado a los conectores Drive/Gmail pertinentes.

## Instalación en ChatGPT

Si tu plan/espacio de trabajo tiene habilitadas Skills: abre **Skills → Add → Upload from your computer** (en español, **Habilidades → Añadir → Subir desde tu computadora**, según la interfaz), e importa el ZIP `informes-vlir-skill.zip`. La instalación requiere una acción tuya y puede depender de los permisos del administrador y de la disponibilidad de Skills para tu plan. Tener el código en GitHub **no lo instala automáticamente** en ChatGPT. Consulta la guía oficial: https://help.openai.com/es-419/articles/20001066-skills-in-chatgpt .

## Uso

Escribe: «Prepara el informe VLIR de noviembre: verifica contrato, fuentes Drive y Gmail; registro por los 4 productos; anexos máximo 5 páginas; deja borrador para revisión». La skill debe consultar las fuentes reales del nuevo mes, no copiar actividades de octubre.

## Publicación

Repositorio GitHub = instrucciones y herramientas; archivos confidenciales = Drive del contrato. Puede alojarse en rama dedicada o repositorio específico. Para volver a instalar una versión modificada, actualiza el ZIP desde la versión controlada en GitHub y vuelve a cargar la skill cuando corresponda.
