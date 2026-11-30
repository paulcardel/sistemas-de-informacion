#!/usr/bin/env python3
"""Auditoría mínima de un informe VLIR y de su paquete de anexos.

No valida que las actividades hayan ocurrido ni aprueba el documento. No usa red.
Requiere PyMuPDF (fitz) o pypdf para inspeccionar PDFs.
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

PRODUCTOS = (
    'Informes de seguimiento de desarrollo y registros de despliegue del hardware y modelos de IA.',
    'Borradores de artefactos científicos.',
    'Reportes de validación y verificación del hardware.',
    'Bitácoras de gestión de stakeholders.',
)


def pdf_info(path: Path) -> tuple[int, str]:
    try:
        import fitz
        doc = fitz.open(str(path))
        pages = len(doc)
        text = '\n'.join(p.get_text() for p in doc)
        doc.close()
        return pages, text
    except ImportError:
        try:
            from pypdf import PdfReader
        except ImportError as exc:
            raise RuntimeError('Instala pymupdf o pypdf para contar páginas PDF') from exc
        pdf = PdfReader(str(path))
        return len(pdf.pages), '\n'.join((p.extract_text() or '') for p in pdf.pages)


def word_text(path: Path) -> str:
    with zipfile.ZipFile(path) as z:
        xml = z.read('word/document.xml')
    root = ET.fromstring(xml)
    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
    return '\n'.join(''.join(el.text or '' for el in p.findall('.//w:t', ns))
                     for p in root.findall('.//w:p', ns))


def main() -> int:
    p = argparse.ArgumentParser(description='Validaciones estructurales de informes mensuales VLIR')
    p.add_argument('--informe', type=Path, required=True, help='DOCX o PDF del informe')
    p.add_argument('--anexos', type=Path, nargs='+', required=True, help='PDF(s) de anexos; total <= 5')
    p.add_argument('--registro', type=Path, help='CSV opcional de trazabilidad')
    p.add_argument('--inicio', required=True, help='AAAA-MM-DD')
    p.add_argument('--fin', required=True, help='AAAA-MM-DD')
    p.add_argument('--contrato', required=True, help='Código contractual')
    p.add_argument('--max-paginas', type=int, default=5)
    args = p.parse_args()

    errors, warnings = [], []
    try:
        first, last = dt.date.fromisoformat(args.inicio), dt.date.fromisoformat(args.fin)
        if first > last:
            errors.append('El inicio del período está después del fin')
    except ValueError:
        errors.append('Período inválido; usa fechas AAAA-MM-DD')
        first = last = None
    if args.max_paginas < 1:
        errors.append('El máximo de páginas debe ser positivo')

    text = ''
    if not args.informe.is_file():
        errors.append(f'No existe el informe: {args.informe}')
    else:
        try:
            text = word_text(args.informe) if args.informe.suffix.lower() == '.docx' else pdf_info(args.informe)[1]
        except Exception as exc:
            errors.append(f'No se pudo leer el informe: {exc}')
    normalized = re.sub(r'\s+', ' ', text).casefold()
    if args.contrato.casefold() not in normalized:
        errors.append(f'No se encontró el identificador del contrato {args.contrato!r}')
    missing = [n for n, prod in enumerate(PRODUCTOS, 1)
               if re.sub(r'\s+', ' ', prod).casefold() not in normalized]
    if missing:
        errors.append(f'No se localizaron las denominaciones literales de productos: {missing}')
    if first and last:
        if not (first.month == last.month and first.year == last.year):
            warnings.append('Período reportado no corresponde a un solo mes; verificar alcance')
        if str(first.year) not in text:
            warnings.append('No se ve el año del período en el informe')
    if re.search(r'\b(borrador de revisión|instrucciones para el llenado|borre esta nota|nota de IA)\b', normalized):
        warnings.append('Posibles notas de plantilla/editoriales en el informe')

    sum_pages, pages = 0, {}
    for fn in args.anexos:
        if not fn.is_file():
            errors.append(f'No existe anexo PDF: {fn}')
            continue
        if fn.suffix.lower() != '.pdf':
            errors.append(f'Anexo no es PDF: {fn.name}')
            continue
        try:
            n, _ = pdf_info(fn)
            pages[fn.name] = n
            sum_pages += n
        except Exception as exc:
            errors.append(f'No se pudo inspeccionar {fn.name}: {exc}')
    if sum_pages > args.max_paginas:
        errors.append(f'Los anexos suman {sum_pages} páginas; máximo permitido {args.max_paginas}')
    if sum_pages == 0:
        errors.append('No hay páginas de anexos inspeccionables')

    rows_checked = 0
    if args.registro:
        if not args.registro.is_file():
            errors.append(f'Registro inexistente: {args.registro}')
        else:
            with args.registro.open(encoding='utf-8-sig', newline='') as fh:
                reader = csv.DictReader(fh)
                needed = {'fecha', 'producto', 'actividad', 'fuente', 'estado', 'archivo_en_drive'}
                absent = needed - set(reader.fieldnames or [])
                if absent:
                    errors.append(f'Faltan columnas del registro: {sorted(absent)}')
                else:
                    for i, row in enumerate(reader, 2):
                        if not any((v or '').strip() for v in row.values()):
                            continue
                        rows_checked += 1
                        f = (row.get('fecha') or '').strip()
                        if f:
                            try:
                                when = dt.date.fromisoformat(f)
                                if first and last and not first <= when <= last:
                                    warnings.append(f'Fila {i}: actividad fuera de período ({f})')
                            except ValueError:
                                warnings.append(f'Fila {i}: fecha no ISO ({f})')
                        prod = (row.get('producto') or '').strip()
                        if prod not in {'1', '2', '3', '4'}:
                            warnings.append(f'Fila {i}: producto inválido {prod!r}')
                        if not (row.get('fuente') or '').strip():
                            warnings.append(f'Fila {i}: falta fuente')
                        if not (row.get('estado') or '').strip():
                            warnings.append(f'Fila {i}: falta estado de verificación')
    result = {
        'ok_estructura': not errors,
        'contrato': args.contrato,
        'periodo': [args.inicio, args.fin],
        'paginas_anexos': pages,
        'total_paginas_anexos': sum_pages,
        'max_paginas_anexos': args.max_paginas,
        'registros_revisados': rows_checked,
        'errores': errors,
        'advertencias': warnings,
        'nota': 'Esta prueba no confirma verdad de actividades, vigencia de enlaces, firmas ni aprobación.'
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 1 if errors else 0


if __name__ == '__main__':
    sys.exit(main())
