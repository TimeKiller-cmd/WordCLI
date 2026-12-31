"""Atomic offline table row operations for DOCX documents."""

from __future__ import annotations

import csv
import json
import sys
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table
from lxml.etree import _Element

from .ir import ProtectedContentError, WordCLIError
from .patch_ooxml import _atomic_save, _get_table


_PROTECTED_TAGS = {
    qn(tag) for tag in (
        'w:fldChar', 'w:instrText', 'w:fldSimple', 'm:oMath', 'm:oMathPara',
        'w:hyperlink', 'w:ins', 'w:del',
    )
}


def _check_row_protection(row: _Element, table_id: str, row_index: int) -> None:
    if any(element.tag in _PROTECTED_TAGS for element in row.iter()):
        raise ProtectedContentError(f'Protected content in {table_id}, row {row_index}.')


def _write_cell(cell: _Element, value: object) -> None:
    text = '' if value is None else str(value)
    paragraph = cell.find(qn('w:p'))
    first_run = next(cell.iter(qn('w:r')), None)
    run_properties = first_run.find(qn('w:rPr')) if first_run is not None else None
    for child in list(cell):
        if child.tag != qn('w:tcPr') and child is not paragraph:
            cell.remove(child)
    if paragraph is None:
        paragraph = OxmlElement('w:p')
        cell.append(paragraph)
    for child in list(paragraph):
        if child.tag != qn('w:pPr'):
            paragraph.remove(child)
    run = paragraph.add_r()
    if run_properties is not None:
        run.append(deepcopy(run_properties))
    run.text = text


def _insert_row(
    table: Table,
    values: list[str],
    index: int | None = None,
    *,
    template_row: _Element | None = None,
) -> list[str]:
    row_count = len(table.rows)
    if not row_count and template_row is None:
        raise WordCLIError('Cannot clone a row from an empty table.')
    if index is not None and not 1 <= index <= row_count + 1:
        raise WordCLIError(f'Insertion index must be between 1 and {row_count + 1}.')

    row = deepcopy(template_row if template_row is not None else table.rows[-1]._tr)
    cells = row.findall(qn('w:tc'))
    if len(values) > len(cells):
        raise WordCLIError(f'Expected at most {len(cells)} values, got {len(values)}.')
    padded_values = values + [''] * (len(cells) - len(values))

    properties = row.find(qn('w:trPr'))
    if properties is not None:
        for header in properties.findall(qn('w:tblHeader')):
            properties.remove(header)
    if template_row is None and row_count == 1:
        for shading in list(row.iter(qn('w:shd'))):
            shading.getparent().remove(shading)
    for cell, value in zip(cells, padded_values):
        _write_cell(cell, value)

    if index is None or index == row_count + 1:
        table._tbl.append(row)
    else:
        table.rows[index - 1]._tr.addprevious(row)
    return padded_values


def table_add_row(
    docx_path: str | Path, table_id: str, values: list[str], *, index: int | None = None,
) -> dict[str, object]:
    path = Path(docx_path)
    doc = Document(str(path))
    table = _get_table(doc, table_id)
    padded_values = _insert_row(table, values, index)
    _atomic_save(doc, path)
    return {
        'ok': True, 'mode': 'ooxml', 'table_id': table_id,
        'rows': len(table.rows), 'added_values': padded_values,
    }


def table_del_row(docx_path: str | Path, table_id: str, row_index: int) -> dict[str, object]:
    path = Path(docx_path)
    doc = Document(str(path))
    table = _get_table(doc, table_id)
    row_count = len(table.rows)
    if not 1 <= row_index <= row_count:
        raise WordCLIError(f'Row index out of range for {table_id}: {row_index}.')
    if row_count <= 1:
        raise WordCLIError(f'Cannot delete the only row in {table_id}.')

    row = table.rows[row_index - 1]._tr
    _check_row_protection(row, table_id, row_index)
    row.getparent().remove(row)
    _atomic_save(doc, path)
    return {
        'ok': True, 'mode': 'ooxml', 'table_id': table_id,
        'deleted_row': row_index, 'rows': len(table.rows),
    }


def parse_row_values(
    values: str | None = None, values_file: str | Path | None = None,
) -> list[str]:
    if (values is None) == (values_file is None):
        raise WordCLIError('Specify exactly one of values or values_file.')

    try:
        if values_file is not None:
            source = (
                sys.stdin.read() if str(values_file) == '-'
                else Path(values_file).read_text(encoding='utf-8-sig')
            )
        else:
            assert values is not None
            if not values.lstrip().startswith('['):
                return values.split(',')
            source = values
        parsed = json.loads(source)
    except (OSError, ValueError, RecursionError) as exc:
        raise WordCLIError(f'Cannot load row values: {exc}') from exc

    if not isinstance(parsed, list):
        raise WordCLIError('Row values must be a JSON array.')
    return ['' if value is None else str(value) for value in parsed]


def table_import_csv(
    docx_path: str | Path,
    table_id: str,
    csv_path: str | Path,
    *,
    replace_body: bool = False,
    skip_header: bool = False,
    header_mode: str = 'auto',
) -> dict[str, object]:
    effective_mode = 'skip' if skip_header else header_mode
    if effective_mode not in ('auto', 'match', 'skip', 'keep'):
        raise WordCLIError(f'Invalid CSV header mode: {effective_mode!r}.')

    with Path(csv_path).open(encoding='utf-8-sig', newline='') as stream:
        rows = [row for row in csv.reader(stream) if any(row)]

    path = Path(docx_path)
    doc = Document(str(path))
    table = _get_table(doc, table_id)
    header_matches = False
    if effective_mode in ('auto', 'match') and rows and len(table.rows):
        header_cells = [cell.text.strip() for cell in table.rows[0].cells]
        csv_first = [value.strip() for value in rows[0]]
        header_matches = csv_first == header_cells
    if effective_mode == 'match' and not header_matches:
        raise WordCLIError(f'CSV header does not match the first row of {table_id}.')

    skipped_header = bool(rows) and (effective_mode == 'skip' or header_matches)
    if skipped_header:
        rows = rows[1:]
    template_row = None
    if replace_body:
        body = [row._tr for row in table.rows[1:]]
        for row_index, row in enumerate(body, start=2):
            _check_row_protection(row, table_id, row_index)
        if body:
            template_row = deepcopy(body[-1])
        for row in body:
            row.getparent().remove(row)
    for values in rows:
        _insert_row(table, values, template_row=template_row)

    _atomic_save(doc, path)
    return {
        'ok': True, 'mode': 'ooxml', 'table_id': table_id, 'imported_rows': len(rows),
        'total_rows': len(table.rows), 'replace_body': replace_body,
        'header_mode': effective_mode, 'skipped_header': skipped_header,
    }
