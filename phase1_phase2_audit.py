#!/usr/bin/env python3
import csv
import hashlib
import json
import os
import re
import zipfile
from collections import Counter, defaultdict
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, List, Tuple
import xml.etree.ElementTree as ET

import openpyxl
from oletools.olevba import VBA_Parser

ROOT = Path('/Users/marcrodriguez/Desktop/IP_DUST')
WORD_FILE = ROOT / 'IEC 62208_9.9.2_Degree of protection IP Water test 5.dotm'
EXCEL_FILE = ROOT / 'Degree of Protection IP SOLID Test (IP CODE)_v05 (1).xlsm'
OUT_DIR = ROOT / 'phase_outputs'

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordml',
}


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b''):
            h.update(chunk)
    return h.hexdigest()


def qn(prefix: str, tag: str) -> str:
    return f"{{{NS[prefix]}}}{tag}"


def extract_cell_text(tc: ET.Element) -> str:
    pieces = []
    for t in tc.findall('.//w:t', NS):
        if t.text:
            pieces.append(t.text)
    return ''.join(pieces).strip()


def content_control_type(sdt_pr: ET.Element) -> str:
    if sdt_pr is None:
        return 'unknown'
    if sdt_pr.find('w:dropDownList', NS) is not None:
        return 'dropdown'
    if sdt_pr.find('w:comboBox', NS) is not None:
        return 'combobox'
    if sdt_pr.find('w:date', NS) is not None:
        return 'date'
    if sdt_pr.find('w14:checkbox', NS) is not None:
        return 'checkbox'
    if sdt_pr.find('w:text', NS) is not None:
        return 'text'
    return 'unknown'


def extract_content_controls_from_scope(scope_el: ET.Element, scope_ref: str) -> List[Dict]:
    result = []
    for sdt in scope_el.findall('.//w:sdt', NS):
        sdt_pr = sdt.find('w:sdtPr', NS)
        if sdt_pr is None:
            sdt_pr = sdt.find('.//w:sdtPr', NS)
        tag_el = sdt_pr.find('w:tag', NS) if sdt_pr is not None else None
        alias_el = sdt_pr.find('w:alias', NS) if sdt_pr is not None else None
        placeholder_el = sdt_pr.find('w:placeholder/w:docPart', NS) if sdt_pr is not None else None
        items = []
        if sdt_pr is not None:
            item_parent = sdt_pr.find('w:dropDownList', NS) or sdt_pr.find('w:comboBox', NS)
            if item_parent is not None:
                for li in item_parent.findall('w:listItem', NS):
                    items.append({
                        'displayText': li.get(qn('w', 'displayText'), ''),
                        'value': li.get(qn('w', 'value'), ''),
                    })

        content = ''
        sdt_content = sdt.find('w:sdtContent', NS)
        if sdt_content is None:
            sdt_content = sdt.find('.//w:sdtContent', NS)
        if sdt_content is not None:
            text_nodes = [t.text for t in sdt_content.findall('.//w:t', NS) if t.text]
            content = ''.join(text_nodes).strip()

        result.append({
            'scope': scope_ref,
            'type': content_control_type(sdt_pr),
            'tag': tag_el.get(qn('w', 'val')) if tag_el is not None else '',
            'alias': alias_el.get(qn('w', 'val')) if alias_el is not None else '',
            'placeholder': placeholder_el.get(qn('w', 'val')) if placeholder_el is not None else '',
            'options': items,
            'current_content': content,
        })
    return result


def table_title_hint(table_rows: List[Dict]) -> str:
    for row in table_rows[:3]:
        joined = ' | '.join([c['text'] for c in row['cells'] if c['text']]).strip()
        if joined:
            return joined[:200]
    return ''


def parse_word() -> Dict:
    data: Dict = {}
    with zipfile.ZipFile(WORD_FILE, 'r') as z:
        names = z.namelist()
        data['zip_parts'] = [{
            'name': n,
            'size': z.getinfo(n).file_size,
        } for n in names]

        document_xml = z.read('word/document.xml')
        doc_root = ET.fromstring(document_xml)
        body = doc_root.find('w:body', NS)

        settings_root = ET.fromstring(z.read('word/settings.xml'))
        dp = settings_root.find('w:documentProtection', NS)
        protection = {
            'present': dp is not None,
            'edit': dp.get(qn('w', 'edit')) if dp is not None else None,
            'enforcement': dp.get(qn('w', 'enforcement')) if dp is not None else None,
            'formatting': dp.get(qn('w', 'formatting')) if dp is not None else None,
        }

        headers = {}
        footers = {}
        for part in names:
            if part.startswith('word/header') and part.endswith('.xml'):
                r = ET.fromstring(z.read(part))
                txt = ''.join([t.text for t in r.findall('.//w:t', NS) if t.text]).strip()
                headers[part] = txt
            if part.startswith('word/footer') and part.endswith('.xml'):
                r = ET.fromstring(z.read(part))
                txt = ''.join([t.text for t in r.findall('.//w:t', NS) if t.text]).strip()
                footers[part] = txt

    flow = []
    tables = []
    all_controls = []
    paragraph_counter = 0
    table_counter = 0

    for child in list(body):
        tag = child.tag.split('}')[-1]
        if tag == 'p':
            txt = ''.join([t.text for t in child.findall('.//w:t', NS) if t.text]).strip()
            pstyle = child.find('w:pPr/w:pStyle', NS)
            flow.append({
                'kind': 'paragraph',
                'paragraph_index': paragraph_counter,
                'style': pstyle.get(qn('w', 'val')) if pstyle is not None else None,
                'text': txt,
            })
            all_controls.extend(extract_content_controls_from_scope(child, f'paragraph:{paragraph_counter}'))
            paragraph_counter += 1
        elif tag == 'tbl':
            rows_out = []
            trs = child.findall('w:tr', NS)
            for ri, tr in enumerate(trs):
                cells_out = []
                tcs = tr.findall('w:tc', NS)
                for ci, tc in enumerate(tcs):
                    tc_pr = tc.find('w:tcPr', NS)
                    grid_span = None
                    v_merge = None
                    if tc_pr is not None:
                        gs = tc_pr.find('w:gridSpan', NS)
                        vm = tc_pr.find('w:vMerge', NS)
                        if gs is not None:
                            grid_span = gs.get(qn('w', 'val'))
                        if vm is not None:
                            v_merge = vm.get(qn('w', 'val')) or 'continue'

                    cell_controls = extract_content_controls_from_scope(tc, f'table:{table_counter}:r{ri}:c{ci}')
                    all_controls.extend(cell_controls)
                    cells_out.append({
                        'cell_index': ci,
                        'text': extract_cell_text(tc),
                        'grid_span': grid_span,
                        'v_merge': v_merge,
                        'content_controls': cell_controls,
                    })
                rows_out.append({'row_index': ri, 'cells': cells_out})

            table_hint = table_title_hint(rows_out)
            tables.append({
                'table_index': table_counter,
                'row_count': len(rows_out),
                'column_count_max': max((len(r['cells']) for r in rows_out), default=0),
                'title_hint': table_hint,
                'rows': rows_out,
            })
            flow.append({
                'kind': 'table',
                'table_index': table_counter,
                'row_count': len(rows_out),
                'title_hint': table_hint,
            })
            table_counter += 1
        elif tag == 'sectPr':
            flow.append({'kind': 'section_break'})
        else:
            flow.append({'kind': tag})

    bookmark_starts = []
    bookmark_by_id = {}
    for b in doc_root.findall('.//w:bookmarkStart', NS):
        bid = b.get(qn('w', 'id'))
        name = b.get(qn('w', 'name'))
        bookmark_starts.append({'id': bid, 'name': name})
        bookmark_by_id[bid] = name
    bookmark_ends = []
    for b in doc_root.findall('.//w:bookmarkEnd', NS):
        bid = b.get(qn('w', 'id'))
        bookmark_ends.append({'id': bid, 'name': bookmark_by_id.get(bid, '')})

    fields_simple = [f.get(qn('w', 'instr')) for f in doc_root.findall('.//w:fldSimple', NS) if f.get(qn('w', 'instr'))]
    fields_instrtext = []
    for f in doc_root.findall('.//w:instrText', NS):
        if f.text and f.text.strip():
            fields_instrtext.append(f.text.strip())

    # VBA extraction
    vba = {
        'present': False,
        'modules': [],
        'procedures': [],
        'event_procedures': [],
        'tag_references': [],
    }
    parser = VBA_Parser(str(WORD_FILE))
    try:
        if parser.detect_vba_macros():
            vba['present'] = True
            proc_pattern = re.compile(r'(?im)^\s*(?:Public|Private|Friend)?\s*(Sub|Function)\s+([A-Za-z_][A-Za-z0-9_]*)')
            tag_pattern = re.compile(r'SelectContentControlsByTag\("([^"]+)"\)', re.IGNORECASE)
            for (_, stream_path, vba_filename, vba_code) in parser.extract_macros():
                module_name = vba_filename or stream_path
                if module_name not in vba['modules']:
                    vba['modules'].append(module_name)
                if not vba_code:
                    continue
                for kind, name in proc_pattern.findall(vba_code):
                    vba['procedures'].append({'module': module_name, 'kind': kind, 'name': name})
                    if name.lower().startswith('document_') or 'contentcontrol' in name.lower() or 'open' in name.lower():
                        vba['event_procedures'].append({'module': module_name, 'kind': kind, 'name': name})
                for tag in tag_pattern.findall(vba_code):
                    vba['tag_references'].append(tag)
    finally:
        parser.close()

    vba['modules'] = sorted(vba['modules'])
    vba['procedures'] = sorted(vba['procedures'], key=lambda x: (x['module'], x['name']))
    vba['event_procedures'] = sorted(vba['event_procedures'], key=lambda x: (x['module'], x['name']))
    vba['tag_references'] = sorted(set(vba['tag_references']))
    proc_names = [p['name'] for p in vba['procedures']]
    vba_behavior_signals = {
        'visibility_or_layout': sorted([n for n in proc_names if re.search(r'(Show|Hide|Visible|Layout|Matrix|Variant|Collapsed|Frame|Width|Columns?)', n, re.IGNORECASE)]),
        'auto_population_or_sync': sorted([n for n in proc_names if re.search(r'(Update|Set|Ensure|Refresh|Init|Normalize|Rebuild|Configure)', n, re.IGNORECASE)]),
        'calculations_or_formatting': sorted([n for n in proc_names if re.search(r'(Calc|Count|Format|Round|Parse|Build)', n, re.IGNORECASE)]),
        'event_driven': sorted([p['name'] for p in vba['event_procedures']]),
    }

    ctrl_counter = Counter(c['type'] for c in all_controls)
    tags_counter = Counter(c['tag'] for c in all_controls if c['tag'])

    # locate preserved section anchors in tables + paragraphs
    preserved_keys = {
        'first_page_title': 'Degree of Protection IP WATER Test',
        'test_samples_identification': 'Test Samples Identification',
        'enclosure_dimensions': 'Enclosure Dimensions',
        'observations': 'Observations',
        'conclusion': 'Conclusion',
        'revision_history': 'Revision History',
        'annex': 'ANNEX',
    }
    section_locs = defaultdict(lambda: {'tables': [], 'paragraphs': []})
    for t in tables:
        blob = ' '.join(c['text'] for r in t['rows'] for c in r['cells'] if c['text'])
        for key, needle in preserved_keys.items():
            if needle.lower() in blob.lower():
                section_locs[key]['tables'].append(t['table_index'])
    for item in flow:
        if item.get('kind') != 'paragraph':
            continue
        txt = (item.get('text') or '').strip()
        if not txt:
            continue
        for key, needle in preserved_keys.items():
            if needle.lower() in txt.lower():
                section_locs[key]['paragraphs'].append(item.get('paragraph_index'))

    # probable dynamic visibility/bookmark patterns
    bookmark_names = [b['name'] for b in bookmark_starts if b['name']]
    bookmark_groups = defaultdict(list)
    for n in bookmark_names:
        m = re.match(r'^([A-Za-z]+)_?N?\d+$', n)
        if m:
            bookmark_groups[m.group(1)].append(n)

    return {
        'file': {
            'name': WORD_FILE.name,
            'path': str(WORD_FILE),
            'size_bytes': WORD_FILE.stat().st_size,
            'sha256': sha256(WORD_FILE),
        },
        'protection': protection,
        'headers_text': headers,
        'footers_text': footers,
        'structure': {
            'paragraph_count': paragraph_counter,
            'table_count': table_counter,
            'section_break_count': sum(1 for x in flow if x['kind'] == 'section_break'),
            'flow': flow,
            'tables': tables,
        },
        'content_controls': {
            'count_total': len(all_controls),
            'count_by_type': dict(ctrl_counter),
            'unique_tags': sorted(tags_counter.keys()),
            'tag_usage_count': dict(tags_counter),
            'controls': all_controls,
        },
        'bookmarks': {
            'count_start': len(bookmark_starts),
            'count_end': len(bookmark_ends),
            'starts': bookmark_starts,
            'ends': bookmark_ends,
            'group_patterns': {k: sorted(v) for k, v in sorted(bookmark_groups.items()) if len(v) > 1},
        },
        'fields': {
            'fldSimple_instructions': fields_simple,
            'instrText_fragments': fields_instrtext,
        },
        'vba': vba,
        'vba_behavior_signals': vba_behavior_signals,
        'preservation_section_hits': dict(section_locs),
        'audit_notes': {
            'first_page_lock_rule_implication': 'documentProtection edit=forms with enforcement=0 (template not actively enforcing lock at file level)',
            'dynamic_behavior_inference': [
                'Bookmarks and repeated EXEC/RESULTS variants indicate VBA-driven table visibility matrix.',
                'Content controls with repeated tags (e.g., SELECTOR_TEST) indicate shared styling/validation behavior.',
                'IP selector and FINAL_RESULT controls are central event sources.'
            ],
        },
    }


def excel_cell_value_repr(val):
    if isinstance(val, datetime):
        return val.isoformat()
    if isinstance(val, (int, float, str, bool)) or val is None:
        return val
    # openpyxl may return specialized objects (e.g., ArrayFormula).
    # Persist them as strings to keep formula payload traceable in JSON.
    try:
        return str(val)
    except Exception:
        return repr(val)
    return val


def parse_excel() -> Dict:
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=False, keep_vba=True)

    sheets_meta = {}
    for name in wb.sheetnames:
        ws = wb[name]
        sheets_meta[name] = {
            'max_row': ws.max_row,
            'max_column': ws.max_column,
            'merged_range_count': len(ws.merged_cells.ranges),
        }

    ws = wb['Registro']

    # Full extraction for TEST PARAMETER AND RESULTS domain.
    section_rows = list(range(108, 183))
    nonempty_cells = []
    formulas = []
    dependencies = []

    for r in section_rows:
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            if cell.value is None:
                continue
            col_letter = openpyxl.utils.get_column_letter(c)
            entry = {
                'cell': f'{col_letter}{r}',
                'row': r,
                'col': c,
                'value': excel_cell_value_repr(cell.value),
                'is_formula': isinstance(cell.value, str) and cell.value.startswith('='),
                'data_type': cell.data_type,
                'number_format': cell.number_format,
            }
            nonempty_cells.append(entry)
            if entry['is_formula']:
                formulas.append(entry)
                refs = re.findall(r'\b(?:\$?[A-Z]{1,3}\$?\d+)\b', str(cell.value))
                if refs:
                    dependencies.append({'cell': entry['cell'], 'formula': cell.value, 'refs': refs})

    merged_in_section = []
    for rng in ws.merged_cells.ranges:
        min_row, max_row = rng.min_row, rng.max_row
        if max_row < 108 or min_row > 182:
            continue
        merged_in_section.append({
            'range': str(rng),
            'min_row': min_row,
            'max_row': max_row,
            'min_col': rng.min_col,
            'max_col': rng.max_col,
        })

    # Row-wise snapshot for section.
    row_snapshots = []
    for r in section_rows:
        row_cells = [x for x in nonempty_cells if x['row'] == r]
        row_snapshots.append({
            'row': r,
            'cells': sorted(row_cells, key=lambda x: x['col']),
        })

    # Classify rows into execution/results/mixed for mandatory split design.
    # Priority: explicit row-map (derived from worksheet structure), then keyword fallback.
    manual_row_class = {
        108: 'mixed',
        109: 'execution',
        110: 'execution',
        112: 'execution',
        113: 'execution',
        114: 'supporting_or_layout',
        115: 'results',
        116: 'execution',
        117: 'results',
        118: 'supporting_or_layout',
        119: 'execution',
        121: 'execution',
        122: 'mixed',
        124: 'execution',
        125: 'execution',
        127: 'results',
        128: 'results',
        130: 'execution',
        132: 'mixed',
        134: 'execution',
        136: 'execution',
        137: 'execution',
        138: 'execution',
        140: 'execution',
        141: 'execution',
        142: 'execution',
        143: 'supporting_or_layout',
        144: 'supporting_or_layout',
        145: 'supporting_or_layout',
        146: 'supporting_or_layout',
        147: 'mixed',
        148: 'execution',
        149: 'supporting_or_layout',
        150: 'execution',
        152: 'mixed',
        153: 'supporting_or_layout',
        154: 'execution',
        155: 'execution',
        156: 'execution',
        158: 'results',
        159: 'supporting_or_layout',
        161: 'results',
        163: 'supporting_or_layout',
        164: 'results',
        166: 'results',
        168: 'execution',
        170: 'execution',
        172: 'execution',
        173: 'execution',
        174: 'execution',
        176: 'execution',
        177: 'execution',
        178: 'execution',
        179: 'supporting_or_layout',
        180: 'results',
        181: 'results',
        182: 'results',
    }
    execution_keywords = [
        'Start date', 'End date', 'Duration', 'Category', 'IP5X', 'IPX6',
        'depression', 'extraction rate', 'Test conditions'
    ]
    results_keywords = [
        'Acceptance', 'The protection is satisfactory', 'CONCLUSION', 'RESULTS', 'P/F',
        'deposit', 'inside the enclosure'
    ]
    row_classification = []
    for row in row_snapshots:
        joined = ' '.join(str(c['value']) for c in row['cells']).lower()
        if row['row'] in manual_row_class:
            cls = manual_row_class[row['row']]
        else:
            ex = any(k.lower() in joined for k in execution_keywords)
            rs = any(k.lower() in joined for k in results_keywords)
            if ex and rs:
                cls = 'mixed'
            elif ex:
                cls = 'execution'
            elif rs:
                cls = 'results'
            else:
                cls = 'supporting_or_layout'
        row_classification.append({'row': row['row'], 'classification': cls, 'text_joined': joined[:500]})

    # Key selectors/options references
    key_cells = {}
    for ref in ['F106', 'I106', 'Y109', 'AC109', 'AG109', 'Y136', 'Y140', 'Y154', 'Y166', 'Y172', 'Y176']:
        cell = ws[ref]
        key_cells[ref] = {
            'value': excel_cell_value_repr(cell.value),
            'is_formula': isinstance(cell.value, str) and cell.value.startswith('='),
            'number_format': cell.number_format,
        }

    options_ws = wb['Options']
    ip_option_rows = []
    for r in range(1, options_ws.max_row + 1):
        n_val = options_ws[f'N{r}'].value
        o_val = options_ws[f'O{r}'].value
        if n_val is None and o_val is None:
            continue
        if isinstance(n_val, str) and 'IP' in n_val:
            ip_option_rows.append({'row': r, 'N': n_val, 'O': o_val})

    calc_ws = wb['Cálculos tiempos']
    calc_key = {}
    for ref in ['H16', 'L26', 'L28']:
        c = calc_ws[ref]
        calc_key[ref] = excel_cell_value_repr(c.value)

    return {
        'file': {
            'name': EXCEL_FILE.name,
            'path': str(EXCEL_FILE),
            'size_bytes': EXCEL_FILE.stat().st_size,
            'sha256': sha256(EXCEL_FILE),
        },
        'workbook': {
            'sheet_names': wb.sheetnames,
            'sheets_meta': sheets_meta,
        },
        'registro_test_parameter_and_results': {
            'row_range': '108-182',
            'sample_columns': ['Y', 'AC', 'AG'],
            'required_column_anchor': 'S',
            'nonempty_cell_count': len(nonempty_cells),
            'formula_cell_count': len(formulas),
            'nonempty_cells': nonempty_cells,
            'row_snapshots': row_snapshots,
            'merged_ranges_intersecting_section': merged_in_section,
            'formula_dependencies': dependencies,
            'row_classification': row_classification,
            'key_cells': key_cells,
        },
        'options_sheet_ip_values': ip_option_rows,
        'calculos_tiempos_key_formulas': calc_key,
        'audit_notes': {
            'split_required': 'Rows include both execution parameters and acceptance/result criteria; must be separated into Word Test Execution vs Test Results sections.',
            'sample_matrix_pattern': 'Per-sample tested values repeat in Y/AC/AG columns with duration formulas driven by start/end datetime entries.',
        },
    }


def write_mapping_csv(path: Path):
    rows = [
        {
            'excel_source_block_field': 'Registro!D104, I106, Options!N:O',
            'excel_cell_refs': 'D104;F106;I106;Options!N14:N16',
            'classification': 'execution',
            'target_word_section': 'IP Degree Tested',
            'target_word_table_control': 'Table 2 / IP_SELECTOR + IP_SHOWER',
            'expected_behavior_formula_logic': 'Selector drives dust IP mode (IP5X(1), IP5X(2), IP6X) and updates descriptive method text.',
            'traceability_notes': 'Maintain existing selector architecture; replace water-only options.',
        },
        {
            'excel_source_block_field': 'Registro!C130:D143 (IP5X Category 1 with pressure)',
            'excel_cell_refs': 'C130,D132,D134,D136,D137,D138,D140,D141,D142;R/S columns',
            'classification': 'execution',
            'target_word_section': 'Test Execution',
            'target_word_table_control': 'Execution matrix table(s) currently 12-17',
            'expected_behavior_formula_logic': 'Include category description, depression requirement <=2kPa, duration branch logic, start/end datetime capture.',
            'traceability_notes': 'Duration results must preserve IFERROR(end-start,"-") behavior per sample.',
        },
        {
            'excel_source_block_field': 'Registro!Y136/AC136/AG136',
            'excel_cell_refs': 'Y136,AC136,AG136',
            'classification': 'execution',
            'target_word_section': 'Test Execution',
            'target_word_table_control': 'Per-sample tested duration fields (Category 1)',
            'expected_behavior_formula_logic': '=IFERROR((End-Start),"-") using row 137/138 datetimes for each sample.',
            'traceability_notes': 'Applies to sample columns Y/AC/AG -> Word sample columns 1/2/3.',
        },
        {
            'excel_source_block_field': 'Registro!Y140/AC140/AG140',
            'excel_cell_refs': 'Y140,AC140,AG140',
            'classification': 'execution',
            'target_word_section': 'Test Execution',
            'target_word_table_control': 'Alternate duration branch fields (Category 1)',
            'expected_behavior_formula_logic': 'Continuation branch duration when extraction rate <40 volumes/hour (or until 8h).',
            'traceability_notes': 'Must remain traceable to start/end at rows 141/142.',
        },
        {
            'excel_source_block_field': 'Registro!A147:D156 (IP5X Category 2 without pressure)',
            'excel_cell_refs': 'A147,C150,D152,D154,D155,D156;R/S columns',
            'classification': 'execution',
            'target_word_section': 'Test Execution',
            'target_word_table_control': 'Execution matrix conditional branch for IP5X(2)',
            'expected_behavior_formula_logic': 'No depression row; fixed duration 8h with start/end datetime fields and computed tested duration.',
            'traceability_notes': 'Must not inherit pressure/depression requirements from Category 1.',
        },
        {
            'excel_source_block_field': 'Registro!Y154/AC154/AG154',
            'excel_cell_refs': 'Y154,AC154,AG154',
            'classification': 'execution',
            'target_word_section': 'Test Execution',
            'target_word_table_control': 'Per-sample tested duration fields (Category 2)',
            'expected_behavior_formula_logic': 'Duration derived from row 155/156 datetime difference.',
            'traceability_notes': 'AC/AG formulas are not fully IFERROR-hardened in source; preserve intended robust behavior.',
        },
        {
            'excel_source_block_field': 'Registro!C168:D178 (IPX6 with depression)',
            'excel_cell_refs': 'C168,D172,D173,D174,D176,D177,D178;R/S columns',
            'classification': 'execution',
            'target_word_section': 'Test Execution',
            'target_word_table_control': 'Execution matrix conditional branch for IP6X',
            'expected_behavior_formula_logic': 'Depression requirement + dual duration branch with start/end timestamps.',
            'traceability_notes': 'Keep same per-sample matrix pattern as Category 1.',
        },
        {
            'excel_source_block_field': 'Registro!Y172/AC172/AG172',
            'excel_cell_refs': 'Y172,AC172,AG172',
            'classification': 'execution',
            'target_word_section': 'Test Execution',
            'target_word_table_control': 'Per-sample tested duration fields (IP6X main branch)',
            'expected_behavior_formula_logic': '=IFERROR(End-Start,"---") from rows 173/174.',
            'traceability_notes': 'String fallback differs ("---"), preserve source intent.',
        },
        {
            'excel_source_block_field': 'Registro!Y176/AC176/AG176',
            'excel_cell_refs': 'Y176,AC176,AG176',
            'classification': 'execution',
            'target_word_section': 'Test Execution',
            'target_word_table_control': 'Per-sample tested duration fields (IP6X continuation branch)',
            'expected_behavior_formula_logic': '=IFERROR(End-Start,"---") from rows 177/178.',
            'traceability_notes': 'Continuation rule must stay linked to extraction-rate condition.',
        },
        {
            'excel_source_block_field': 'Registro!C121:D128 (probe/force/acceptance setup)',
            'excel_cell_refs': 'C121,D122,D124,D125,D127,D128;R/S columns',
            'classification': 'mixed',
            'target_word_section': 'Test Execution + Test Results',
            'target_word_table_control': 'Execution parameter rows plus results acceptance rows',
            'expected_behavior_formula_logic': 'Probe diameter/force belong to execution; acceptance statement row belongs to results.',
            'traceability_notes': 'Explicit split required to avoid losing acceptance criterion context.',
        },
        {
            'excel_source_block_field': 'Registro!D158:D166 (IP5X acceptance)',
            'excel_cell_refs': 'D158,D159,D161,D163,D164,D166,S164,S166,Y166/AC166/AG166',
            'classification': 'results',
            'target_word_section': 'Test Results',
            'target_word_table_control': 'Results matrix table(s) currently 18-22',
            'expected_behavior_formula_logic': 'Capture IEC60529 and IEC62208 acceptance; include measured deposit <=1 g/m2 and P/F evaluation.',
            'traceability_notes': 'Y166/AC166/AG166 array formulas compute pass/fail from deposit values.',
        },
        {
            'excel_source_block_field': 'Registro!D180:D181 (IP6X acceptance conditions)',
            'excel_cell_refs': 'D180,D181;R181,S181',
            'classification': 'results',
            'target_word_section': 'Test Results',
            'target_word_table_control': 'Results matrix conditional row(s) for IP6X',
            'expected_behavior_formula_logic': 'Protection satisfactory if no visible dust deposit inside enclosure.',
            'traceability_notes': 'Must be shown for IP6X mode with P/F tested outcomes per sample.',
        },
        {
            'excel_source_block_field': 'Registro!A182,V183,Y183,V185,Y185',
            'excel_cell_refs': 'A182,C183,J183,V183,Y183,J185,V185,Y185',
            'classification': 'results',
            'target_word_section': 'Conclusion',
            'target_word_table_control': 'Existing Conclusion section (preserved structure)',
            'expected_behavior_formula_logic': 'Final report result roll-up derived from test outcomes and selected IP code.',
            'traceability_notes': 'Conclusion table is preserved; only source-linked semantics update for dust context.',
        },
        {
            'excel_source_block_field': 'Registro!Rows 108-109 / 147-148 sample headers',
            'excel_cell_refs': 'Y108,AC108,AG108,Y109,AC109,AG109,Y147,AC147,AG147,Y148,AC148,AG148',
            'classification': 'execution',
            'target_word_section': 'Test Execution + Test Results sample columns',
            'target_word_table_control': 'Sample Tested columns in execution/results tables',
            'expected_behavior_formula_logic': 'Preserve matrix for up to 3 sample columns with consistent sample numbering and tested-value capture.',
            'traceability_notes': 'Word template already supports variant sample tables; reuse that mechanism.',
        },
        {
            'excel_source_block_field': 'Registro!Rows 206-220 test equipment',
            'excel_cell_refs': 'C207:AF220',
            'classification': 'execution',
            'target_word_section': 'Test Equipment',
            'target_word_table_control': 'Existing lab-specific equipment tables (preserved architecture)',
            'expected_behavior_formula_logic': 'Equipment lines are lookup-driven from external catalogs; dust-appropriate equipment rows must populate tested setup.',
            'traceability_notes': 'Section is not on mandatory preserve list; can be adapted while keeping table style.',
        },
        {
            'excel_source_block_field': 'Registro!Rows 223-249 measurement uncertainty',
            'excel_cell_refs': 'C224:AE249',
            'classification': 'results',
            'target_word_section': 'Observations / Annex context',
            'target_word_table_control': 'Potential annex or observation references (preserve existing sections)',
            'expected_behavior_formula_logic': 'Uncertainty values are equipment-derived; include as supporting evidence where current template architecture allows.',
            'traceability_notes': 'No direct mandatory insertion in preserved core sections unless already represented.',
        },
        {
            'excel_source_block_field': 'Registro!Rows 144-146 confidentiality statements',
            'excel_cell_refs': 'A144:A146',
            'classification': 'supporting',
            'target_word_section': 'Footer/disclaimer areas',
            'target_word_table_control': 'Existing legal disclaimer blocks',
            'expected_behavior_formula_logic': 'Retain legal/confidential wording behavior.',
            'traceability_notes': 'Keep wording coherence with Word first-page and footer constraints.',
        },
    ]

    with path.open('w', newline='', encoding='utf-8') as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)


def write_split_matrix_csv(path: Path, excel_audit: Dict):
    rows = excel_audit['registro_test_parameter_and_results']['row_classification']
    with path.open('w', newline='', encoding='utf-8') as f:
        w = csv.DictWriter(f, fieldnames=['row', 'classification', 'text_joined'])
        w.writeheader()
        w.writerows(rows)


def write_row_target_csv(path: Path, excel_audit: Dict):
    class_rows = {int(r['row']): r for r in excel_audit['registro_test_parameter_and_results']['row_classification']}
    snapshots = {int(r['row']): r for r in excel_audit['registro_test_parameter_and_results']['row_snapshots']}
    rows_out = []
    for row_num in sorted(class_rows.keys()):
        cls = class_rows[row_num]['classification']
        if cls == 'execution':
            target = 'Test Execution'
            rationale = 'Operational setup/inputs/timings.'
        elif cls == 'results':
            target = 'Test Results'
            rationale = 'Acceptance, measured outcomes, or final verdict evidence.'
        elif cls == 'mixed':
            target = 'Split Across Test Execution + Test Results'
            rationale = 'Contains both setup/process and evaluative result semantics.'
        else:
            target = 'Support/Context (no direct split target)'
            rationale = 'Layout/header/disclaimer/supporting context.'

        cells = snapshots.get(row_num, {}).get('cells', [])
        refs = [c['cell'] for c in cells]
        rows_out.append({
            'row': row_num,
            'classification': cls,
            'target_word_section': target,
            'rationale': rationale,
            'source_cells_nonempty': ';'.join(refs),
        })

    with path.open('w', newline='', encoding='utf-8') as f:
        w = csv.DictWriter(
            f,
            fieldnames=['row', 'classification', 'target_word_section', 'rationale', 'source_cells_nonempty'],
        )
        w.writeheader()
        w.writerows(rows_out)


def main():
    OUT_DIR.mkdir(exist_ok=True)

    word_audit = parse_word()
    excel_audit = parse_excel()

    timestamp = datetime.now(timezone.utc).isoformat()
    meta = {
        'generated_at_utc': timestamp,
        'phase': ['phase_1_audit', 'phase_2_mapping'],
        'source_files': [str(WORD_FILE), str(EXCEL_FILE)],
    }

    with (OUT_DIR / 'phase1_word_audit.json').open('w', encoding='utf-8') as f:
        json.dump({'meta': meta, 'word_audit': word_audit}, f, indent=2, ensure_ascii=False)

    with (OUT_DIR / 'phase1_excel_audit.json').open('w', encoding='utf-8') as f:
        json.dump({'meta': meta, 'excel_audit': excel_audit}, f, indent=2, ensure_ascii=False)

    write_mapping_csv(OUT_DIR / 'phase2_excel_to_word_mapping.csv')
    write_split_matrix_csv(OUT_DIR / 'phase2_row_split_matrix.csv', excel_audit)
    write_row_target_csv(OUT_DIR / 'phase2_row_to_word_target.csv', excel_audit)

    summary = {
        'generated_at_utc': timestamp,
        'outputs': [
            str(OUT_DIR / 'phase1_word_audit.json'),
            str(OUT_DIR / 'phase1_excel_audit.json'),
            str(OUT_DIR / 'phase2_excel_to_word_mapping.csv'),
            str(OUT_DIR / 'phase2_row_split_matrix.csv'),
            str(OUT_DIR / 'phase2_row_to_word_target.csv'),
        ],
        'word': {
            'table_count': word_audit['structure']['table_count'],
            'content_control_count': word_audit['content_controls']['count_total'],
            'bookmark_start_count': word_audit['bookmarks']['count_start'],
            'vba_present': word_audit['vba']['present'],
            'event_procedures_count': len(word_audit['vba']['event_procedures']),
        },
        'excel': {
            'section_nonempty_cells': excel_audit['registro_test_parameter_and_results']['nonempty_cell_count'],
            'section_formula_cells': excel_audit['registro_test_parameter_and_results']['formula_cell_count'],
            'section_merged_ranges': len(excel_audit['registro_test_parameter_and_results']['merged_ranges_intersecting_section']),
        },
    }

    with (OUT_DIR / 'phase1_phase2_summary.json').open('w', encoding='utf-8') as f:
        json.dump(summary, f, indent=2, ensure_ascii=False)

    print(json.dumps(summary, indent=2, ensure_ascii=False))


if __name__ == '__main__':
    main()
