"""Read-only XLSX/PPTX inventory; stdout is a bounded JSON summary."""
import argparse
from collections import Counter
from datetime import date
import json
import math
from pathlib import Path
import re
import sys
from zipfile import ZipFile

from audit_pptx import Audit, NS, RID, local, text
from openpyxl import load_workbook


def clipped(value):
    return str(value)[:120]


def workbook(path, header_row, preview):
    values = load_workbook(path, read_only=True, data_only=True)
    try:
        formulas = load_workbook(path, read_only=True, data_only=False)
        try:
            return [worksheet(ws, formulas[ws.title], header_row, preview) for ws in values.worksheets]
        finally:
            formulas.close()
    finally:
        values.close()


def worksheet(ws, formulas, header_row, preview):
    columns, context, header, examples = [], [], [], []
    rows = 0
    periods = {}
    for i, (cached, raw) in enumerate(zip(ws.iter_rows(values_only=False), formulas.iter_rows(values_only=False), strict=True), 1):
        if i < header_row:
            if len(context) < preview and any(c.value is not None for c in cached):
                context.append([clipped(c.value) for c in cached if c.value is not None])
            continue
        if i == header_row:
            header = [clipped(c.value) if c.value is not None else None for c in cached]
            continue
        if not any(c.value is not None for c in raw):
            continue
        rows += 1
        for j, (c, f) in enumerate(zip(cached, raw, strict=True)):
            if j == len(columns):
                columns.append(Counter(missing=rows-1))
            v = c.value
            k = columns[j]
            if f.data_type == 'f':
                k['formula'] += 1
            if c.data_type == 'e' or (v is None and f.data_type == 'f'):
                kind = 'errors' if c.data_type == 'e' else 'uncached_formulas'
                k[kind] += 1
                if len(examples) < preview:
                    examples.append({'cell': f.coordinate, 'issue': kind})
            elif v is None:
                k['missing'] += 1
            elif isinstance(v, bool):
                k['boolean'] += 1
            elif isinstance(v, (int, float)):
                k['numeric'] += 1
                k['zero'] += v == 0
                k['negative'] += v < 0
                k['nonfinite'] += not math.isfinite(v)
            elif isinstance(v, date) or (isinstance(v, str) and re.fullmatch(r'\d{4}[-/]\d{1,2}(?:[-/]\d{1,2})?', v)):
                k['date_like'] += 1
                parts = [int(piece) for piece in re.split('[-/]', v)] if isinstance(v, str) else [v.year, v.month, v.day]
                try:
                    parsed = date(*parts) if len(parts) == 3 else date(*parts, 1)
                    key = parsed.isoformat()[:7] if len(parts) == 2 else parsed.isoformat()
                    dates = periods.setdefault(j, Counter())
                    dates[key] += 1
                except ValueError:
                    k['invalid_date_like'] += 1
            else:
                k['text'] += 1
        for k in columns[len(cached):]:
            k['missing'] += 1
    return {'sheet': ws.title, 'state': ws.sheet_state, 'dimensions': ws.calculate_dimension(force=True),
            'header_found': bool(header), 'context': context[:preview], 'data_rows': rows,
            'columns': [{'column': j+1, 'header': header[j] if j < len(header) else None,
                         'counts': dict(columns[j]) if j < len(columns) else {},
                         **({'date_hints': {'first': min(periods[j]), 'last': max(periods[j]),
                                            'repeated_values': sum(v-1 for v in periods[j].values())}}
                            if j in periods else {})}
                        for j in range(max(len(header), len(columns)))], 'anomaly_examples': examples}


def presentation(path):
    with ZipFile(path) as archive:
        audit = Audit(archive)
        slides, charts = [], []
        for idx, part in enumerate(audit.slides, 1):
            root = audit.xml(part)
            shapes = [{'id': e.get('id'), 'name': e.get('name'), 'hidden': e.get('hidden') in ('1', 'true'),
                       'kind': local(s.tag), 'text': clipped(text(s))}
                      for s in root.findall('.//p:spTree/', NS) + root.findall('.//p:grpSp/', NS)
                      for e in s.findall('./*/p:cNvPr', NS)]
            links, link_issues = [], []
            for node in root.findall('.//c:chart', NS):
                try:
                    target = audit.resolve(part, node.get(RID))
                    if target not in audit.names:
                        raise ValueError(f'missing chart part: {target}')
                    links.append(target)
                except (ValueError, KeyError) as exc:
                    link_issues.append(clipped(exc))
            slides.append({'slide': idx, 'part': part, 'hidden': root.get('show') in ('0', 'false'),
                           'shape_count': len(shapes), 'shapes': shapes, 'charts': links, 'chart_issues': link_issues})
        for part in sorted(n for n in audit.names if re.fullmatch(r'ppt/charts/(?:chart|chartEx)[^/]*\.xml', n)):
            root = audit.xml(part)
            link = root.find('c:externalData', NS)
            item = {'part': part, 'series': [], 'embedding': None}
            if link is not None:
                try:
                    item['embedding'] = audit.resolve(part, link.get(RID))
                    values, formulas = audit.book(item['embedding'])
                    item['worksheets'] = [{'sheet': ws.title, 'dimensions': ws.calculate_dimension()} for ws in values.worksheets]
                except Exception as exc:
                    item['embedding_issue'] = clipped(exc)
            for plot in root.findall('.//c:plotArea/*', NS):
                for series in plot.findall('c:ser', NS):
                    item['series'].append({'type': local(plot.tag), 'references': [f.text for f in series.findall('.//c:f', NS)]})
            charts.append(item)
        return {'slides': slides, 'charts': charts,
                'embeddings': sorted(n for n in audit.names if n.startswith('ppt/embeddings/') and not n.endswith('/')),
                'link_policy': 'External links are not fetched.'}


def main():
    sys.stdout.reconfigure(encoding='utf-8')
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('--xlsx', type=Path)
    p.add_argument('--pptx', type=Path)
    p.add_argument('--header-row', type=int, default=1)
    p.add_argument('--limit', type=int, default=5, help='preview items per list (1–20)')
    p.add_argument('--detail', type=Path, help='optional NEW local JSON report')
    args = p.parse_args()
    if not (args.xlsx or args.pptx) or args.header_row < 1 or not 1 <= args.limit <= 20:
        p.error('provide an input and valid --header-row/--limit')
    n = args.limit
    summary, detail = {}, {}
    try:
        if args.xlsx:
            detail['xlsx'] = workbook(args.xlsx, args.header_row, n)
            summary['xlsx'] = {'sheet_count': len(detail['xlsx']), 'sheets': [
                dict(s, context=[row[:n] for row in s['context'][:n]], columns=s['columns'][:n], column_count=len(s['columns']))
                for s in detail['xlsx'][:n]]}
        if args.pptx:
            deck = detail['pptx'] = presentation(args.pptx)
            summary['pptx'] = {'slide_count': len(deck['slides']), 'chart_count': len(deck['charts']),
                               'embedding_count': len(deck['embeddings']),
                               'slides': [dict(s, shapes=s['shapes'][:n], charts=s['charts'][:n], chart_issues=s['chart_issues'][:n])
                                          for s in deck['slides'][:n]],
                               'charts': [dict(c, series=[dict(v, references=v['references'][:n]) for v in c['series'][:n]],
                                               series_count=len(c['series']), worksheets=c.get('worksheets', [])[:n])
                                          for c in deck['charts'][:n]]}
        summary['scope'] = 'Inventory only: verify headers, periods, units, comparability and missing-value policy against the source.'
        if args.detail:
            with args.detail.open('x', encoding='utf-8') as f:
                json.dump(detail, f, ensure_ascii=False, indent=2)
            summary['detail'] = str(args.detail)
        print(json.dumps(summary, ensure_ascii=False, separators=(',', ':')))
        return 0
    except Exception as exc:
        print(json.dumps({'status': 'error', 'error': clipped(exc)}, ensure_ascii=False))
        return 2


if __name__ == '__main__':
    sys.exit(main())
