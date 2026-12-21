"""Read-only OOXML residue, chart parity and source-to-slide audit. See ../audit.md."""
import argparse
from decimal import Decimal, ROUND_HALF_UP
from io import BytesIO
import json
import posixpath as pp
import re
import sys
from zipfile import BadZipFile, ZipFile

from defusedxml import ElementTree as ET
from openpyxl import load_workbook

NS = {'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
RID = '{' + NS['r'] + '}id'
REF = re.compile(r"(?:'((?:[^']|'')+)'|([^'!\[\]]+))!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)", re.I)


def text(e, path='.//a:t'):
    return ''.join(t.text or '' for t in e.findall(path, NS))


def local(tag):
    return tag.rsplit('}', 1)[-1]


def notes_text(root):
    return '\n'.join(t for s in root.findall('.//p:sp', NS)
                     if all(ph.get('type', 'body') == 'body' for ph in s.findall('.//p:ph', NS))
                     if (t := text(s).strip()))


def template_notes(path):
    if not path:
        return set()
    with ZipFile(path) as z:
        return {t for n in z.namelist() if re.fullmatch(r'ppt/notesSlides/notesSlide[^/]*\.xml', n)
                if (t := notes_text(ET.fromstring(z.read(n))))}


def number(value):
    if value is None:
        return None
    if isinstance(value, bool):
        raise ValueError('boolean is not a metric')
    result = Decimal(str(value))
    if not result.is_finite():
        raise ValueError('non-finite metric')
    return result


def equal(got, want):
    if isinstance(got, Decimal) and isinstance(want, Decimal):
        return abs(got - want) <= max(Decimal('1e-12'), abs(want) * Decimal('1e-12'))
    return got == want


def sheet_value(ws, formulas, address):
    cell = ws[address]
    if cell.data_type == 'e':
        raise ValueError(f'{ws.title}!{address} contains {cell.value}')
    if cell.value is None and formulas[address].data_type == 'f':
        raise ValueError(f'{ws.title}!{address} formula has no saved result')
    return cell.value


def range_values(values, formulas, reference):
    match = REF.fullmatch(reference or '')
    if not match:
        raise ValueError(f'unsupported sheet reference {reference!r}')
    sheet = (match[1] or match[2]).replace("''", "'")
    ws = values[sheet]
    selection = ws[match[3].replace('$', '')]
    if not isinstance(selection, tuple):
        selection = ((selection,),)
    if len(selection) > 1 and len(selection[0]) > 1:
        raise ValueError(f'expected one row or column: {reference}')
    return [sheet_value(ws, formulas[sheet], cell.coordinate) for row in selection for cell in row]


class Audit:
    def __init__(self, archive):
        self.z = archive
        self.names = set(archive.namelist())
        self.bad = 0
        self.compared = 0
        self.unverified = 0
        self.books = {}
        self.points = {}
        doc = self.xml('ppt/presentation.xml')
        self.slides = [self.resolve('ppt/presentation.xml', e.get(RID))
                       for e in doc.findall('p:sldIdLst/p:sldId', NS)]

    def report(self, status, location, message):
        self.bad += status == 'FAIL'
        self.unverified += status == 'UNVERIFIED'
        print(f'{status} {location}: {message}')

    def xml(self, path):
        return ET.fromstring(self.z.read(path))

    def relationships(self, part):
        folder, name = pp.split(part)
        rel = pp.join(folder, '_rels', name + '.rels')
        return list(self.xml(rel)) if rel in self.names else []

    def resolve(self, part, rid):
        for rel in self.relationships(part):
            if rel.get('Id') != rid:
                continue
            if rel.get('TargetMode') == 'External':
                raise ValueError(f'external relationship {rel.get("Target")}')
            target = rel.get('Target')
            return pp.normpath(target.lstrip('/') if target.startswith('/') else pp.join(pp.dirname(part), target))
        raise ValueError(f'unresolved relationship {rid}')

    def book(self, part):
        if part not in self.books:
            data = self.z.read(part)
            self.books[part] = load_workbook(BytesIO(data), data_only=True), load_workbook(BytesIO(data))
        return self.books[part]

    def residue(self, markers, baseline=()):
        """Inspect all package parts, even outside the visible slide order; never remove anything."""
        def scan(loc, chunks):
            for marker in markers:
                if any(marker.casefold() in chunk.casefold() for chunk in chunks):
                    self.report('FAIL', loc, f'residue marker {marker!r}')

        for part in sorted(self.names):
            if part.endswith(('.xml', '.rels')):
                root = self.xml(part)
                chunks = [node.text for node in root.iter() if node.text]
                chunks += [v for node in root.iter() for v in node.attrib.values()]
                # Joining runs within each paragraph catches split business names in notes/shapes.
                chunks += [''.join(e.itertext()) for e in root.iter() if local(e.tag) == 'p']
                scan(part, chunks)
                if part.startswith('ppt/notesSlides/') and local(root.tag) == 'notes':
                    notes = notes_text(root)
                    if notes:
                        detail = 'speaker notes identical to template' if notes in baseline else 'non-empty speaker notes'
                        self.report('REVIEW', part, detail + '; verify relevance')
                if root.tag == '{' + NS['p'] + '}sld' and root.get('show') in ('0', 'false'):
                    self.report('REVIEW', part, 'hidden slide')
                hidden = [n.get('name', n.get('id', '?')) for n in root.findall('.//p:cNvPr', NS)
                          if n.get('hidden') in ('1', 'true')]
                if hidden:
                    self.report('REVIEW', part, f'hidden objects: {hidden}')
            elif part.startswith('ppt/embeddings/') and not part.endswith('/'):
                if not part.lower().endswith(('.xlsx', '.xlsm')):
                    self.report('UNVERIFIED', part, 'unsupported embedded object; inspect separately')
                    continue
                values, formulas = self.book(part)
                for ws in formulas.worksheets:
                    loc = f'{part}:{ws.title}'
                    if ws.sheet_state != 'visible':
                        self.report('REVIEW', loc, f'{ws.sheet_state} worksheet')
                    # Scan stored cells (including hidden rows/columns), formulas and saved results.
                    saved = values[ws.title]
                    chunks = [ws.title, *(str(n) for n in ws.defined_names.values())]
                    for cell in ws._cells.values():
                        if cell.value is not None:
                            chunks.append(str(cell.value))
                            if cell.data_type == 'f' and saved[cell.coordinate].value is not None:
                                chunks.append(str(saved[cell.coordinate].value))
                    scan(loc, chunks)
                scan(part + ':defined names', [str(n) for n in formulas.defined_names.values()])

    def charts(self, selected=None):
        parts = sorted(n for n in self.names if re.fullmatch(r'ppt/charts/chart[^/]*\.xml', n)) if selected is None else selected
        for part in parts:
            root = self.xml(part)
            series = root.findall('.//c:ser', NS)
            if not series:
                self.report('UNVERIFIED', part, 'no supported chart series')
            link = root.find('c:externalData', NS)
            try:
                book = self.resolve(part, link.get(RID)) if link is not None else None
                wb = self.book(book) if book else None
            except (ValueError, KeyError, OSError, BadZipFile) as ex:
                wb = None
                self.report('UNVERIFIED', part, str(ex))
            if link is None:
                self.report('UNVERIFIED', part, 'no linked embedded XLSX; cache only')
            for idx, ser in enumerate(series, 1):
                for role in ('tx', 'cat', 'val', 'xVal', 'yVal', 'bubbleSize'):
                    node = ser.find('c:' + role, NS)
                    if node is None:
                        continue
                    refs = [e for e in node if local(e.tag).endswith(('Ref', 'Lit'))]
                    if not refs:
                        continue  # e.g. a literal series title
                    r = refs[0]
                    kind = local(r.tag)
                    loc = f'{part}:series {idx}/{role}'
                    if kind not in ('numRef', 'strRef', 'numLit', 'strLit'):
                        self.report('UNVERIFIED', loc, f'unsupported {kind}')
                        continue
                    numeric = kind.startswith('num')
                    cast = number if numeric else lambda v: None if v is None else str(v)
                    cache = r if kind.endswith('Lit') else r.find('c:' + kind[:3] + 'Cache', NS)
                    count = cache.find('c:ptCount', NS) if cache is not None else None
                    if count is None:
                        self.report('UNVERIFIED', loc, 'no stored cache/count')
                        continue
                    size = int(count.get('val'))
                    points = {}
                    if not 0 <= size <= 2_000_000:
                        raise ValueError(f'{loc}: invalid cache size {size}')
                    for point in cache.findall('c:pt', NS):
                        i = int(point.get('idx'))
                        if i in points or not 0 <= i < size:
                            self.report('FAIL', loc, f'duplicate or out-of-range cache point {i}')
                            continue
                        data = point.findtext('c:v', namespaces=NS)
                        points[i] = cast(data if data != '' else None)
                    actual = [points.get(i) for i in range(size)]
                    self.points[part, idx, role] = actual
                    if wb is None or kind.endswith('Lit'):
                        if wb is not None:
                            self.report('UNVERIFIED', loc, 'literal cache has no workbook reference')
                        continue
                    try:
                        expected = [cast(v) for v in range_values(*wb, r.findtext('c:f', namespaces=NS))]
                    except (ValueError, KeyError) as ex:
                        self.report('UNVERIFIED', loc, str(ex))
                        continue
                    if len(expected) != size:
                        self.report('FAIL', loc, f'workbook {len(expected)} cells vs cache {size} points')
                    for i, (got, want) in enumerate(zip(actual, expected), 1):
                        self.compare(f'{loc}[{i}]', got, want)

    def compare(self, loc, got, want):
        self.compared += 1
        if not equal(got, want):
            self.report('FAIL', loc, f'expected {want!r}, got {got!r}')

    def plan(self, plan):
        if not plan.get('checks'):
            return
        source = plan.get('source')
        workbooks = (load_workbook(source, data_only=True), load_workbook(source)) if source else None
        metrics = plan.get('metrics', {})
        def compute(expr, trail=()):
            if not isinstance(expr, dict):
                raise ValueError('metric needs a source reference, named metric, or operation')
            if 'metric' in expr:
                key = expr['metric']
                if key in trail:
                    raise ValueError(f'circular metric: {key}')
                return compute(metrics[key], (*trail, key))
            if 'ref' in expr:
                if not workbooks:
                    raise ValueError('source XLSX not specified')
                nums = [number(v) for v in range_values(*workbooks, expr['ref'])]
                mode = expr.get('reduce', 'cell')
                if mode == 'cell' and len(nums) == 1:
                    return nums[0]
                if mode not in ('sum_known', 'sum_complete'):
                    raise ValueError(f'unsupported reducer {mode}')
                known = [v for v in nums if v is not None]
                return sum(known) if known and (mode == 'sum_known' or len(known) == len(nums)) else None
            op = expr['op']
            if op == 'scale':
                v = compute(expr['value'], trail)
                return None if v is None else v * number(expr['factor'])
            if op not in ('ratio', 'yoy', 'difference'):
                raise ValueError(f'unsupported operation {op}')
            a, b = (compute(expr[k], trail) for k in ('a', 'b'))
            if a is None or b is None:
                return None
            if op == 'difference':
                return a - b
            if b == 0:
                raise ValueError('zero denominator; explicitly review the reporting convention')
            return a / b - (1 if op == 'yoy' else 0)

        def at(items, i):
            if not isinstance(i, int) or not 1 <= i <= len(items):
                raise ValueError(f'invalid 1-based position {i!r}')
            return items[i - 1]

        for i, check in enumerate(plan['checks'], 1):
            loc = check.get('label', f'check {i}')
            try:
                t = check['target']
                # Text checks can pin a label/category; numeric checks must trace back to source.
                want = check['literal'] if 'literal' in check else compute({'metric': check['metric']})
                if 'chart' in t:
                    values = self.points[t['chart'], t['series'], t.get('role', 'val')]
                    got = at(values, t['point'])
                    if 'literal' not in check and want is not None and 'digits' in t:
                        want = want.quantize(Decimal(1).scaleb(-t['digits']), rounding=ROUND_HALF_UP)
                    self.compare(loc, got, want)
                    continue
                if 'embedding' in t:
                    got, = range_values(*self.book(t['embedding']), t['ref'])
                    self.compare(loc, number(got) if 'literal' not in check else got, want)
                    continue
                if 'slide' not in t or (('table' in t) == ('shape_id' in t)):
                    raise ValueError('expected table or shape_id on a slide')
                root = self.xml(at(self.slides, t['slide']))
                if 'table' in t:
                    table = at(root.findall('.//a:tbl', NS), t['table'])
                    row = at(table.findall('a:tr', NS), t['row'])
                    element = at(row.findall('a:tc', NS), t['col'])
                else:
                    element, = [s for s in root.findall('.//p:sp', NS)
                                if s.find('p:nvSpPr/p:cNvPr', NS).get('id') == str(t['shape_id'])]
                got = text(element).strip()
                if 'literal' not in check:
                    fmt = t.get('format', 'f')
                    if not re.fullmatch(r'[+]?[,]?(?:\.\d{1,2})?[f%]', fmt):
                        raise ValueError(f'unsupported display format {fmt!r}')
                    if want is None:
                        want = t.get('missing', '—')
                    else:
                        percent = fmt.endswith('%')
                        precision = re.search(r'\.(\d+)', fmt)
                        digits = int(precision[1]) if precision else 6
                        want = (want * (100 if percent else 1)).quantize(Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP)
                        want = format(want, fmt[:-1] + 'f') + ('%' if percent else '')
                    want = t.get('display', '{value}').replace('{value}', want)
                if t.get('contains', False):
                    self.compared += 1
                    if not re.search(r'(?<![\d.,])' + re.escape(str(want)) + r'(?![\d.,])', got):
                        self.report('FAIL', loc, f'missing text {want!r} in {got!r}')
                else:
                    self.compare(loc, got, str(want))
            except (ValueError, KeyError, IndexError, ArithmeticError) as ex:
                self.report('FAIL', loc, str(ex))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('pptx')
    parser.add_argument('--marker', action='append', default=[], help='old business text to flag; repeatable')
    parser.add_argument('--template', help='original PPTX; flags unchanged speaker notes for review')
    parser.add_argument('--plan', help='JSON checks; use - for stdin')
    args = parser.parse_args()
    try:
        plan = {}
        if args.plan == '-':
            plan = json.loads(sys.stdin.buffer.read().decode('utf-8-sig'))
        elif args.plan:
            with open(args.plan, encoding='utf-8-sig') as f:
                plan = json.load(f)
        markers = [*args.marker, *plan.get('markers', [])]
        if any(not isinstance(m, str) or not m.strip() for m in markers):
            raise ValueError('residue markers must be non-empty text')
        with ZipFile(args.pptx) as z:
            audit = Audit(z)
            audit.residue(markers, template_notes(args.template))
            audit.charts(plan.get('chart_parts'))
            audit.plan(plan)
        if not markers:
            print('INFO No residue markers supplied; inventories require review.')
        if not plan.get('checks'):
            print('INFO No source-to-slide checks supplied; only package inspection and chart/workbook parity attempted.')
        print(f'SUMMARY {audit.compared} comparisons; {audit.bad} mismatches; {audit.unverified} unverified items.')
        return 1 if audit.bad else 2 if audit.unverified else 0
    except (ValueError, KeyError, OSError, TypeError, IndexError, ArithmeticError, BadZipFile, ET.ParseError) as ex:
        print(f'ERROR {ex}', file=sys.stderr)
        return 2


if __name__ == '__main__':
    sys.exit(main())
