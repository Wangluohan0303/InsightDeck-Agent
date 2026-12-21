"""Synthetic tests; no business fixtures or PowerPoint required."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

from openpyxl import Workbook
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

ROOT = Path(__file__).parent


class Workflow(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        wb = Workbook()
        wb.active.append(['Period', 'Volume'])
        wb.active.append(['2026-01', 0])
        wb.active.append(['2026-02', None])
        wb.active.append(['2026-03', '=1+2'])
        wb.save(self.root / 'input.xlsx')
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        shape = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
        shape.text = 'Legacy district'
        chart = CategoryChartData()
        chart.categories = ['2026-01', '2026-02']
        chart.add_series('Volume', [0, None])
        slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2), Inches(5), Inches(3), chart)
        deck.save(self.root / 'input.pptx')
        self.plan = {'markers': ['obsolete label'], 'metrics': {'volume': {'ref': 'Sheet!B2'}},
                     'checks': [{'metric': 'volume', 'target': {'chart': 'ppt/charts/chart1.xml', 'series': 1, 'point': 1}}]}

    def invoke(self, script, *args):
        call = subprocess.run([sys.executable, '-X', 'utf8', str(ROOT / script), *map(str, args)],
                              cwd=self.root, capture_output=True, encoding='utf-8', timeout=60)
        self.assertTrue(call.stdout, call.stderr)
        return call.returncode, json.loads(call.stdout)

    def check_qa(self, extra=()):
        (self.root / 'plan.json').write_text(json.dumps(self.plan), encoding='utf-8')
        return self.invoke('qa.py', 'input.pptx', '--source', 'input.xlsx', '--plan', 'plan.json',
                           '--artifacts', 'run', '--no-render', *extra)

    def test_probe_inventory(self):
        code, summary = self.invoke('probe.py', '--xlsx', 'input.xlsx', '--pptx', 'input.pptx', '--detail', 'inventory.json')
        self.assertEqual(code, 0)
        col = summary['xlsx']['sheets'][0]['columns'][1]['counts']
        self.assertEqual((col['zero'], col['missing'], col['uncached_formulas']), (1, 1, 1))
        self.assertEqual(summary['pptx']['chart_count'], 1)
        self.assertEqual(summary['pptx']['embedding_count'], 1)
        self.assertIn('worksheets', summary['pptx']['charts'][0])
        self.assertEqual(self.invoke('probe.py', '--xlsx', 'input.xlsx', '--detail', 'inventory.json')[0], 2)

    def test_qa_skip_does_not_pass(self):
        code, summary = self.check_qa()
        self.assertEqual(code, 2, summary)
        self.assertEqual(summary['checks']['plan_comparisons'], 1)
        self.assertEqual(summary['checks']['validator_exit'], 0)
        self.assertGreater(summary['checks']['cache_vs_workbook_comparisons'], 0)

    def test_qa_numeric_and_marker_fail(self):
        self.plan['metrics']['volume'] = {'ref': 'Sheet!B3'}
        code, summary = self.check_qa(('--marker', 'Legacy district'))
        self.assertEqual(code, 1)
        self.assertGreaterEqual(summary['counts']['FAIL'], 2)

    def test_cache_workbook_mismatch(self):
        original = self.root / 'input.pptx'
        modified = self.root / 'modified.pptx'
        with ZipFile(original) as src, ZipFile(modified, 'w') as dst:
            for item in src.namelist():
                data = src.read(item)
                if item == 'ppt/charts/chart1.xml':
                    self.assertIn(b'<c:v>0</c:v>', data)
                    data = data.replace(b'<c:v>0</c:v>', b'<c:v>99</c:v>', 1)
                dst.writestr(item, data)
        modified.replace(original)
        code, summary = self.check_qa()
        self.assertEqual(code, 1)
        log = (self.root / 'run' / 'qa.log').read_text(encoding='utf-8')
        self.assertIn('series 1/val[1]', log)

    def test_missing_plan_not_pass(self):
        code, summary = self.invoke('qa.py', 'input.pptx', '--plan', 'missing.json', '--artifacts', 'run', '--no-render')
        self.assertEqual(code, 2)
        self.assertEqual(summary['checks']['validator_exit'], 0)


if __name__ == '__main__':
    unittest.main()
