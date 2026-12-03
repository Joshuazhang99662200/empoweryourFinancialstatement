import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT
SCRIPT = SKILL / 'scripts' / 'forecast.py'


class ForecastCliTests(unittest.TestCase):
    def test_blank_template_keeps_annual_to_month_calendar_constants(self):
        import importlib.util
        spec = importlib.util.spec_from_file_location('calendar_check', SCRIPT)
        engine = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(engine)
        template = engine.Package(engine.TEMPLATE)
        for column in 'CDEFGH':
            for row in [115, 122, 180]:
                self.assertEqual(template.value(engine.BS, column + str(row)), 12)
            self.assertIsNone(template.value(engine.BS, column + '185'))

    def run_cli(self, *args):
        return subprocess.run([sys.executable, str(SCRIPT), *map(str, args)],
                              capture_output=True, text=True, encoding='utf-8')

    def test_form_preserves_missing_values(self):
        with tempfile.TemporaryDirectory() as d:
            out = Path(d) / 'inputs.json'
            p = self.run_cli('form', '--output', out, '--base-year', 2024, '--years', 3)
            self.assertEqual(p.returncode, 0, p.stderr)
            data = json.loads(out.read_text(encoding='utf-8'))
            self.assertEqual(len(data['forecast']), 3)
            self.assertIsNone(data['forecast'][0]['pl']['5'])
            self.assertIsNone(data['history'][-1]['assets']['2'])
            self.assertEqual(data['forecast'][0]['year'], 2025)

    def test_demo_validates_but_missing_quantity_is_rejected(self):
        with tempfile.TemporaryDirectory() as d:
            demo = SKILL / 'assets' / 'example-input.json'
            p = self.run_cli('validate-input', '--input', demo)
            self.assertEqual(p.returncode, 0, p.stderr)
            data = json.loads(demo.read_text(encoding='utf-8'))
            data['forecast'][0]['pl']['5'] = None
            data['zero_rows']['pl'] = [x for x in data['zero_rows']['pl'] if int(x) != 5]
            inp = Path(d) / 'missing.json'
            inp.write_text(json.dumps(data), encoding='utf-8')
            p = self.run_cli('validate-input', '--input', inp)
            self.assertNotEqual(p.returncode, 0)
            self.assertIn('pl.5', p.stderr)

    def test_duplicate_product_cost_modes_are_rejected(self):
        with tempfile.TemporaryDirectory() as d:
            data = json.loads((SKILL / 'assets' / 'example-input.json').read_text(encoding='utf-8'))
            data['cost_links']['services'] = 'A'
            inp = Path(d) / 'duplicate.json'
            inp.write_text(json.dumps(data), encoding='utf-8')
            p = self.run_cli('validate-input', '--input', inp)
            self.assertNotEqual(p.returncode, 0)
            self.assertIn('重复', p.stderr)

    def test_form_does_not_overwrite_filled_parameters(self):
        with tempfile.TemporaryDirectory() as d:
            out = Path(d) / 'inputs.json'
            out.write_text('{"company":"existing"}', encoding='utf-8')
            p = self.run_cli('form', '--output', out)
            self.assertNotEqual(p.returncode, 0)
            self.assertEqual(out.read_text(encoding='utf-8'), '{"company":"existing"}')

    def test_unspecified_impairment_asset_is_rejected(self):
        with tempfile.TemporaryDirectory() as d:
            data = json.loads((SKILL / 'assets' / 'example-input.json').read_text(encoding='utf-8'))
            data['forecast'][0]['pl']['166'] = 5
            inp = Path(d) / 'impairment.json'
            inp.write_text(json.dumps(data), encoding='utf-8')
            p = self.run_cli('validate-input', '--input', inp)
            self.assertNotEqual(p.returncode, 0)
            self.assertIn('减值', p.stderr)

    def test_free_products_still_require_a_cost_mode(self):
        with tempfile.TemporaryDirectory() as d:
            data = json.loads((SKILL / 'assets' / 'example-input.json').read_text(encoding='utf-8'))
            data['cost_links'] = {k: None for k in data['cost_links']}
            for period in data['forecast']:
                period['pl']['6'] = 0
                for r in [29, 30, 31, 33, 35]:
                    period['pl'].pop(str(r), None)
            inp = Path(d) / 'free-product.json'
            inp.write_text(json.dumps(data), encoding='utf-8')
            p = self.run_cli('validate-input', '--input', inp)
            self.assertNotEqual(p.returncode, 0)
            self.assertIn('成本模式', p.stderr)

    def test_prepare_preserves_original_and_patches_three_statements(self):
        import hashlib
        source = SKILL / 'assets' / 'model-template.xlsx'
        before = hashlib.sha256(source.read_bytes()).hexdigest() if source.exists() else ''
        with tempfile.TemporaryDirectory() as d:
            out = Path(d) / 'forecast.xlsx'
            p = self.run_cli('prepare', '--input', SKILL / 'assets' / 'example-input.json', '--output', out)
            self.assertEqual(p.returncode, 0, p.stderr)
            self.assertEqual(hashlib.sha256(source.read_bytes()).hexdigest(), before)
            with zipfile.ZipFile(out) as z:
                ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
                texts = [z.read(n).decode('utf-8') for n in z.namelist() if n.startswith('xl/worksheets/') and n.endswith('.xml')]
                self.assertFalse(any('#REF!' in x for x in texts))
                s = ET.fromstring(z.read('xl/worksheets/sheet2.xml'))
                formula = s.find('.//m:c[@r="D4"]/m:f', ns).text
                self.assertIn('/10000', formula)
                bs = ET.fromstring(z.read('xl/worksheets/sheet4.xml'))
                self.assertIsNotNone(bs.find('.//m:c[@r="D24"]/m:f', ns))
                self.assertIsNotNone(bs.find('.//m:c[@r="L24"]/m:f', ns))
            log = json.loads(out.with_suffix('.changes.json').read_text(encoding='utf-8'))
            self.assertGreater(len(log['changes']), 0)

    def test_prepared_shared_formula_groups_have_no_overwritten_members(self):
        import re
        with tempfile.TemporaryDirectory() as d:
            out = Path(d) / 'shared.xlsx'
            p = self.run_cli('prepare', '--input', SKILL / 'assets' / 'example-input.json', '--output', out)
            self.assertEqual(p.returncode, 0, p.stderr)
            ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
            with zipfile.ZipFile(out) as z:
                for name in z.namelist():
                    if not name.startswith('xl/worksheets/') or not name.endswith('.xml'):
                        continue
                    root = ET.fromstring(z.read(name))
                    for cell in root.findall('.//m:c', ns):
                        f = cell.find('m:f', ns)
                        if f is None or f.get('t') != 'shared' or not f.get('ref'):
                            continue
                        bounds = re.findall(r'([A-Z]+)(\d+)', f.get('ref'))
                        if len(bounds) != 2 or len(bounds[0][0]) != 1 or len(bounds[1][0]) != 1:
                            continue
                        for row in range(int(bounds[0][1]), int(bounds[1][1]) + 1):
                            for col in range(ord(bounds[0][0]), ord(bounds[1][0]) + 1):
                                a = chr(col) + str(row)
                                follower = root.find('.//m:c[@r="' + a + '"]/m:f', ns)
                                self.assertTrue(follower is not None and follower.get('si') == f.get('si'), name + ': shared range has overwritten member ' + a)


if __name__ == '__main__':
    unittest.main()
