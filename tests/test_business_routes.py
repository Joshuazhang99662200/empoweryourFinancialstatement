import importlib.util
import json
import subprocess
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SKILL = ROOT


class BusinessRoutes(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        path = SKILL / 'scripts' / 'route.py'
        spec = importlib.util.spec_from_file_location('business_route', path)
        cls.router = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(cls.router)

    def test_restaurant_preserves_separate_channel_units(self):
        plan = self.router.route({
            'profile': 'restaurant', 'operating_stage': 'preopening',
            'channels': ['dine_in', 'takeaway'],
            'facts': {'seats': 36, 'front_of_house_staff': 3},
        })
        self.assertEqual(plan['baseline_kind'], 'opening_plan')
        self.assertEqual([x['id'] for x in plan['business_lines']], ['dine_in', 'takeaway'])
        self.assertEqual(plan['business_lines'][0]['quantity_unit'], '人次')
        self.assertEqual(plan['business_lines'][1]['quantity_unit'], '单')
        self.assertIn('working-capital-and-assets.md', str(plan['references']))
        self.assertIsNone(plan['facts'].get('kitchen_staff'))
        self.assertEqual(plan['facts']['front_of_house_staff'], 3)
        self.assertFalse(plan['numeric_forecast_ready'])

    def test_each_cost_method_is_selected_from_structured_business_facts(self):
        for mode in ['manufacturing', 'technology', 'services', 'resale']:
            plan = self.router.route({'business_lines': [
                {'id': 'a', 'activity': mode, 'cost_detail': 'drivers'}]})
            self.assertEqual(plan['business_lines'][0]['cost_method'], mode)

    def test_margin_only_is_a_declared_fallback(self):
        plan = self.router.route({'business_lines': [
            {'id': 'a', 'activity': 'technology', 'cost_detail': 'gross_margin_only'}]})
        line = plan['business_lines'][0]
        self.assertEqual(line['cost_method'], 'gross_margin')
        self.assertEqual(line['activity'], 'technology')
        self.assertIn('毛利率', line['method_note'])

    def test_ambiguous_delivery_prompts_for_facts(self):
        plan = self.router.route({'business_lines': [{'id': 'a', 'activity': None, 'cost_detail': None}]})
        self.assertTrue(plan['questions'])
        self.assertIsNone(plan['business_lines'][0]['cost_method'])

    def test_repeated_cost_method_requests_an_engine_extension(self):
        plan = self.router.route({'business_lines': [
            {'id': 'a', 'activity': 'manufacturing', 'cost_detail': 'drivers'},
            {'id': 'b', 'activity': 'manufacturing', 'cost_detail': 'drivers'}]})
        self.assertFalse(plan['template_compatible'])
        self.assertIn('同一成本模式', str(plan['engine_gaps']))

    def test_platform_net_receipts_prompt_for_order_or_fee_basis(self):
        plan = self.router.route({'profile': 'restaurant', 'operating_stage': 'preopening',
            'channels': ['dine_in', 'takeaway'], 'facts': {
                'seats': 36, 'dine_in_spend_per_guest_cny': 100,
                'dine_in_periods': ['dinner'], 'dine_in_turns': 2,
                'dine_in_occupancy': .5, 'operating_days_per_month': 26,
                'takeaway_orders_per_day': 20, 'takeaway_spend_per_order_cny': 60,
                'takeaway_price_basis': 'platform_net_receipts'}})
        self.assertIn('扣费', plan['next_question'])
        self.assertFalse(plan['numeric_forecast_ready'])


class BaselineSemantics(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        spec = importlib.util.spec_from_file_location('neutral_forecast', SKILL / 'scripts' / 'forecast.py')
        cls.engine = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(cls.engine)

    def test_form_requires_a_baseline_kind(self):
        form = self.engine.make_form(2026, 3)
        self.assertIn('baseline_kind', form)
        self.assertIsNone(form['baseline_kind'])

    def test_opening_plan_is_explicit_in_generated_handoff(self):
        import tempfile
        data = json.loads((SKILL / 'assets' / 'example-input.json').read_text(encoding='utf-8'))
        data['baseline_kind'] = 'opening_plan'
        with tempfile.TemporaryDirectory() as d:
            out = Path(d) / 'plan.xlsx'
            metadata = self.engine.prepare(data, out)
            p = self.engine.Package(out)
            self.assertEqual(metadata['baseline_kind'], 'opening_plan')
            intro = '\n'.join(str(p.value('填写说明', 'A' + str(r))) for r in range(1, 18))
            self.assertIn('期初计划', intro)


if __name__ == '__main__':
    unittest.main()
