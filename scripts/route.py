#!/usr/bin/env python3
"""Route confirmed business facts to forecasting methods and the next question."""
import argparse
import copy
import json
from pathlib import Path

ACTIVITIES = {'manufacturing', 'technology', 'services', 'resale'}
METHOD_REFS = {
    'manufacturing': 'references/revenue-and-costs.md',
    'technology': 'references/revenue-and-costs.md',
    'services': 'references/revenue-and-costs.md',
    'resale': 'references/revenue-and-costs.md',
    'gross_margin': 'references/revenue-and-costs.md',
}


def restaurant_question(facts, channels):
    if not channels:
        return '餐厅主要做堂食、外卖，还是两者兼有？'
    if 'dine_in' in channels:
        questions = [
            ('seats', '堂食预计有多少座位？请区分桌数和每桌座位数。'),
            ('dine_in_spend_per_guest_cny', '堂食预计每人消费多少元？'),
            ('dine_in_periods', '堂食开午市、晚市，还是午晚都开？'),
            ('dine_in_turns', '每个营业时段计划接待几轮顾客？'),
            ('dine_in_occupancy', '每轮预计坐满多少比例？可以给计划区间。'),
            ('operating_days_per_month', '每月计划营业多少天？'),
        ]
        for key, question in questions:
            if facts.get(key) is None:
                return question
    if 'takeaway' in channels:
        if (facts.get('takeaway_price_basis') == 'platform_net_receipts'
                and facts.get('takeaway_total_fee_rate') is None
                and facts.get('takeaway_gross_order_value_cny') is None):
            return '平台扣费占顾客订单额多少，或一笔订单的原金额与实收分别是多少？'
        for key, question in [
            ('takeaway_periods', '外卖开放哪些时段？'),
            ('takeaway_orders_per_day', '外卖预计每天有多少单？'),
            ('takeaway_spend_per_order_cny', '每笔外卖订单预计确认收入多少元？'),
        ]:
            if facts.get(key) is None:
                return question
    return None


def route(context):
    facts = copy.deepcopy(context.get('facts', context.get('confirmed', {})))
    lines = copy.deepcopy(context.get('business_lines', []))
    questions, gaps, refs = [], [], {'references/interview-flow.md', 'references/working-capital-and-assets.md'}
    stage = context.get('operating_stage')
    baseline = 'opening_plan' if stage == 'preopening' else 'historical_actual' if stage == 'operating' else None
    if context.get('profile') == 'restaurant':
        refs.add('references/restaurant.md')
        channels = context.get('channels', [])
        if any(c not in ('dine_in', 'takeaway') for c in channels) or len(set(channels)) != len(channels):
            raise ValueError('餐厅渠道需为 dine_in、takeaway，且不能重复')
        lines = []
        for channel in channels:
            lines.append({
                'id': channel, 'activity': 'manufacturing',
                'cost_detail': context.get('restaurant_cost_detail'),
                'quantity_unit': '人次' if channel == 'dine_in' else '单',
                'revenue_method': 'seat_capacity' if channel == 'dine_in' else 'order_volume',
                'quantity_formula': '座位×每时段轮次×上座率×营业天数' if channel == 'dine_in' else '日单量×营业天数',
                'price_unit': '元/人次' if channel == 'dine_in' else '元/单',
                'cost_profile': '食材与制作；按实际分工处理人工、包装和渠道费用',
            })
        question = restaurant_question(facts, channels)
        if question:
            questions.append(question)
    for line in lines:
        activity, detail = line.get('activity'), line.get('cost_detail')
        line['cost_method'] = None
        if detail == 'gross_margin_only':
            line['cost_method'] = 'gross_margin'
            line['method_note'] = '缺少成本细项时，采用用户提供并说明口径的毛利率；保留业务类型，后续可细化。'
        elif activity in ACTIVITIES and detail == 'drivers':
            line['cost_method'] = activity
            line['method_note'] = '按该业务的可观测成本动因拆算。'
        elif activity not in ACTIVITIES:
            questions.append(f'{line.get("id", "本业务")}：企业自己生产、交付软件技术、提供人工服务，还是采购后转售？')
        else:
            questions.append(f'{line.get("id", "本业务")}：目前能提供单位成本细项，还是只有整体毛利率？')
        if line['cost_method']:
            refs.add(METHOD_REFS[line['cost_method']])
        else:
            refs.add('references/revenue-and-costs.md')
    methods = [x['cost_method'] for x in lines if x['cost_method']]
    if len(methods) != len(set(methods)):
        gaps.append('多条业务使用同一成本模式：保留独立参数，扩展计算排表；不改名套用其他模式，也不混加不同数量单位。')
    if len(lines) > 3:
        gaps.append('超过三个产品槽位，需扩展收入与成本排表后汇总。')
    if not baseline:
        questions.append('这是已有经营数据的企业，还是筹备中的新业务？')
    if context.get('periodicity') == 'monthly':
        gaps.append('当前随附计算模板为年度；月度业务方法可使用，月度三表需扩展期间列和滚动，不把年度结果除以12。')
    return {
        'baseline_kind': baseline, 'business_lines': lines, 'facts': facts,
        'references': sorted(refs), 'questions': list(dict.fromkeys(questions)),
        'next_question': questions[0] if questions else None,
        'template_compatible': bool(lines) and all(x['cost_method'] for x in lines) and not gaps,
        'engine_gaps': gaps,
        'numeric_forecast_ready': False,
        'numeric_validation': 'not_run; routing does not certify financial inputs',
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--context', required=True)
    parser.add_argument('--output', required=True)
    args = parser.parse_args()
    data = json.loads(Path(args.context).read_text(encoding='utf-8-sig'))
    result = route(data)
    path = Path(args.output)
    if path.resolve() == Path(args.context).resolve():
        parser.error('不能以路由结果覆盖用户上下文')
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(result, ensure_ascii=False, indent=2, allow_nan=False), encoding='utf-8')
    print(json.dumps({'business_lines': len(result['business_lines']), 'next_question': result['next_question'],
                      'template_compatible': result['template_compatible']}, ensure_ascii=False))


if __name__ == '__main__':
    main()
