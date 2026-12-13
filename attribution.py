"""Descriptive statistics and additive changes for cleaned province-year rows."""
from __future__ import annotations

import math
import pandas as pd

from pipeline import PARTS, growth_exceeds, percent_change

LABELS = dict(zip(PARTS, ['煤', '石油', '天然气', '水泥']))
NET_SHARE = '净贡献率（%）'
ABS_SHARE = '绝对变动占比（%）'


def comparison_rows(records, regions, start, end):
    """Retain missing years for both the chart and the workbook."""
    values = {(r['year'], r['province']): r['total_mt'] for r in records}
    return [{'年份': year, **{p: values.get((year, p)) for p in regions}}
            for year in range(start, end + 1)]


def describe(rows, regions):
    """Only observed values enter each region's mean. A measured zero counts."""
    out = []
    for region in regions:
        values = [row[region] for row in rows if row[region] is not None]
        count = len(values)
        total = _total(values)
        mean = None
        if count:
            mean = total / count if total is not None else _total(v / count for v in values)
        out.append({'省份': region, '有效年数': count, '缺测年数': len(rows) - count,
                    '年均值': mean, '最低值': min(values, default=None),
                    '最高值': max(values, default=None)})
    return out


def _total(values):
    try:
        return math.fsum(values)
    except OverflowError:
        return None


def _share(value, denominator):
    if value is None or not denominator:
        return None
    share = value / denominator * 100
    return share if math.isfinite(share) else None


def compare(records, start, end, regions=None):
    """Attribute the change to paired regions, never to coverage changes.

    Region and component breakdowns are two views of the same net change.
    A zero or unresolved denominator does not remove the physical changes.
    """
    regions = list(dict.fromkeys(regions if regions is not None else (r['province'] for r in records)))
    left = {r['province']: r for r in records if r['year'] == start}
    right = {r['province']: r for r in records if r['year'] == end}
    paired = [p for p in regions if p in left and p in right] if start < end else []
    result = dict(start=start, end=end, coverage=len(paired), regions=[], sources=[],
                  excluded=[p for p in regions if p not in paired], focus=[],
                  positive=None, negative=None, net=None, residual=None, denominator=None)
    if not paired:
        return result

    rows = result['regions']
    for name in paired:
        a, b = left[name]['total_mt'], right[name]['total_mt']
        rows.append({'省份': name, '起年总量': a, '末年总量': b,
                     '增加量': b - a, '累计增长率': percent_change(b, a)})
    rows.sort(key=lambda row: -row['增加量'])
    deltas = [row['增加量'] for row in rows]
    net = _total(deltas)
    # Near-cancelling decimal inputs can leave a spurious nonzero binary residue.
    roundoff = math.fsum(4 * math.ulp(max(r['起年总量'], r['末年总量']))
                         for r in rows if r['增加量'] != 0)
    denominator = net if net is not None and abs(net) > roundoff else None
    extent = _total(abs(v) for v in deltas)
    for row in rows:
        row[NET_SHARE] = _share(row['增加量'], denominator)
        row[ABS_SHARE] = _share(abs(row['增加量']), extent)

    # Do not combine partial components from different subsets of provinces.
    endpoints = [data[p] for data in (left, right) for p in paired]
    if all(r.get(k) is not None for r in endpoints for k in PARTS):
        for key, label in LABELS.items():
            change = _total(right[p][key] - left[p][key] for p in paired)
            result['sources'].append({'来源': label,
                                      '起年总量': _total(left[p][key] for p in paired),
                                      '末年总量': _total(right[p][key] for p in paired),
                                      '增加量': change, NET_SHARE: _share(change, denominator)})
        changes = [r['增加量'] for r in result['sources']]
        if net is not None and None not in changes:
            result['residual'] = _total([net, *(-d for d in changes)])

    threshold = float(pd.Series([r['末年总量'] for r in rows]).quantile(.75))
    result.update(positive=_total(v for v in deltas if v > 0),
                  negative=_total(v for v in deltas if v < 0), net=net,
                  denominator=denominator, threshold=threshold,
                  focus=[r['省份'] for r in rows if r['末年总量'] >= threshold
                         and growth_exceeds(r['累计增长率'], 10)])
    return result
