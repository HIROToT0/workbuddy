# -*- coding: utf-8 -*-
"""灌砂法压实度数据生成链 —— 严格复刻 Excel「土(竖版)」公式。

全部参数由 config 注入，不硬编码目录/击实报告。
因果方向不可颠倒：rough→sand→after→vol→dry→w→wetmass。
"""
import math
import random

from box_pool import BoxPool
from excel_round import xl_round, xl_plain_round


class Params:
    """击实参数 + 生成区间。默认值 = Excel 表内原值。"""

    def __init__(self, max_dry=1.97, cone_sand=685.0, sand_density=1.38,
                 w_lo=5.0, w_hi=9.0, k_extra=2.5,
                 vol_lo=2550.0, vol_hi=2700.0,
                 wb_lo=200.0, wb_hi=400.0,
                 rough_lo=44.0, rough_hi=75.0,
                 box_base=8200.0, best_water=10.1,
                 tube_id='TK-HZ-050', report_id='DWYTJ20250000000008'):
        self.max_dry = float(max_dry)
        self.cone_sand = float(cone_sand)
        self.sand_density = float(sand_density)
        self.w_lo, self.w_hi = float(w_lo), float(w_hi)
        self.k_extra = float(k_extra)
        self.vol_lo, self.vol_hi = float(vol_lo), float(vol_hi)
        self.wb_lo, self.wb_hi = float(wb_lo), float(wb_hi)
        self.rough_lo, self.rough_hi = float(rough_lo), float(rough_hi)
        self.box_base = float(box_base)
        self.best_water = float(best_water)
        self.tube_id = str(tube_id)
        self.report_id = str(report_id)

    @classmethod
    def from_dict(cls, d):
        d = d or {}
        return cls(**{k: d[k] for k in (
            'max_dry', 'cone_sand', 'sand_density', 'w_lo', 'w_hi', 'k_extra',
            'vol_lo', 'vol_hi', 'wb_lo', 'wb_hi', 'rough_lo', 'rough_hi',
            'box_base', 'best_water', 'tube_id', 'report_id') if k in d})


def make_point(rng, elev, coord, design, pm, pool):
    """按 Excel 因果链生成一个测点的完整数据。"""
    # ① 基盘耗砂
    rough = float(int(rng.random() * (pm.rough_hi - pm.rough_lo) + pm.rough_lo))
    # ② 圆锥体+基板耗砂 = 锥砂 + 粗糙
    sand = pm.cone_sand + rough
    # ③ 灌入试洞后余砂+筒（整数偶数修约）
    after = xl_round(pm.box_base - sand - pm.sand_density *
                     (pm.vol_lo + rng.random() * (pm.vol_hi - pm.vol_lo)), 0)
    # ④ 试坑体积（整数偶数修约）
    vol = xl_round((pm.box_base - sand - after) / pm.sand_density, 0)

    # ⑤ 干密度：区间随机 → 2 位偶数修约 → 钳制压实度
    kmin, kmax = float(design), float(design) + pm.k_extra
    dry_lo = pm.max_dry * kmin / 100
    dry_hi = pm.max_dry * kmax / 100
    dry = xl_round(dry_lo + rng.random() * (dry_hi - dry_lo), 2)
    for _ in range(40):
        k = dry / pm.max_dry * 100
        if k > kmax + 1e-9:
            dry = round(dry - 0.01, 2)
        elif k < kmin - 1e-9:
            dry = round(dry + 0.01, 2)
        else:
            break

    # ⑥ 两个铝盒
    boxdata = []
    for _ in range(2):
        w_t = pm.w_lo + rng.random() * (pm.w_hi - pm.w_lo)
        w_t += (rng.random() - 0.5) * 0.92          # 微变 ±0.46
        w_t = max(pm.w_lo, min(pm.w_hi, w_t))        # 钳制到含水区间
        nm, bw = pool.take()
        wetbox = xl_plain_round(
            rng.random() * (pm.wb_hi - pm.wb_lo) + pm.wb_lo, 2)
        drysoil = xl_round((wetbox - bw) / (w_t * 0.01 + 1), 2)
        drybox = drysoil + bw
        water = wetbox - drybox
        w = xl_round(water / drysoil * 100, 1)
        boxdata.append({'box': bw, 'name': nm, 'wetbox': wetbox,
                        'drybox': drybox, 'water': water,
                        'drysoil': drysoil, 'w': w, 'w_target': w_t})

    # ⑦ 平均含水率
    w1, w2 = boxdata[0]['w'], boxdata[1]['w']
    wavg = xl_round(w1 * 0.5 + 0.5 * w2, 1)
    # ⑧ 湿密度
    wet = dry * (100 + wavg) / 100
    # ⑨ 取样湿重（反推 + 回代校正 ±5）
    wetmass = xl_round((pm.box_base - sand - after) / pm.sand_density *
                       dry * (wavg * 0.01 + 1), 0)
    if vol:
        diff = wetmass / vol - wet
        if diff > 0.00499:
            wetmass -= 5
        elif diff < -0.00499:
            wetmass += 5
    # ⑩ 压实度
    kd = xl_round(dry / pm.max_dry * 100, 1)

    return {
        'coord': coord, 'elev': elev, 'dry': dry, 'wet': wet,
        'wavg': wavg, 'k': kd, 'vol': vol, 'wetmass': wetmass,
        'before': pm.box_base, 'after': after, 'cone_rough': sand,
        'rough': rough, 'sand': sand, 'boxes': boxdata,
    }


def gen_points(seed, elev, coords, design, pm):
    """生成一张委托单的所有测点（单内盒号不重复）。"""
    rng = random.Random(seed)
    pool = BoxPool(rng)
    return [make_point(rng, elev, c, design, pm, pool) for c in coords]
