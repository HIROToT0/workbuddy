# -*- coding: utf-8 -*-
"""盒号池与盒重映射 —— 复刻「土(竖版)」机制。

表内机制（公式原文）：
  行180: 1..140  常量盒号池
  行181: =RAND() ×140
  行182: =INDEX($A$180:$EJ$180, MATCH(SMALL($A$181:$EJ$181,COLUMN()),$A$181:$EJ$181,0))
  ⇒ 1–140 的无重复随机排列，按列顺序分配给各盒位
  盒重 B32 = INDEX({147 项盒重常量数组}, 盒号)

本模块：
  * 盒重表从 xls 公式原文提取出**完整 140 个盒**（`box_weight_full.json`），
    与首版从各块反查的 96 个逐个比对零冲突。
  * 每份记录独立洗牌 1–140，按列顺序取号 → 单份记录内盒号不重复（真实实验室要求）。
"""
import json, os, random

REF = os.path.dirname(os.path.abspath(__file__))
_map = json.load(open(os.path.join(REF, 'box_weight_full.json'), encoding='utf-8'))
BOX_WEIGHT = {k: float(v) for k, v in _map.items()}
POOL_SIZE = 140


def box_name(seq):
    return f'W{int(seq):02d}'


def new_shuffle(rng):
    """1–140 的随机排列（复刻 Excel 的 SMALL/MATCH/INDEX 洗牌结果）"""
    arr = list(range(1, POOL_SIZE + 1))
    rng.shuffle(arr)
    return arr


def assign_boxes(rng, n_needed):
    """取 n_needed 个盒号（单内不重复），返回 [(盒号, 盒重), ...]"""
    pool = new_shuffle(rng)
    return [(box_name(s), BOX_WEIGHT[box_name(s)]) for s in pool[:n_needed]]


class BoxPool:
    """按记录共享的顺序取号池（复刻 Excel 的"按列顺序分配"）"""

    def __init__(self, rng):
        self.rng = rng
        self.seqs = new_shuffle(rng)
        self.i = 0

    def take(self):
        if self.i >= len(self.seqs):
            self.seqs = new_shuffle(self.rng)
            self.i = 0
        seq = self.seqs[self.i]
        self.i += 1
        nm = box_name(seq)
        return nm, BOX_WEIGHT[nm]


if __name__ == '__main__':
    rng = random.Random(2026)
    print('盒重表数量', len(BOX_WEIGHT), '范围',
          min(BOX_WEIGHT.values()), '~', max(BOX_WEIGHT.values()))
    print('抽6个:', assign_boxes(rng, 6))
    p = BoxPool(random.Random(7))
    print('顺序取8个:', [p.take() for _ in range(8)])
