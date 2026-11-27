# -*- coding: utf-8 -*-
"""精确复刻 Excel「土(竖版)」的修约公式，与现有 banker_round 对比量化差异。

Excel 公式（k 位小数）:
  IF( ((x*10^(k+1) - INT(x*10^(k+1))) <= 0)      # A: 乘后无小数余
      * (MOD(TRUNC(x*10^(k+1)),5) = 0)           # B: 末位为 0 或 5
      * (1 - MOD(INT(x*10^k),2) = 1),            # C: 前一位为偶
      TRUNC(x,k), ROUND(x,k) )
Excel 的 ROUND 会先做 15 位有效数字规范化再「一半远离零」舍入。
"""
import math, random


def _xl_round_half_away(x, k):
    """Excel ROUND：先按 15 位有效数字规范化，再一半远离零舍入"""
    if x == 0:
        return 0.0
    s = f'{x:.15g}'          # Excel 的 15 位有效数字规范化
    try:
        f = float(s)
    except ValueError:
        f = x
    p = 10 ** k
    y = f * p
    # 一半远离零
    r = math.floor(abs(y) + 0.5) * (1 if y >= 0 else -1)
    return r / p


def xl_round(x, k):
    """复刻 Excel 的偶数修约（银行家修约）公式"""
    x = float(x)
    if x == 0:
        return 0.0
    k1 = k + 1
    m = x * (10 ** k1)
    a = (m - math.floor(m)) <= 0
    b = (int(math.trunc(m)) % 5) == 0
    c = (1 - (int(math.floor(x * (10 ** k))) % 2)) == 1
    if a and b and c:
        return math.trunc(x * (10 ** k)) / (10 ** k)
    return _xl_round_half_away(x, k)


def xl_plain_round(x, k):
    """Excel 的普通 ROUND：15 位有效数字规范化 + 一半远离零舍入。
    表里用于 `=ROUND(RAND()*($P$16-$O$16)+$O$16,2)`（湿样+盒重）。"""
    return _xl_round_half_away(float(x), k)


def banker_round(x, ndigits):
    """生成器现有实现（容差判定）"""
    p = 10 ** ndigits
    y = x * p
    fl = math.floor(y)
    frac = y - fl
    if abs(frac - 0.5) < 1e-9:
        return (fl if fl % 2 == 0 else fl + 1) / p
    return round(x, ndigits)


if __name__ == '__main__':
    print('=== 定点案例 ===')
    for x, k in [(1.845, 2), (1.855, 2), (1.835, 2), (1.85, 2), (1.75, 2),
                 (7.05, 1), (8.85, 1), (7.15, 1), (6.35, 1), (90.35, 1),
                 (90.45, 1), (94.55, 1), (2639.13, 0), (4988.9, 0)]:
        print(f'  x={x:<9} k={k}  xl_round={xl_round(x,k):<10} banker={banker_round(x,k):<10}'
              f'{"  ←不同" if abs(xl_round(x,k)-banker_round(x,k))>1e-12 else ""}')

    print('\n=== 随机浮点场景量化（模拟两盒含水率求平均）===')
    random.seed(7)
    diff = 0; n = 200000
    for _ in range(n):
        w1 = random.choice([i / 10 for i in range(50, 91)])
        w2 = random.choice([i / 10 for i in range(50, 91)])
        m = (w1 + w2) / 2
        if abs(xl_round(m, 1) - banker_round(m, 1)) > 1e-12:
            diff += 1
            if diff <= 6:
                print(f'  ({w1}+{w2})/2={m!r}  xl={xl_round(m,1)}  banker={banker_round(m,1)}')
    print(f'  差异率 {diff}/{n} = {diff/n*100:.2f}%')

    print('\n=== 随机连续值场景（干密度/压实度）===')
    diff2 = 0
    for _ in range(200000):
        dry = 1.773 + random.random() * (1.8715 - 1.773)
        d2 = xl_round(dry, 2)
        k = xl_round(d2 / 1.97 * 100, 1)
        if abs(xl_round(d2 / 1.97 * 100, 1) - banker_round(d2 / 1.97 * 100, 1)) > 1e-12:
            diff2 += 1
        if abs(xl_round(k, 1) - banker_round(k, 1)) > 1e-12:
            diff2 += 1
    print(f'  差异率 {diff2}/400000 = {diff2/400000*100:.2f}%')
