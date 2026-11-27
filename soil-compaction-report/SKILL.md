---
name: soil-compaction-report
description: |
  灌砂法压实度检测的原始记录与检测报告批量生成。按 Excel 台账逐张委托单生成 Word 记录/报告，
  数值严格复刻「土(竖版)」公式链（偶数修约、盒号洗牌、砂量反推），报告数据从记录反读保证一致。
  触发场景：
    - 批量生成压实度灌砂法原始记录 / 检测报告 docx
    - 按新击实报告（最大干密度、最佳含水率、含水区间）重做某目录记录
    - 校验记录/报告数值自洽、盒号盒重、排版溢出
    - 从受理单台账生成土工检测电子版
---

# 灌砂法压实度记录与报告批量生成

把一份 Excel 台账变成一批 Word 原始记录 + 检测报告。数值规则来自「土(竖版)」Excel 公式原文，
不是拍脑袋随机数。

## 快速使用

```bash
cd scripts
cp config.example.json config.json
# 编辑 config.json：台账路径、输出根目录、folder、击实参数
python gen_all.py --config config.json --dry-run    # 预览
python gen_all.py --config config.json              # 生成（自动备份）
python verify.py --config config.json               # 校验
```

## 配置说明

| 字段 | 说明 |
|---|---|
| `ledger` | 台账 xlsx 路径 |
| `out_root` | 输出根目录，下面按 folder 分子目录 |
| `folder` | 只处理指定目录（如 `3746--徐陈`）；留空 = 全部 |
| `params.max_dry` | 最大干密度 g/cm³（击实报告） |
| `params.best_water` | 最佳含水率 % |
| `params.w_lo` / `w_hi` | 含水率生成区间 % |
| `params.cone_sand` | 灌砂筒锥体砂重 g |
| `params.tube_id` | 灌砂筒编号 |
| `params.report_id` | 击实报告编号 |
| `params.sand_density` | 量砂密度 g/cm³ |
| `backup` / `tag` | 是否备份原目录、备份后缀 |
| `make_report` | 是否同时生成报告 |
| `seed_base` | 随机种子基数（默认 20260000，保证可复现） |

台账列约定：1 序号 / 4 设计要求 / 5 检测部位 / 6 标高 / 9–32 测点 / 34 来源路径（倒数第二段为 folder）。

## 核心规则（务必读 references/）

1. **因果方向不可颠倒**：rough → sand → after → vol → dry → w → wetmass。
   先定湿密度再凑砂量会让砂量越界。
2. **偶数修约**：用 `excel_round.xl_round()`（15 位有效数字 + 偶数修约），
   不能用 Python `round()`；普通 ROUND 用 `xl_plain_round()`。
3. **盒号池**：1–140 洗牌，单张委托单内不重复；盒重查 `box_weight_full.json`（完整 140 盒）。
4. **报告 = 记录**：`report.py` 从记录 docx 反读数据，绝不重算。
5. **排版**：记录每页最多 6 点；报告每页 5 点，`n % 5 == 1` 改 4 点均分。
   标题不加页码（页眉已有）；编号留空；统计行留空。
6. **整数显示**：mass/volume 6 字段在数据层 int 化，输出不带 `.0`。

## 校验

`verify.py` 检查：记录页数/结构、表头参数、整数显示、干密度与压实度一致、
压实度达标、含水率区间、砂量自洽、盒重、报告与记录逐点一致、报告编号清空、统计行留空。

排版溢出需另用 Word 转 PDF 检查（文字量 <600 的页判为溢出）：

```python
import win32com.client, pymupdf
w = win32com.client.DispatchEx('Word.Application')   # 注意：Dispatch 会拿空壳
doc = w.Documents.Open(abs_path, ReadOnly=True)
doc.SaveAs(pdf_path, FileFormat=17)
```

## 依赖

- Python 3.8+
- `openpyxl`、`python-docx`
- Windows + Word COM（仅 PDF 渲染检查需要）

## 已知边界

- 底稿 `记录底稿.docx` / `报告底稿.docx` 随技能附带；换模板需重新核对网格列映射。
- 台账「设计要求」若异常（如 0.94 写成 94），`design_pct()` 会归一到百分数。
- 盒重表来自 Excel 内嵌数组常量；换项目击实报告需同步换盒重来源。
