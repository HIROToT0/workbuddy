---
name: pdf-sm3-fingerprint
description: |
  批量计算PDF文件的SM3数字指纹（哈希值），并写入Excel模板。
  SM3是中国国家密码管理局发布的密码杂凑算法，输出64位小写十六进制字符串。
  触发场景：
    - 计算PDF文件的SM3哈希/数字指纹/数字编码
    - 批量生成PDF数字指纹并填入Excel
    - PDF文件与Excel报告编号匹配并写入哈希值
    - 公路水运检测报告数字指纹计算
---

# PDF SM3数字指纹批量计算

## 快速使用

```bash
python scripts/calculate_sm3.py <PDF文件夹> <Excel文件> [选项]
```

### 基本示例

```bash
# 默认配置：列B=报告编号，列M=数字指纹，从第3行开始，仅填充空值
python scripts/calculate_sm3.py "C:\报告PDF" "C:\模板.xlsx"

# 自定义列映射
python scripts/calculate_sm3.py /path/to/pdfs /path/to/template.xlsx --report-col 2 --fingerprint-col 13

# 覆盖已有数据
python scripts/calculate_sm3.py /path/to/pdfs /path/to/template.xlsx --overwrite
```

## 参数说明

| 参数 | 默认值 | 说明 |
|------|--------|------|
| `pdf_folder` | 必填 | PDF文件夹路径 |
| `excel_path` | 必填 | Excel文件路径 |
| `--report-col` | 2 (列B) | 报告编号所在列号 |
| `--fingerprint-col` | 13 (列M) | 数字指纹写入列号 |
| `--start-row` | 3 | 数据起始行（跳过标题和表头） |
| `--overwrite` | false | 是否覆盖已有数据 |
| `--sheet` | 活动工作表 | 指定工作表名称 |

## 匹配逻辑

- PDF文件名（去掉`.pdf`扩展名）作为报告编号
- 与Excel中`--report-col`列的值进行匹配
- 匹配成功后，将SM3哈希值写入`--fingerprint-col`列

## SM3算法说明

- 使用Python `hashlib.new('sm3')` 实现
- 对PDF文件**二进制内容**计算哈希（不是文件名）
- 输出：64位小写十六进制字符串（如 `a1b2c3d4...`）
- 分块读取（8KB），支持大文件

## 依赖

- Python 3.8+
- openpyxl（`pip install openpyxl`）

## 输出示例

```
找到 5806 个PDF文件
工作表: 报告台账
Excel中找到 5961 个报告编号
进度: 100/5806
...
处理完成:
  成功更新: 5803
  未找到匹配: 3
  跳过(已有): 0
  计算错误: 0
```

## 注意事项

1. 仅填充空值（默认模式），已有数据不会被覆盖
2. 未匹配的PDF文件（Excel中无对应报告编号）会被跳过
3. Excel中无对应PDF的行保持为空
4. 文件名必须与Excel中的报告编号完全一致（区分大小写）