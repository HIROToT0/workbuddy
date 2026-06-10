#!/usr/bin/env python3
"""
PDF SM3数字指纹批量计算工具

功能：批量计算PDF文件的SM3哈希值，并写入Excel模板
支持：自定义列映射、数据起始行、覆盖策略等
"""

import os
import sys
import io
import hashlib
import argparse
import openpyxl
from pathlib import Path

# 设置标准输出编码
if sys.platform == 'win32':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')


def calculate_sm3(file_path):
    """计算文件的SM3哈希值（小写十六进制）"""
    try:
        with open(file_path, 'rb') as f:
            hash_obj = hashlib.new('sm3')
            chunk_size = 8192
            while chunk := f.read(chunk_size):
                hash_obj.update(chunk)
            return hash_obj.hexdigest().lower()
    except Exception as e:
        print(f"计算SM3失败 {file_path}: {e}", file=sys.stderr)
        return None


def process_pdf_folder(pdf_folder, excel_path, report_col=2, fingerprint_col=13,
                       start_row=3, overwrite=False, sheet_name=None):
    """
    处理PDF文件夹并更新Excel

    Args:
        pdf_folder: PDF文件夹路径
        excel_path: Excel文件路径
        report_col: 报告编号所在列号（默认2=列B）
        fingerprint_col: 数字指纹写入列号（默认13=列M）
        start_row: 数据起始行号（默认3，跳过标题和表头）
        overwrite: 是否覆盖已有数据
        sheet_name: 工作表名称（默认使用活动工作表）

    Returns:
        dict: 处理结果统计
    """
    # 检查路径
    if not os.path.exists(pdf_folder):
        raise FileNotFoundError(f"PDF文件夹不存在: {pdf_folder}")
    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"Excel文件不存在: {excel_path}")

    # 获取PDF文件列表
    pdf_files = []
    for file in os.listdir(pdf_folder):
        if file.lower().endswith('.pdf'):
            pdf_files.append(os.path.join(pdf_folder, file))

    print(f"找到 {len(pdf_files)} 个PDF文件")
    if not pdf_files:
        return {"error": "没有找到PDF文件"}

    # 打开Excel
    wb = openpyxl.load_workbook(excel_path)
    sheet = wb[sheet_name] if sheet_name else wb.active
    print(f"工作表: {sheet.title}")

    # 构建报告编号 -> 行号映射
    report_to_row = {}
    for row in range(start_row, sheet.max_row + 1):
        report_id = sheet.cell(row=row, column=report_col).value
        if report_id:
            report_to_row[str(report_id).strip()] = row

    print(f"Excel中找到 {len(report_to_row)} 个报告编号")

    # 统计
    stats = {"updated": 0, "not_found": 0, "skipped": 0, "error": 0}

    # 处理每个PDF
    for i, pdf_path in enumerate(pdf_files, 1):
        pdf_filename = os.path.basename(pdf_path)
        report_id = os.path.splitext(pdf_filename)[0]

        if i % 100 == 0 or i == len(pdf_files):
            print(f"进度: {i}/{len(pdf_files)}")

        # 匹配检查
        if report_id not in report_to_row:
            stats["not_found"] += 1
            continue

        row = report_to_row[report_id]

        # 覆盖策略
        if not overwrite:
            existing = sheet.cell(row=row, column=fingerprint_col).value
            if existing:
                stats["skipped"] += 1
                continue

        # 计算SM3
        sm3_hash = calculate_sm3(pdf_path)
        if not sm3_hash:
            stats["error"] += 1
            continue

        # 写入
        sheet.cell(row=row, column=fingerprint_col, value=sm3_hash)
        stats["updated"] += 1

    # 保存
    wb.save(excel_path)
    print(f"\n处理完成:")
    print(f"  成功更新: {stats['updated']}")
    print(f"  未找到匹配: {stats['not_found']}")
    print(f"  跳过(已有): {stats['skipped']}")
    print(f"  计算错误: {stats['error']}")

    return stats


def main():
    parser = argparse.ArgumentParser(
        description="PDF SM3数字指纹批量计算工具",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python calculate_sm3.py /path/to/pdfs /path/to/template.xlsx
  python calculate_sm3.py /path/to/pdfs /path/to/template.xlsx --report-col 2 --fingerprint-col 13 --start-row 3 --overwrite
        """
    )
    parser.add_argument("pdf_folder", help="PDF文件夹路径")
    parser.add_argument("excel_path", help="Excel文件路径")
    parser.add_argument("--report-col", type=int, default=2,
                        help="报告编号所在列号（默认2=列B）")
    parser.add_argument("--fingerprint-col", type=int, default=13,
                        help="数字指纹写入列号（默认13=列M）")
    parser.add_argument("--start-row", type=int, default=3,
                        help="数据起始行号（默认3）")
    parser.add_argument("--overwrite", action="store_true",
                        help="覆盖已有数据（默认仅填充空值）")
    parser.add_argument("--sheet", default=None,
                        help="工作表名称（默认使用活动工作表）")

    args = parser.parse_args()

    try:
        process_pdf_folder(
            pdf_folder=args.pdf_folder,
            excel_path=args.excel_path,
            report_col=args.report_col,
            fingerprint_col=args.fingerprint_col,
            start_row=args.start_row,
            overwrite=args.overwrite,
            sheet_name=args.sheet
        )
    except Exception as e:
        print(f"错误: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()