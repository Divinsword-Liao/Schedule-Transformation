#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import openpyxl
import json
import configparser
import os
import sys

def load_config(config_path="config.ini"):
    """读取 UTF-8 编码的配置文件"""
    config = configparser.ConfigParser()
    # 读取时指定编码，保证中文正确
    config.read(config_path, encoding='utf-8')
    return config['Settings']

def load_template(template_path):
    """加载 JSON 模板（UTF-8）"""
    with open(template_path, 'r', encoding='utf-8-sig') as f:
        return json.load(f)

def get_cell_value(cell):
    """获取单元格的值，为空返回空字符串"""
    return cell.value if cell.value is not None else ""

def parse_schedule(excel_path, target_row, col_start=4, col_end=43):
    """
    从指定行提取课程表，返回 schedule 字典（key: 星期0-4, value: 课程名列表）
    """
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active

    # 列映射：col -> (星期, 节次)
    col_map = {}
    day = 0
    period = 1
    for col in range(col_start, col_end+1):
        col_map[col] = (day, period)
        period += 1
        if period > 8:
            period = 1
            day += 1

    # 初始化周课表
    week_sched = {d: ["自习"] * 8 for d in range(5)}

    for col in range(col_start, col_end+1):
        cell = ws.cell(row=target_row, column=col)
        course = get_cell_value(cell)
        if not course:
            course = "自习"
        if col in col_map:
            d, p = col_map[col]
            if 0 <= d < 5 and 1 <= p <= 8:
                week_sched[d][p-1] = course

    # 构建 schedule 数组（插入“大课间”和晚自习）
    sched = {}
    for d in range(5):
        arr = week_sched[d]
        # 顺序：第1、2节，大课间，第3、4、5、6、7、8节，晚修1、晚修2
        entry = [
            arr[0], arr[1],
            "大课间",
            arr[2], arr[3], arr[4], arr[5], arr[6], arr[7],
            "自习", "自习"
        ]
        sched[str(d)] = entry
    sched["5"] = []
    sched["6"] = []
    return sched

def find_class_row(excel_path, target_class, start_row=6):
    """在 Excel 中查找目标班级所在的行（每两行一个班级）"""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active
    row = start_row
    while True:
        cell = ws.cell(row=row, column=1)  # A列
        class_name = get_cell_value(cell)
        if not class_name:
            break
        if class_name.strip() == target_class:
            return row
        row += 2
    return None

def main():
    # 读取配置
    try:
        settings = load_config("config.ini")
    except Exception as e:
        print(f"❌ 无法读取 config.ini: {e}")
        sys.exit(1)

    excel_dir = settings.get("ExcelDir", ".")
    excel_file_template = settings.get("ExcelFile", "2025-2026学年（下）学期高一课表（{week}）.xlsx")
    week = settings.get("Week", "18周")
    target_class = settings.get("Class", "高一(16)班")
    template_file = settings.get("TemplateFile", "template.json")
    output_dir = settings.get("OutputDir", excel_dir)
    class_row_str = settings.get("ClassRow", "")
    class_row = int(class_row_str) if class_row_str.isdigit() else None

    # 构建 Excel 完整路径（替换 {week}）
    excel_path = os.path.join(excel_dir, excel_file_template.replace("{week}", week))
    if not os.path.exists(excel_path):
        print(f"❌ Excel 文件不存在: {excel_path}")
        sys.exit(1)

    print(f"📂 Excel: {excel_path}")
    print(f"🏫 班级: {target_class}")

    # 确定目标行
    if class_row is not None:
        target_row = class_row
        print(f"🔢 使用指定的行号: {target_row}")
    else:
        target_row = find_class_row(excel_path, target_class)
        if target_row is None:
            print(f"❌ 未找到班级: {target_class}")
            sys.exit(1)
        print(f"🔍 自动匹配到行号: {target_row}")

    # 解析课表
    schedule = parse_schedule(excel_path, target_row)

    # 加载模板 JSON
    if not os.path.exists(template_file):
        print(f"❌ 模板文件不存在: {template_file}")
        sys.exit(1)
    result = load_template(template_file)
    result["schedule"] = schedule

    # 确保输出目录存在
    os.makedirs(output_dir, exist_ok=True)

    # 输出 JSON（UTF-8，缩进4）
    output_filename = f"新课表_{target_class}_{week}.json"
    output_path = os.path.join(output_dir, output_filename)
    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=4)

    print(f"✅ 生成成功: {output_path}")

if __name__ == "__main__":
    main()