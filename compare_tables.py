#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel-Word 表格数据核查工具

功能：对比 Excel（结果） 和 Word（备案专业数据源），找出所有不一致的地方
"""

import os
from docx import Document
import pandas as pd
from datetime import datetime

def read_word_table(file_path, table_index=0):
    """
    读取 Word 表格数据（备案专业表）
    
    参数:
        file_path: Word 文件路径
        table_index: 表格索引（如果有多个表格，默认读第一个）
    
    返回:
        DataFrame 格式的表格数据
    """
    print(f"正在读取 Word 文件: {file_path}...")
    
    doc = Document(file_path)
    
    if not doc.tables:
        raise ValueError("Word 文件中没有找到表格！")
    
    if table_index >= len(doc.tables):
        raise ValueError(f"表格索引 {table_index} 超出范围！文件中只有 {len(doc.tables)} 个表格。")
    
    table = doc.tables[table_index]
    
    # 提取表头
    headers = []
    for cell in table.rows[0].cells:
        headers.append(cell.text.strip())
    
    # 提取数据行
    data = []
    for row in table.rows[1:]:
        row_data = []
        for cell in row.cells:
            row_data.append(cell.text.strip())
        # 只有当行中至少有一个非空值时才添加
        if any(row_data):
            data.append(row_data)
    
    df = pd.DataFrame(data, columns=headers)
    print(f"✓ 成功读取 Word 表格，共 {len(df)} 行，{len(headers)} 列")
    print(f"  列名: {', '.join(headers)}")
    return df

def read_excel_table(file_path, sheet_name=0):
    """
    读取 Excel 表格数据（结果表）
    
    参数:
        file_path: Excel 文件路径
        sheet_name: 工作表名称或索引
    
    返回:
        DataFrame 格式的表格数据
    """
    print(f"正在读取 Excel 文件: {file_path}...")
    
    df = pd.read_excel(file_path, sheet_name=sheet_name)
    
    # 清理列名和数据中的空格
    df.columns = df.columns.str.strip()
    df = df.astype(str).apply(lambda x: x.str.strip())
    
    print(f"✓ 成功读取 Excel 表格，共 {len(df)} 行，{len(df.columns)} 列")
    print(f"  列名: {', '.join(df.columns)}")
    return df

def align_dataframes(df_word, df_excel):
    """
    确保两个 DataFrame 有相同的列
    
    参数:
        df_word: Word 数据框
        df_excel: Excel 数据框
    
    返回:
        对齐后的两个数据框
    """
    # 获取所有可能的列名
    all_columns = list(set(df_word.columns) | set(df_excel.columns))
    all_columns.sort()
    
    # 添加缺失的列（填充为空字符串）
    for col in all_columns:
        if col not in df_word.columns:
            df_word[col] = ""
        if col not in df_excel.columns:
            df_excel[col] = ""
    
    # 保证列顺序相同
    df_word = df_word[all_columns]
    df_excel = df_excel[all_columns]
    
    return df_word, df_excel

def compare_tables(df_word, df_excel, key_fields):
    """
    比对两个表格，找出所有不一致的地方
    
    参数:
        df_word: Word 数据框（数据源）
        df_excel: Excel 数据框（结果）
        key_fields: 用于匹配的关键字段列表
    
    返回:
        包含对比结果的列表
    """
    print("\n正在进行数据对比...")
    
    # 对齐列
    df_word, df_excel = align_dataframes(df_word, df_excel)
    
    # 创建关键字段的组合作为唯一标识
    df_word['_key'] = df_word[key_fields].apply(
        lambda x: '|'.join([str(v) for v in x]), axis=1
    )
    df_excel['_key'] = df_excel[key_fields].apply(
        lambda x: '|'.join([str(v) for v in x]), axis=1
    )
    
    differences = []
    
    # 检查 Excel 中的每一行是否与 Word 中的数据一致
    for idx, row_excel in df_excel.iterrows():
        key_value = row_excel['_key']
        
        # 在 Word 中查找对应的行
        matching_rows_word = df_word[df_word['_key'] == key_value]
        
        if matching_rows_word.empty:
            # 这一行在 Word 中不存在
            differences.append({
                '状态': 'Excel 中存在但 Word 中不存在',
                '关键字段': key_value,
                '字段': '整行',
                'Word 值': '找不到匹配的行',
                'Excel 值': 'N/A'
            })
        else:
            row_word = matching_rows_word.iloc[0]
            
            # 逐字段比对
            for col in df_excel.columns:
                if col != '_key':
                    word_val = str(row_word[col])
                    excel_val = str(row_excel[col])
                    
                    if word_val != excel_val:
                        differences.append({
                            '状态': '数据不一致',
                            '关键字段': key_value,
                            '字段': col,
                            'Word 值': word_val,
                            'Excel 值': excel_val
                        })
    
    # 检查 Word 中有但 Excel 中没有的行
    for idx, row_word in df_word.iterrows():
        key_value = row_word['_key']
        
        matching_rows_excel = df_excel[df_excel['_key'] == key_value]
        
        if matching_rows_excel.empty:
            differences.append({
                '状态': 'Word 中存在但 Excel 中不存在',
                '关键字段': key_value,
                '字段': '整行',
                'Word 值': 'N/A',
                'Excel 值': '找不到匹配的行'
            })
    
    return differences

def save_report(differences, output_file):
    """
    将对比结果保存到 Excel 文件
    
    参数:
        differences: 对比结果列表
        output_file: 输出文件路径
    """
    print(f"\n正在生成报告: {output_file}...")
    
    if not differences:
        print("✓ 太棒了！Excel 中的所有数据都与 Word 的数据源一致，没有发现不一致的地方。")
        # 创建一个空报告
        df_report = pd.DataFrame({
            '状态': ['无差异'],
            '关键字段': ['N/A'],
            '字段': ['N/A'],
            'Word 值': ['所有数据一致'],
            'Excel 值': ['所有数据一致']
        })
    else:
        df_report = pd.DataFrame(differences)
        print(f"✓ 发现 {len(differences)} 处不一致")
        
        # 统计
        print("\n对比结果统计：")
        print(f"  - Excel 中存在但 Word 中不存在: {len(df_report[df_report['状态'] == 'Excel 中存在但 Word 中不存在'])} 处")
        print(f"  - Word 中存在但 Excel 中不存在: {len(df_report[df_report['状态'] == 'Word 中存在但 Excel 中不存在'])} 处")
        print(f"  - 数据不一致: {len(df_report[df_report['状态'] == '数据不一致'])} 处")
    
    # 保存到 Excel
    df_report.to_excel(output_file, index=False, engine='openpyxl')
    
    # 美化 Excel 文件
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import PatternFill, Font, Alignment
        
        wb = load_workbook(output_file)
        ws = wb.active
        
        # 设置列宽
        ws.column_dimensions['A'].width = 20
        ws.column_dimensions['B'].width = 35
        ws.column_dimensions['C'].width = 15
        ws.column_dimensions['D'].width = 30
        ws.column_dimensions['E'].width = 30
        
        # 设置表头颜色
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        
        # 设置数据行
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                
                # 根据状态给行着色
                if cell.value == '数据不一致':
                    cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                elif cell.value == 'Excel 中存在但 Word 中不存在':
                    cell.fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
                elif cell.value == 'Word 中存在但 Excel 中不存在':
                    cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        
        wb.save(output_file)
    except:
        pass  # 如果美化失败，仍然保存文件
    
    print(f"✓ 报告已保存到: {output_file}")

def main():
    """
    主程序
    """
    print("="*60)
    print("  Excel-Word 数据核查工具")
    print("  Word（数据源） vs Excel（结果）")
    print("="*60)
    
    # 定义关键字段
    key_fields = ['年份', '学校名称', '专业名称', '专业代码', '学位授予门类', '修业年限']
    
    # 获取输入文件
    word_file = input("\n请输入 Word 文件名 (例如: word_data.docx): ").strip()
    if not os.path.exists(word_file):
        print(f"✗ 错误: 找不到文件 {word_file}")
        return
    
    excel_file = input("请输入 Excel 文件名 (例如: excel_result.xlsx): ").strip()
    if not os.path.exists(excel_file):
        print(f"✗ 错误: 找不到文件 {excel_file}")
        return
    
    output_file = input("请输入输出报告文件名 (例如: comparison_report.xlsx): ").strip()
    if not output_file.endswith(('.xlsx', '.xls')):
        output_file += '.xlsx'
    
    try:
        # 读取数据
        df_word = read_word_table(word_file)
        df_excel = read_excel_table(excel_file)
        
        # 验证关键字段
        missing_word = [f for f in key_fields if f not in df_word.columns]
        missing_excel = [f for f in key_fields if f not in df_excel.columns]
        
        if missing_word or missing_excel:
            print("\n✗ 错误: 找不到所有的关键字段")
            if missing_word:
                print(f"  Word 文件缺少: {', '.join(missing_word)}")
            if missing_excel:
                print(f"  Excel 文件缺少: {', '.join(missing_excel)}")
            print(f"\n需要的字段: {', '.join(key_fields)}")
            print(f"\nWord 有的字段: {', '.join(df_word.columns)}")
            print(f"Excel 有的字段: {', '.join(df_excel.columns)}")
            return
        
        # 比对数据
        differences = compare_tables(df_word, df_excel, key_fields)
        
        # 保存报告
        save_report(differences, output_file)
        
        print("\n" + "="*60)
        print("  核查完成！")
        print("="*60)
        
    except Exception as e:
        print(f"\n✗ 发生错误: {str(e)}")
        print("\n请检查:")
        print("1. 文件格式是否正确 (Word 必须是 .docx, Excel 必须是 .xlsx 或 .xls)")
        print("2. 表格第一行是否是列标题")
        print("3. 是否有你需要的所有关键字段:")
        print(f"   - {', '.join(key_fields)}")

if __name__ == "__main__":
    main()
