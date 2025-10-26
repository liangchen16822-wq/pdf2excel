#!/usr/bin/env python3
"""
PDF表格提取工具
从PDF文件中提取所有表格并导出为单个Excel文件
"""

import os
import sys
import re
import pdfplumber
import pandas as pd
from pathlib import Path


def clean_text(text):
    """
    清理文本中的所有空格
    
    Args:
        text: 输入文本
        
    Returns:
        str: 清理后的文本（删除所有空格）
    """
    if text is None or not isinstance(text, str):
        return text
    
    # 删除所有空格（包括普通空格、制表符、换行符等所有空白字符）
    text = re.sub(r'\s+', '', text)
    
    return text


def extract_tables_from_pdf(pdf_path):
    """
    从PDF文件中提取所有表格
    
    Args:
        pdf_path: PDF文件路径
        
    Returns:
        list: 包含所有提取的表格数据（DataFrame格式）
    """
    tables = []
    
    try:
        with pdfplumber.open(pdf_path) as pdf:
            print(f"正在处理: {pdf_path}")
            print(f"总页数: {len(pdf.pages)}")
            
            for page_num, page in enumerate(pdf.pages, 1):
                print(f"扫描第 {page_num} 页...")
                
                # 提取该页的所有表格
                page_tables = page.extract_tables()
                
                if page_tables:
                    print(f"  - 在第 {page_num} 页找到 {len(page_tables)} 个表格")
                    
                    for table_num, table in enumerate(page_tables, 1):
                        if table and len(table) > 0:
                            # 将表格转换为DataFrame
                            # 第一行作为表头
                            if len(table) > 1:
                                df = pd.DataFrame(table[1:], columns=table[0])
                            else:
                                df = pd.DataFrame(table)
                            
                            # 先清理列名，确保列名不为空且不重复
                            cleaned_columns = []
                            column_count = {}
                            for i, col in enumerate(df.columns):
                                cleaned_col = clean_text(col) if col is not None else ""
                                # 如果清理后列名为空，给一个默认名称
                                if not cleaned_col or cleaned_col == "":
                                    cleaned_col = f"列{i+1}"
                                
                                # 处理重复列名
                                if cleaned_col in column_count:
                                    column_count[cleaned_col] += 1
                                    cleaned_col = f"{cleaned_col}_{column_count[cleaned_col]}"
                                else:
                                    column_count[cleaned_col] = 0
                                
                                cleaned_columns.append(cleaned_col)
                            df.columns = cleaned_columns
                            
                            # 清理文本：去除所有空格
                            # 对所有列的单元格内容应用清理函数
                            for col in df.columns:
                                df[col] = df[col].apply(clean_text)
                            
                            # 清理数据：移除完全为空的行和列
                            df = df.dropna(how='all', axis=0)  # 删除全空行
                            df = df.dropna(how='all', axis=1)  # 删除全空列
                            
                            # 添加元数据信息
                            df.insert(0, '来源页码', page_num)
                            df.insert(1, '表格编号', table_num)
                            
                            tables.append(df)
                            print(f"    表格 {table_num}: {df.shape[0]} 行 x {df.shape[1]} 列")
                
    except Exception as e:
        print(f"处理 {pdf_path} 时出错: {str(e)}")
        
    return tables


def process_pdf_folder(pdf_folder, output_folder):
    """
    处理文件夹中的所有PDF文件，每个PDF生成一个对应的Excel文件
    
    Args:
        pdf_folder: 包含PDF文件的文件夹路径
        output_folder: 输出Excel文件的文件夹路径
    """
    pdf_folder = Path(pdf_folder)
    output_folder = Path(output_folder)
    
    # 确保输出文件夹存在
    output_folder.mkdir(parents=True, exist_ok=True)
    
    # 获取所有PDF文件
    pdf_files = list(pdf_folder.glob("*.pdf"))
    
    if not pdf_files:
        print(f"在 {pdf_folder} 中未找到PDF文件")
        return
    
    print(f"找到 {len(pdf_files)} 个PDF文件\n")
    
    success_count = 0
    fail_count = 0
    
    # 处理每个PDF文件
    for pdf_file in sorted(pdf_files):
        print("=" * 60)
        tables = extract_tables_from_pdf(pdf_file)
        
        if tables:
            # 生成输出文件名（与PDF同名，扩展名改为.xlsx）
            output_file = output_folder / f"{pdf_file.stem}.xlsx"
            
            print(f"\n提取到 {len(tables)} 个表格，正在导出到 {output_file.name}...")
            
            try:
                # 将所有表格按顺序垂直堆叠到一个DataFrame
                all_rows = []
                
                for df in tables:
                    # 移除元数据列，只保留实际数据
                    df_clean = df.copy()
                    
                    # 保存页码和表格编号信息
                    if '来源页码' in df_clean.columns and len(df_clean) > 0:
                        page_num = df_clean['来源页码'].iloc[0]
                        df_clean = df_clean.drop(columns=['来源页码'])
                    else:
                        page_num = ''
                    
                    if '表格编号' in df_clean.columns and len(df_clean) > 0:
                        table_num = df_clean['表格编号'].iloc[0]
                        df_clean = df_clean.drop(columns=['表格编号'])
                    else:
                        table_num = ''
                    
                    # 将该表格的所有行添加到列表
                    for idx, row in df_clean.iterrows():
                        row_dict = row.to_dict()
                        # 添加来源信息作为前两列
                        row_dict = {'页码': page_num, '表序': table_num, **row_dict}
                        all_rows.append(row_dict)
                
                # 创建最终的DataFrame
                if not all_rows:
                    print(f"✗ 没有数据可导出，跳过 {output_file.name}")
                    fail_count += 1
                    continue
                
                combined_df = pd.DataFrame(all_rows)
                
                # 确保列名都是字符串类型
                combined_df.columns = [str(col) if col is not None else f"列{i+1}" 
                                      for i, col in enumerate(combined_df.columns)]
                
                # 写入Excel
                with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
                    combined_df.to_excel(writer, sheet_name="所有表格", index=False)
                
                print(f"✓ 成功导出: {output_file.name}")
                print(f"  总行数: {len(combined_df)}")
                print(f"  总列数: {len(combined_df.columns)}")
                success_count += 1
                
            except Exception as e:
                print(f"✗ 导出 {output_file.name} 时出错: {str(e)}")
                import traceback
                print(f"  详细错误: {traceback.format_exc()}")
                fail_count += 1
        else:
            print(f"✗ 未从 {pdf_file.name} 中提取到任何表格")
            fail_count += 1
        
        print()
    
    # 打印总结
    print("=" * 60)
    print(f"处理完成！")
    print(f"  成功: {success_count} 个文件")
    print(f"  失败: {fail_count} 个文件")
    print(f"  输出目录: {output_folder}")
    print("=" * 60)


def main():
    # 配置路径
    script_dir = Path(__file__).parent
    pdf_folder = script_dir / "pdf"
    output_folder = script_dir / "excel_output"
    
    print("=" * 60)
    print("PDF表格提取工具")
    print("=" * 60)
    print(f"PDF文件夹: {pdf_folder}")
    print(f"输出文件夹: {output_folder}")
    print("=" * 60)
    print()
    
    # 检查文件夹是否存在
    if not pdf_folder.exists():
        print(f"错误: 文件夹 {pdf_folder} 不存在")
        sys.exit(1)
    
    # 处理PDF文件
    process_pdf_folder(pdf_folder, output_folder)


if __name__ == "__main__":
    main()

