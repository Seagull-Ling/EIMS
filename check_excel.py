# -*- coding: utf-8 -*-
"""
检查Excel文件结构
"""
import sys
import io

# 设置标准输出编码为UTF-8
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

import os
from openpyxl import load_workbook

def check_excel_structure():
    """检查Excel文件结构"""
    excel_path = os.path.join(os.path.dirname(__file__), 'data', 'eims_data.xlsx')
    
    print(f"检查Excel文件: {excel_path}")
    print(f"文件是否存在: {os.path.exists(excel_path)}")
    
    if not os.path.exists(excel_path):
        print("Excel文件不存在！")
        return
    
    try:
        wb = load_workbook(excel_path)
        print(f"\n工作表列表: {wb.sheetnames}")
        
        # 检查myUser表
        print("\n========== 检查myUser表 ==========")
        if 'myUser' in wb.sheetnames:
            ws = wb['myUser']
            print(f"最大行: {ws.max_row}")
            print(f"最大列: {ws.max_column}")
            
            print("\n第1行（表头）:")
            for cell in ws[1]:
                print(f"  列{cell.column}: {cell.value}")
            
            print("\n第2行:")
            if ws.max_row >= 2:
                for cell in ws[2]:
                    print(f"  列{cell.column}: {cell.value}")
            
            print("\n第3行:")
            if ws.max_row >= 3:
                for cell in ws[3]:
                    print(f"  列{cell.column}: {cell.value}")
        else:
            print("myUser表不存在！")
        
        # 检查patient表
        print("\n========== 检查patient表 ==========")
        if 'patient' in wb.sheetnames:
            ws = wb['patient']
            print(f"最大行: {ws.max_row}")
            print(f"最大列: {ws.max_column}")
            
            print("\n第1行（表头）:")
            for cell in ws[1]:
                print(f"  列{cell.column}: {cell.value}")
            
            print("\n第2行:")
            if ws.max_row >= 2:
                for cell in ws[2]:
                    print(f"  列{cell.column}: {cell.value}")
        else:
            print("patient表不存在！")
        
        wb.close()
        
    except Exception as e:
        print(f"读取Excel文件失败: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    check_excel_structure()
