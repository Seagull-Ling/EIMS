# -*- coding: utf-8 -*-
"""
@Time: 2022/4/27 20:08 
@Author: Marigold
@Version: 0.0.1
@Description：Excel数据操作类，替代原来的SQLServer连接
@WeChat Account: Marigold
"""
import os
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter


class ExcelDB(object):
    def __init__(self, as_dict=True):
        super(ExcelDB, self).__init__()
        self.as_dict = as_dict
        self.excel_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'eims_data.xlsx')
        self._header_row_idx = 1  # 默认表头在第1行
        
        # 确保数据目录存在
        data_dir = os.path.dirname(self.excel_path)
        if not os.path.exists(data_dir):
            os.makedirs(data_dir)
        
        # 确保Excel文件存在
        if not os.path.exists(self.excel_path):
            self._init_excel_file()
    
    def _init_excel_file(self):
        """初始化Excel文件，创建必要的工作表"""
        wb = Workbook()
        
        # 创建用户表
        ws_user = wb.active
        ws_user.title = 'myUser'
        ws_user.append(['user_id', 'username', 'password', 'is_deleted'])
        ws_user.append([1, 'admin', '123456', 0])
        
        # 创建医院表
        ws_hospital = wb.create_sheet('hospital')
        ws_hospital.append(['hospital_id', 'hospital_name', 'hospital_address', 'hospital_tel', 'is_deleted'])
        ws_hospital.append([1, '武汉市第一医院', '武汉市江汉区', '027-12345678', 0])
        ws_hospital.append([2, '武汉市中心医院', '武汉市江岸区', '027-87654321', 0])
        ws_hospital.append([3, '武汉市第三医院', '武汉市武昌区', '027-11111111', 0])
        
        # 创建工作人员表
        ws_worker = wb.create_sheet('worker')
        ws_worker.append(['worker_id', 'worker_name', 'worker_position', 'worker_tel', 'hospital_id', 'is_deleted'])
        ws_worker.append([1, '张医生', '主任医师', '13800138001', 1, 0])
        ws_worker.append([2, '李医生', '副主任医师', '13800138002', 1, 0])
        ws_worker.append([3, '王医生', '主治医师', '13800138003', 2, 0])
        
        # 创建医疗物资表
        ws_medical = wb.create_sheet('medical_supplies')
        ws_medical.append(['medical_supplies_id', 'supplies_name', 'supplies_type', 'supplies_quantity', 'hospital_id', 'is_deleted'])
        ws_medical.append([1, '口罩', '防护用品', 10000, 1, 0])
        ws_medical.append([2, '防护服', '防护用品', 5000, 1, 0])
        ws_medical.append([3, '呼吸机', '医疗设备', 100, 2, 0])
        
        # 创建病例表
        ws_patient = wb.create_sheet('patient')
        ws_patient.append(['patient_id', 'patient_name', 'patient_tel', 'patient_birth', 'patient_place', 
                           'is_enter', 'diagnosis', 'level', 'admission_time', 'confirmed_time', 
                           'is_recovery', 'hospital_id', 'worker_id', 'medical_supplies_id', 'is_deleted'])
        
        # 保存文件
        wb.save(self.excel_path)
    
    def _get_worksheet(self, table_name):
        """获取指定工作表（忽略大小写）"""
        wb = load_workbook(self.excel_path)
        
        # 忽略大小写查找工作表
        target_name = table_name.lower()
        for sheet_name in wb.sheetnames:
            if sheet_name.lower() == target_name:
                return wb, wb[sheet_name]
        
        raise Exception(f"工作表 {table_name} 不存在")
    
    def _get_headers(self, ws):
        """获取表头（智能查找表头行）"""
        # 首先检查第1行是否是表头
        headers = []
        for cell in ws[1]:
            headers.append(cell.value)
        
        # 检查第1行是否包含有效的表头关键字
        valid_keywords = ['user_id', 'patient_id', 'hospital_id', 'worker_id', 'medical_supplies_id']
        has_valid_header = False
        for header in headers:
            if header in valid_keywords:
                has_valid_header = True
                break
        
        if has_valid_header:
            return headers
        
        # 如果第1行不是表头，查找包含有效表头的行
        for row_idx in range(2, min(ws.max_row + 1, 10)):  # 只检查前10行
            row_headers = []
            for cell in ws[row_idx]:
                row_headers.append(cell.value)
            
            # 检查这一行是否包含有效的表头关键字
            for header in row_headers:
                if header in valid_keywords:
                    # 记录表头行索引
                    self._header_row_idx = row_idx
                    return row_headers
        
        # 如果找不到有效的表头，返回第1行
        return headers
    
    def _row_to_dict(self, row, headers):
        """将行数据转换为字典"""
        return {headers[i]: row[i] for i in range(len(headers))}
    
    def ExecQuery(self, sql, args=(), restype="all"):
        """
        执行查询语句
        支持简单的SELECT查询，格式如：
        - SELECT * FROM table_name
        - SELECT * FROM table_name WHERE condition
        - SELECT * FROM table_name WHERE field=%s
        """
        # 解析SQL语句
        sql = sql.strip().lower()
        
        # 解析表名
        if 'from' in sql:
            from_index = sql.find('from')
            # 找表名（从from后面的第一个单词）
            after_from = sql[from_index + 4:].strip()
            # 处理可能的WHERE子句
            if 'where' in after_from:
                where_index = after_from.find('where')
                table_name = after_from[:where_index].strip()
            else:
                # 处理可能的JOIN子句
                if 'join' in after_from:
                    # 简单处理，取第一个表名
                    table_name = after_from.split()[0].strip()
                else:
                    table_name = after_from.split()[0].strip()
            
            # 移除可能的引号
            table_name = table_name.replace("'", "").replace('"', '')
            
            # 解析查询条件
            conditions = {}
            if 'where' in sql:
                where_part = sql[sql.find('where') + 5:].strip()
                
                # 处理多个条件
                if 'and' in where_part:
                    condition_parts = where_part.split('and')
                else:
                    condition_parts = [where_part]
                
                # 使用单独的计数器跟踪占位符位置
                arg_index = 0
                
                for part in condition_parts:
                    part = part.strip()
                    if '=' in part:
                        eq_index = part.find('=')
                        field = part[:eq_index].strip()
                        value = part[eq_index + 1:].strip()
                        
                        # 处理占位符
                        if '%s' in value or '?' in value:
                            if arg_index < len(args):
                                value = args[arg_index]
                                arg_index += 1
                        else:
                            # 移除引号
                            value = value.replace("'", "").replace('"', '')
                            # 尝试转换为数字
                            try:
                                if value.isdigit():
                                    value = int(value)
                                else:
                                    # 尝试浮点数
                                    value = float(value)
                            except:
                                pass
                        
                        conditions[field] = value
            
            # 获取工作表
            try:
                wb, ws = self._get_worksheet(table_name)
            except:
                # 尝试处理JOIN的情况，这里简化处理，只查询patient表
                wb, ws = self._get_worksheet('patient')
                # 如果是JOIN查询，需要特殊处理
                if 'join' in sql.lower():
                    return self._handle_join_query(sql, args, restype)
            
            # 获取表头
            headers = self._get_headers(ws)
            
            # 查询数据（从表头行的下一行开始）
            results = []
            start_row = self._header_row_idx + 1
            for row_idx in range(start_row, ws.max_row + 1):
                row_data = [cell.value for cell in ws[row_idx]]
                
                # 检查条件
                match = True
                for field, value in conditions.items():
                    # 处理is_deleted字段
                    if field == 'is_deleted':
                        # 检查行数据中是否有is_deleted字段
                        if 'is_deleted' in headers:
                            is_deleted_index = headers.index('is_deleted')
                            if row_data[is_deleted_index] != value:
                                match = False
                                break
                        continue
                    
                    # 处理其他字段
                    if field in headers:
                        field_index = headers.index(field)
                        # 处理字符串匹配，忽略大小写
                        if isinstance(row_data[field_index], str) and isinstance(value, str):
                            if row_data[field_index].lower() != value.lower():
                                match = False
                                break
                        else:
                            if row_data[field_index] != value:
                                match = False
                                break
                
                if match:
                    if self.as_dict:
                        results.append(self._row_to_dict(row_data, headers))
                    else:
                        results.append(row_data)
            
            wb.close()
            
            # 根据restype返回结果
            if restype == "one":
                return results[0] if results else None
            elif isinstance(restype, int):
                return results[:int(restype)]
            else:
                return results
        
        return []
    
    def _handle_join_query(self, sql, args, restype):
        """处理JOIN查询，这里简化处理"""
        # 这里我们简化处理，只处理patient表与其他表的JOIN
        # 实际项目中可能需要更复杂的处理
        
        # 获取patient表数据
        wb_patient, ws_patient = self._get_worksheet('patient')
        headers_patient = self._get_headers(ws_patient)
        
        # 获取其他表数据
        wb_hospital, ws_hospital = self._get_worksheet('hospital')
        headers_hospital = self._get_headers(ws_hospital)
        
        wb_worker, ws_worker = self._get_worksheet('worker')
        headers_worker = self._get_headers(ws_worker)
        
        # 构建结果
        results = []
        
        for row_idx in range(2, ws_patient.max_row + 1):
            row_patient = [cell.value for cell in ws_patient[row_idx]]
            
            # 检查is_deleted
            if 'is_deleted' in headers_patient:
                is_deleted_index = headers_patient.index('is_deleted')
                if row_patient[is_deleted_index] == 1:
                    continue
            
            # 获取hospital信息
            hospital_id_index = headers_patient.index('hospital_id')
            hospital_id = row_patient[hospital_id_index]
            hospital_name = ""
            
            for h_row_idx in range(2, ws_hospital.max_row + 1):
                h_row = [cell.value for cell in ws_hospital[h_row_idx]]
                h_id_index = headers_hospital.index('hospital_id')
                if h_row[h_id_index] == hospital_id:
                    h_name_index = headers_hospital.index('hospital_name')
                    hospital_name = h_row[h_name_index]
                    break
            
            # 获取worker信息
            worker_id_index = headers_patient.index('worker_id')
            worker_id = row_patient[worker_id_index]
            worker_name = ""
            
            for w_row_idx in range(2, ws_worker.max_row + 1):
                w_row = [cell.value for cell in ws_worker[w_row_idx]]
                w_id_index = headers_worker.index('worker_id')
                if w_row[w_id_index] == worker_id:
                    w_name_index = headers_worker.index('worker_name')
                    worker_name = w_row[w_name_index]
                    break
            
            # 构建结果行
            # 根据查询需要的字段：patient_id, patient_name, patient_place, patient_tel, is_enter, diagnosis, hospital_name, worker_name
            result_row = [
                row_patient[headers_patient.index('patient_id')],
                row_patient[headers_patient.index('patient_name')],
                row_patient[headers_patient.index('patient_place')],
                row_patient[headers_patient.index('patient_tel')],
                row_patient[headers_patient.index('is_enter')],
                row_patient[headers_patient.index('diagnosis')],
                hospital_name,
                worker_name
            ]
            
            results.append(result_row)
        
        wb_patient.close()
        wb_hospital.close()
        wb_worker.close()
        
        # 检查是否有查询条件
        sql_lower = sql.lower()
        if 'where' in sql_lower:
            # 解析条件
            where_part = sql_lower[sql_lower.find('where') + 5:].strip()
            conditions = {}
            
            if '=' in where_part:
                eq_index = where_part.find('=')
                field = where_part[:eq_index].strip()
                value = where_part[eq_index + 1:].strip()
                
                # 处理占位符
                if '%s' in value and len(args) > 0:
                    value = args[0]
                else:
                    # 移除引号
                    value = value.replace("'", "").replace('"', '')
                    # 尝试转换为数字
                    try:
                        if value.isdigit():
                            value = int(value)
                        else:
                            value = float(value)
                    except:
                        pass
                
                # 过滤结果
                filtered_results = []
                for row in results:
                    # 根据字段名匹配
                    if 'patient_id' in field:
                        if row[0] == value:
                            filtered_results.append(row)
                    elif 'patient_name' in field:
                        if str(row[1]).lower() == str(value).lower():
                            filtered_results.append(row)
                    else:
                        # 默认添加
                        filtered_results.append(row)
                
                results = filtered_results
        
        # 根据restype返回结果
        if restype == "one":
            return results[0] if results else None
        elif isinstance(restype, int):
            return results[:int(restype)]
        else:
            return results
    
    def ExecNonQuery(self, sql, args=()):
        """
        执行非查询语句（INSERT, UPDATE, DELETE）
        """
        sql = sql.strip().lower()
        
        # 处理INSERT语句
        if sql.startswith('insert'):
            self._handle_insert(sql, args)
        
        # 处理UPDATE语句
        elif sql.startswith('update'):
            self._handle_update(sql, args)
        
        # 处理DELETE语句（这里我们使用软删除，即更新is_deleted字段）
        elif sql.startswith('delete'):
            self._handle_delete(sql, args)
    
    def _handle_insert(self, sql, args):
        """处理INSERT语句"""
        # 解析表名
        if 'into' in sql:
            into_index = sql.find('into')
            values_index = sql.find('values')
            
            if values_index > into_index:
                table_name = sql[into_index + 4:values_index].strip()
                # 移除可能的括号
                table_name = table_name.split('(')[0].strip()
                
                # 获取工作表
                wb, ws = self._get_worksheet(table_name)
                
                # 获取表头
                headers = self._get_headers(ws)
                
                # 解析values部分
                values_part = sql[values_index + 6:].strip()
                # 移除括号
                values_part = values_part[1:-1] if values_part.startswith('(') and values_part.endswith(')') else values_part
                
                # 分割值
                values = []
                if args and len(args) > 0:
                    # 使用参数
                    values = list(args)
                else:
                    # 从SQL中解析
                    value_parts = values_part.split(',')
                    for part in value_parts:
                        part = part.strip()
                        # 处理N'...'格式的字符串
                        if part.startswith("n'"):
                            part = part[2:-1] if part.endswith("'") else part[2:]
                        elif part.startswith("'"):
                            part = part[1:-1] if part.endswith("'") else part[1:]
                        
                        # 尝试转换为数字
                        try:
                            if part.isdigit():
                                part = int(part)
                            else:
                                part = float(part)
                        except:
                            pass
                        
                        values.append(part)
                
                # 确保值的数量与表头匹配（排除is_deleted，如果是默认0）
                # 注意：INSERT语句可能不包含is_deleted字段，我们需要处理
                if 'is_deleted' in headers and len(values) < len(headers):
                    # 检查最后一个字段是否是is_deleted
                    last_field = headers[-1]
                    if last_field == 'is_deleted' and len(values) == len(headers) - 1:
                        values.append(0)  # 默认is_deleted为0
                
                # 添加新行
                ws.append(values)
                
                # 保存文件
                wb.save(self.excel_path)
                wb.close()
    
    def _handle_update(self, sql, args):
        """处理UPDATE语句"""
        # 解析表名
        if 'set' in sql and 'where' in sql:
            set_index = sql.find('set')
            where_index = sql.find('where')
            
            table_name = sql[6:set_index].strip()
            
            # 获取工作表
            wb, ws = self._get_worksheet(table_name)
            
            # 获取表头
            headers = self._get_headers(ws)
            
            # 解析SET部分
            set_part = sql[set_index + 3:where_index].strip()
            # 解析多个SET字段
            set_fields = {}
            
            # 处理带格式的SET部分，如：field=N'value', field2=123
            # 这里简化处理，假设参数已经通过args传递
            if args and len(args) > 0:
                # 从SET部分提取字段名
                set_parts = set_part.split(',')
                arg_index = 0
                
                for part in set_parts:
                    part = part.strip()
                    if '=' in part:
                        eq_index = part.find('=')
                        field = part[:eq_index].strip()
                        
                        # 检查是否是占位符
                        value_part = part[eq_index + 1:].strip()
                        if '%s' in value_part or '?' in value_part:
                            if arg_index < len(args):
                                set_fields[field] = args[arg_index]
                                arg_index += 1
                        else:
                            # 直接解析值
                            # 处理N'...'格式
                            if value_part.startswith("n'"):
                                value = value_part[2:-1] if value_part.endswith("'") else value_part[2:]
                            elif value_part.startswith("'"):
                                value = value_part[1:-1] if value_part.endswith("'") else value_part[1:]
                            else:
                                # 尝试转换为数字
                                try:
                                    if value_part.isdigit():
                                        value = int(value_part)
                                    else:
                                        value = float(value_part)
                                except:
                                    value = value_part
                            
                            set_fields[field] = value
            else:
                # 没有参数，直接解析
                set_parts = set_part.split(',')
                for part in set_parts:
                    part = part.strip()
                    if '=' in part:
                        eq_index = part.find('=')
                        field = part[:eq_index].strip()
                        value = part[eq_index + 1:].strip()
                        
                        # 处理N'...'格式
                        if value.startswith("n'"):
                            value = value[2:-1] if value.endswith("'") else value[2:]
                        elif value.startswith("'"):
                            value = value[1:-1] if value.endswith("'") else value[1:]
                        else:
                            # 尝试转换为数字
                            try:
                                if value.isdigit():
                                    value = int(value)
                                else:
                                    value = float(value)
                            except:
                                pass
                        
                        set_fields[field] = value
            
            # 解析WHERE部分
            where_part = sql[where_index + 5:].strip()
            conditions = {}
            
            # 处理参数化的WHERE条件
            if args and len(args) > 0:
                # 从WHERE部分提取字段名
                where_parts = where_part.split('and') if 'and' in where_part else [where_part]
                arg_index = len(set_fields)  # SET部分已经使用了一些参数
                
                for part in where_parts:
                    part = part.strip()
                    if '=' in part:
                        eq_index = part.find('=')
                        field = part[:eq_index].strip()
                        value_part = part[eq_index + 1:].strip()
                        
                        # 检查是否是占位符
                        if '%s' in value_part or '?' in value_part:
                            if arg_index < len(args):
                                conditions[field] = args[arg_index]
                                arg_index += 1
                        else:
                            # 直接解析值
                            if value_part.startswith("'"):
                                value = value_part[1:-1] if value_part.endswith("'") else value_part[1:]
                            else:
                                try:
                                    if value_part.isdigit():
                                        value = int(value_part)
                                    else:
                                        value = float(value_part)
                                except:
                                    value = value_part
                            
                            conditions[field] = value
            else:
                # 没有参数，直接解析
                where_parts = where_part.split('and') if 'and' in where_part else [where_part]
                for part in where_parts:
                    part = part.strip()
                    if '=' in part:
                        eq_index = part.find('=')
                        field = part[:eq_index].strip()
                        value = part[eq_index + 1:].strip()
                        
                        if value.startswith("'"):
                            value = value[1:-1] if value.endswith("'") else value[1:]
                        else:
                            try:
                                if value.isdigit():
                                    value = int(value)
                                else:
                                    value = float(value)
                            except:
                                pass
                        
                        conditions[field] = value
            
            # 更新匹配的行
            for row_idx in range(2, ws.max_row + 1):
                row_data = [cell.value for cell in ws[row_idx]]
                
                # 检查条件
                match = True
                for field, value in conditions.items():
                    if field in headers:
                        field_index = headers.index(field)
                        if row_data[field_index] != value:
                            match = False
                            break
                
                if match:
                    # 更新字段
                    for field, value in set_fields.items():
                        if field in headers:
                            field_index = headers.index(field)
                            # 转换为列字母
                            col_letter = get_column_letter(field_index + 1)
                            ws[f"{col_letter}{row_idx}"] = value
            
            # 保存文件
            wb.save(self.excel_path)
            wb.close()
    
    def _handle_delete(self, sql, args):
        """处理DELETE语句（软删除）"""
        # 实际上我们的系统使用软删除，即更新is_deleted字段为1
        # 这里我们将DELETE转换为UPDATE is_deleted=1
        
        if 'where' in sql:
            from_index = sql.find('from')
            where_index = sql.find('where')
            
            if from_index > 0 and where_index > from_index:
                table_name = sql[from_index + 4:where_index].strip()
                
                # 构建UPDATE语句
                update_sql = f"UPDATE {table_name} SET is_deleted=1 {sql[where_index:]}"
                
                # 调用UPDATE处理
                self._handle_update(update_sql, args)
    
    def close(self):
        """关闭连接（Excel操作中不需要，保留接口兼容性）"""
        pass
