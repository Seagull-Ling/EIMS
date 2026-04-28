# -*- coding: utf-8 -*-
"""
@Time: 2022/4/27 20:08 
@Author: Marigold
@Version: 0.0.1
@Description：生成虚拟测试数据脚本
@WeChat Account: Marigold
"""
import os
import random
from datetime import datetime, timedelta
from openpyxl import load_workbook, Workbook


def generate_test_data():
    """生成1000条虚拟测试数据"""
    # 数据文件路径
    excel_path = os.path.join(os.path.dirname(__file__), 'data', 'eims_data.xlsx')
    
    # 确保数据目录存在
    data_dir = os.path.dirname(excel_path)
    if not os.path.exists(data_dir):
        os.makedirs(data_dir)
    
    # 创建或加载Excel文件
    if os.path.exists(excel_path):
        wb = load_workbook(excel_path)
    else:
        wb = Workbook()
    
    # 定义虚拟数据
    # 姓氏
    surnames = ['张', '李', '王', '刘', '陈', '杨', '黄', '赵', '周', '吴', 
                '徐', '孙', '胡', '朱', '高', '林', '何', '郭', '马', '罗',
                '梁', '宋', '郑', '谢', '韩', '唐', '冯', '于', '董', '萧',
                '程', '曹', '袁', '邓', '许', '傅', '沈', '曾', '彭', '吕']
    
    # 名字
    given_names = ['伟', '芳', '娜', '秀英', '敏', '静', '丽', '强', '磊', '军',
                   '洋', '勇', '艳', '杰', '娟', '涛', '明', '超', '秀兰', '霞',
                   '平', '刚', '桂英', '文', '华', '玲', '辉', '鑫', '斌', '波',
                   '宇', '浩', '凯', '健', '俊', '帅', '晨', '博', '婷', '雪']
    
    # 省份和城市
    provinces = ['湖北省', '广东省', '河南省', '四川省', '江苏省', '湖南省', 
                 '河北省', '安徽省', '山东省', '辽宁省', '陕西省', '江西省',
                 '重庆市', '福建省', '上海市', '北京市', '浙江省', '黑龙江省']
    
    cities = ['武汉市', '广州市', '郑州市', '成都市', '南京市', '长沙市',
              '石家庄市', '合肥市', '济南市', '沈阳市', '西安市', '南昌市',
              '重庆市', '福州市', '上海市', '北京市', '杭州市', '哈尔滨市']
    
    # 诊断结果
    diagnoses = ['新型冠状病毒肺炎', '疑似病例', '无症状感染者', '确诊病例', 
                 '轻型病例', '普通型病例', '重型病例', '危重型病例']
    
    # 症状等级
    levels = ['轻型', '普通型', '重型', '危重型']
    
    # 医院信息
    hospitals = [
        {'name': '武汉市第一医院', 'address': '武汉市江汉区', 'tel': '027-12345678'},
        {'name': '武汉市中心医院', 'address': '武汉市江岸区', 'tel': '027-87654321'},
        {'name': '武汉市第三医院', 'address': '武汉市武昌区', 'tel': '027-11111111'},
        {'name': '广州医科大学附属第一医院', 'address': '广州市越秀区', 'tel': '020-12345678'},
        {'name': '河南省人民医院', 'address': '郑州市金水区', 'tel': '0371-12345678'},
        {'name': '四川大学华西医院', 'address': '成都市武侯区', 'tel': '028-12345678'}
    ]
    
    # 工作人员信息
    workers = [
        {'id': 1, 'name': '张医生', 'position': '主任医师', 'tel': '13800138001', 'hospital_id': 1},
        {'id': 2, 'name': '李医生', 'position': '副主任医师', 'tel': '13800138002', 'hospital_id': 1},
        {'id': 3, 'name': '王医生', 'position': '主治医师', 'tel': '13800138003', 'hospital_id': 2},
        {'id': 4, 'name': '刘医生', 'position': '住院医师', 'tel': '13800138004', 'hospital_id': 2},
        {'id': 5, 'name': '陈医生', 'position': '主任医师', 'tel': '13800138005', 'hospital_id': 3},
        {'id': 6, 'name': '杨医生', 'position': '副主任医师', 'tel': '13800138006', 'hospital_id': 3}
    ]
    
    # 医疗物资信息
    supplies = [
        {'name': '口罩', 'type': '防护用品', 'quantity': 10000, 'hospital_id': 1},
        {'name': '防护服', 'type': '防护用品', 'quantity': 5000, 'hospital_id': 1},
        {'name': '呼吸机', 'type': '医疗设备', 'quantity': 100, 'hospital_id': 2},
        {'name': '护目镜', 'type': '防护用品', 'quantity': 8000, 'hospital_id': 2},
        {'name': '消毒液', 'type': '消毒用品', 'quantity': 3000, 'hospital_id': 3},
        {'name': '体温枪', 'type': '检测设备', 'quantity': 500, 'hospital_id': 3}
    ]
    
    # 初始化工作表
    # 用户表
    if 'myUser' not in wb.sheetnames:
        ws_user = wb.active
        ws_user.title = 'myUser'
    else:
        ws_user = wb['myUser']
        # 清空数据（保留表头）
        if ws_user.max_row > 1:
            ws_user.delete_rows(2, ws_user.max_row - 1)
    
    if ws_user.max_row == 1 and ws_user[1][0].value != 'user_id':
        ws_user.append(['user_id', 'username', 'password', 'is_deleted'])
    
    # 添加默认用户
    ws_user.append([1, 'admin', '123456', 0])
    
    # 医院表
    if 'hospital' not in wb.sheetnames:
        ws_hospital = wb.create_sheet('hospital')
    else:
        ws_hospital = wb['hospital']
        # 清空数据（保留表头）
        if ws_hospital.max_row > 1:
            ws_hospital.delete_rows(2, ws_hospital.max_row - 1)
    
    if ws_hospital.max_row == 1 and ws_hospital[1][0].value != 'hospital_id':
        ws_hospital.append(['hospital_id', 'hospital_name', 'hospital_address', 'hospital_tel', 'is_deleted'])
    
    # 添加医院数据
    for i, hospital in enumerate(hospitals, 1):
        ws_hospital.append([i, hospital['name'], hospital['address'], hospital['tel'], 0])
    
    # 工作人员表
    if 'worker' not in wb.sheetnames:
        ws_worker = wb.create_sheet('worker')
    else:
        ws_worker = wb['worker']
        # 清空数据（保留表头）
        if ws_worker.max_row > 1:
            ws_worker.delete_rows(2, ws_worker.max_row - 1)
    
    if ws_worker.max_row == 1 and ws_worker[1][0].value != 'worker_id':
        ws_worker.append(['worker_id', 'worker_name', 'worker_position', 'worker_tel', 'hospital_id', 'is_deleted'])
    
    # 添加工作人员数据
    for i, worker in enumerate(workers, 1):
        ws_worker.append([i, worker['name'], worker['position'], worker['tel'], worker['hospital_id'], 0])
    
    # 医疗物资表
    if 'medical_supplies' not in wb.sheetnames:
        ws_medical = wb.create_sheet('medical_supplies')
    else:
        ws_medical = wb['medical_supplies']
        # 清空数据（保留表头）
        if ws_medical.max_row > 1:
            ws_medical.delete_rows(2, ws_medical.max_row - 1)
    
    if ws_medical.max_row == 1 and ws_medical[1][0].value != 'medical_supplies_id':
        ws_medical.append(['medical_supplies_id', 'supplies_name', 'supplies_type', 'supplies_quantity', 'hospital_id', 'is_deleted'])
    
    # 添加医疗物资数据
    for i, supply in enumerate(supplies, 1):
        ws_medical.append([i, supply['name'], supply['type'], supply['quantity'], supply['hospital_id'], 0])
    
    # 病例表
    if 'patient' not in wb.sheetnames:
        ws_patient = wb.create_sheet('patient')
    else:
        ws_patient = wb['patient']
        # 清空数据（保留表头）
        if ws_patient.max_row > 1:
            ws_patient.delete_rows(2, ws_patient.max_row - 1)
    
    if ws_patient.max_row == 1 and ws_patient[1][0].value != 'patient_id':
        ws_patient.append(['patient_id', 'patient_name', 'patient_tel', 'patient_birth', 'patient_place', 
                           'is_enter', 'diagnosis', 'level', 'admission_time', 'confirmed_time', 
                           'is_recovery', 'hospital_id', 'worker_id', 'medical_supplies_id', 'is_deleted'])
    
    # 生成1000条病例数据
    start_date = datetime(2022, 1, 1)
    end_date = datetime(2022, 12, 31)
    
    for i in range(1, 1001):
        # 生成姓名
        surname = random.choice(surnames)
        given_name = random.choice(given_names)
        if random.random() > 0.5:
            given_name += random.choice(given_names)
        name = surname + given_name
        
        # 生成电话号码
        tel_prefixes = ['130', '131', '132', '133', '134', '135', '136', '137', '138', '139',
                        '150', '151', '152', '153', '155', '156', '157', '158', '159',
                        '180', '181', '182', '183', '184', '185', '186', '187', '188', '189']
        tel = random.choice(tel_prefixes) + ''.join([str(random.randint(0, 9)) for _ in range(8)])
        
        # 生成出生日期（18-80岁）
        birth_year = random.randint(1942, 2004)
        birth_month = random.randint(1, 12)
        birth_day = random.randint(1, 28)  # 简化处理，都用28天
        birth_date = f"{birth_year}-{birth_month:02d}-{birth_day:02d}"
        
        # 生成籍贯
        province_index = random.randint(0, len(provinces) - 1)
        place = f"{provinces[province_index]}{cities[province_index]}"
        
        # 是否境外输入
        is_enter = 1 if random.random() < 0.1 else 0
        
        # 诊断结果
        diagnosis = random.choice(diagnoses)
        
        # 症状等级
        level = random.choice(levels)
        
        # 就诊时间（在2022年内随机）
        delta = end_date - start_date
        admission_random = random.randint(0, delta.days)
        admission_date = start_date + timedelta(days=admission_random)
        admission_time = admission_date.strftime("%Y-%m-%d")
        
        # 确诊时间（就诊后1-7天）
        confirmed_random = random.randint(1, 7)
        confirmed_date = admission_date + timedelta(days=confirmed_random)
        confirmed_time = confirmed_date.strftime("%Y-%m-%d")
        
        # 是否治愈（70%治愈率）
        is_recovery = 1 if random.random() < 0.7 else 0
        
        # 医院ID（1-6）
        hospital_id = random.randint(1, len(hospitals))
        
        # 工作人员ID（1-6，与医院对应）
        worker_options = [w['id'] for w in workers if w['hospital_id'] == hospital_id]
        if not worker_options:
            worker_options = [1, 2, 3, 4, 5, 6]
        worker_id = random.choice(worker_options)
        
        # 医疗物资ID（1-6）
        medical_supplies_id = random.randint(1, len(supplies))
        
        # 逻辑删除标记
        is_deleted = 0
        
        # 添加到表格
        ws_patient.append([
            i,  # patient_id
            name,  # patient_name
            int(tel),  # patient_tel
            birth_date,  # patient_birth
            place,  # patient_place
            is_enter,  # is_enter
            diagnosis,  # diagnosis
            level,  # level
            admission_time,  # admission_time
            confirmed_time,  # confirmed_time
            is_recovery,  # is_recovery
            hospital_id,  # hospital_id
            worker_id,  # worker_id
            medical_supplies_id,  # medical_supplies_id
            is_deleted  # is_deleted
        ])
        
        # 每生成100条打印一次进度
        if i % 100 == 0:
            print(f"已生成 {i} 条病例数据...")
    
    # 保存文件
    wb.save(excel_path)
    print(f"成功生成1000条测试数据，保存到: {excel_path}")
    
    return excel_path


if __name__ == "__main__":
    generate_test_data()
