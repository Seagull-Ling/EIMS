# -*- coding: utf-8 -*-
"""
@Time: 2022/4/27 20:08 
@Author: Marigold
@Version: 0.0.1
@Description：疫情数据仪表盘页面
@WeChat Account: Marigold
"""
import tkinter
from tkinter import *
from ttkbootstrap.constants import *
import ttkbootstrap as ttk
from model.ConnDB import ConnDB
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
import matplotlib
import pandas as pd
from collections import Counter

# 设置Matplotlib支持中文
matplotlib.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'SimSun', 'KaiTi', 'Arial Unicode MS']
matplotlib.rcParams['axes.unicode_minus'] = False  # 解决负号显示问题


class DashboardFrame(Frame):
    """疫情数据仪表盘页面"""
    
    def __init__(self, master=None):
        Frame.__init__(self, master)
        self.root = master
        self.createPage()
        self.load_data()
    
    def createPage(self):
        """创建页面布局"""
        # 标题
        ttk.Label(self, text='疫情数据仪表盘', font='SimSun 20 bold').grid(row=0, column=0, columnspan=4, pady=20)
        
        # 核心指标卡片区域
        self.create_cards()
        
        # 图表区域
        self.create_charts()
        
        # 刷新按钮
        ttk.Button(self, text='刷新数据', command=self.load_data, bootstyle="primary").grid(row=4, column=0, columnspan=4, pady=20)
    
    def create_cards(self):
        """创建核心指标卡片"""
        # 卡片样式
        card_style = {'padx': 20, 'pady': 10, 'sticky': 'nsew'}
        
        # 确诊病例数卡片
        self.confirmed_frame = ttk.LabelFrame(self, text='确诊病例数', bootstyle="primary")
        self.confirmed_frame.grid(row=1, column=0, **card_style)
        self.confirmed_label = ttk.Label(self.confirmed_frame, text='0', font='SimSun 24 bold', bootstyle="inverse-primary")
        self.confirmed_label.pack(padx=20, pady=10)
        
        # 治愈病例数卡片
        self.recovered_frame = ttk.LabelFrame(self, text='治愈病例数', bootstyle="success")
        self.recovered_frame.grid(row=1, column=1, **card_style)
        self.recovered_label = ttk.Label(self.recovered_frame, text='0', font='SimSun 24 bold', bootstyle="inverse-success")
        self.recovered_label.pack(padx=20, pady=10)
        
        # 现存病例数卡片
        self.active_frame = ttk.LabelFrame(self, text='现存病例数', bootstyle="warning")
        self.active_frame.grid(row=1, column=2, **card_style)
        self.active_label = ttk.Label(self.active_frame, text='0', font='SimSun 24 bold', bootstyle="inverse-warning")
        self.active_label.pack(padx=20, pady=10)
        
        # 医疗资源占用率卡片
        self.resource_frame = ttk.LabelFrame(self, text='医疗资源占用率', bootstyle="info")
        self.resource_frame.grid(row=1, column=3, **card_style)
        self.resource_label = ttk.Label(self.resource_frame, text='0%', font='SimSun 24 bold', bootstyle="inverse-info")
        self.resource_label.pack(padx=20, pady=10)
        
        # 配置列权重，使卡片均匀分布
        for i in range(4):
            self.grid_columnconfigure(i, weight=1)
    
    def create_charts(self):
        """创建图表区域"""
        # 图表样式
        chart_style = {'padx': 10, 'pady': 10, 'sticky': 'nsew'}
        
        # 症状等级分布饼图
        self.level_frame = ttk.LabelFrame(self, text='症状等级分布', bootstyle="primary")
        self.level_frame.grid(row=2, column=0, columnspan=2, **chart_style)
        
        # 地区分布柱状图
        self.region_frame = ttk.LabelFrame(self, text='地区分布', bootstyle="success")
        self.region_frame.grid(row=2, column=2, columnspan=2, **chart_style)
        
        # 治愈情况趋势图
        self.trend_frame = ttk.LabelFrame(self, text='月度病例趋势', bootstyle="info")
        self.trend_frame.grid(row=3, column=0, columnspan=4, **chart_style)
        
        # 配置行权重
        self.grid_rowconfigure(2, weight=1)
        self.grid_rowconfigure(3, weight=1)
    
    def load_data(self):
        """加载并显示数据"""
        try:
            # 从Excel获取数据
            ms = ConnDB()
            
            # 获取所有病例数据
            patients = ms.ExecQuery("SELECT * FROM patient WHERE is_deleted=0")
            ms.close()
            
            if not patients:
                return
            
            # 计算核心指标
            total_confirmed = len(patients)
            total_recovered = sum(1 for p in patients if p.get('is_recovery', 0) == 1)
            total_active = total_confirmed - total_recovered
            
            # 计算医疗资源占用率（简化计算：现存病例数/总病例数）
            resource_rate = (total_active / total_confirmed * 100) if total_confirmed > 0 else 0
            
            # 更新卡片显示
            self.confirmed_label.config(text=str(total_confirmed))
            self.recovered_label.config(text=str(total_recovered))
            self.active_label.config(text=str(total_active))
            self.resource_label.config(text=f"{resource_rate:.1f}%")
            
            # 绘制图表
            self.draw_level_chart(patients)
            self.draw_region_chart(patients)
            self.draw_trend_chart(patients)
            
        except Exception as e:
            print(f"加载数据失败: {e}")
            import traceback
            traceback.print_exc()
    
    def draw_level_chart(self, patients):
        """绘制症状等级分布饼图"""
        try:
            # 清除旧图表
            for widget in self.level_frame.winfo_children():
                widget.destroy()
            
            # 统计症状等级
            levels = [p.get('level', '未知') for p in patients]
            level_counts = Counter(levels)
            
            # 准备数据
            labels = list(level_counts.keys())
            sizes = list(level_counts.values())
            
            # 创建图表
            fig = Figure(figsize=(4, 3), dpi=100)
            ax = fig.add_subplot(111)
            
            # 绘制饼图
            colors = ['#ff9999', '#66b3ff', '#99ff99', '#ffcc99']
            ax.pie(sizes, labels=labels, autopct='%1.1f%%', startangle=90, colors=colors)
            ax.axis('equal')  # 保证饼图是圆形
            ax.set_title('症状等级分布', fontsize=12)
            
            # 嵌入到Tkinter
            canvas = FigureCanvasTkAgg(fig, master=self.level_frame)
            canvas.draw()
            canvas.get_tk_widget().pack(fill=BOTH, expand=YES)
            
        except Exception as e:
            print(f"绘制症状等级图表失败: {e}")
    
    def draw_region_chart(self, patients):
        """绘制地区分布柱状图"""
        try:
            # 清除旧图表
            for widget in self.region_frame.winfo_children():
                widget.destroy()
            
            # 统计地区分布（简化：取省份）
            regions = []
            for p in patients:
                place = p.get('patient_place', '未知')
                # 简化处理，取前两个字符作为省份
                if len(place) >= 2:
                    regions.append(place[:2])
                else:
                    regions.append('未知')
            
            region_counts = Counter(regions)
            
            # 取前10个地区
            top_regions = region_counts.most_common(10)
            labels = [r[0] for r in top_regions]
            sizes = [r[1] for r in top_regions]
            
            # 创建图表
            fig = Figure(figsize=(4, 3), dpi=100)
            ax = fig.add_subplot(111)
            
            # 绘制柱状图
            bars = ax.bar(labels, sizes, color='#66b3ff')
            
            # 添加数值标签
            for bar in bars:
                height = bar.get_height()
                ax.text(bar.get_x() + bar.get_width()/2., height,
                        f'{int(height)}',
                        ha='center', va='bottom')
            
            ax.set_title('地区分布（TOP10）', fontsize=12)
            ax.set_xlabel('地区', fontsize=10)
            ax.set_ylabel('病例数', fontsize=10)
            plt.xticks(rotation=45)
            
            # 嵌入到Tkinter
            canvas = FigureCanvasTkAgg(fig, master=self.region_frame)
            canvas.draw()
            canvas.get_tk_widget().pack(fill=BOTH, expand=YES)
            
        except Exception as e:
            print(f"绘制地区分布图表失败: {e}")
    
    def draw_trend_chart(self, patients):
        """绘制月度病例趋势图"""
        try:
            # 清除旧图表
            for widget in self.trend_frame.winfo_children():
                widget.destroy()
            
            # 统计月度病例
            monthly_counts = Counter()
            
            for p in patients:
                admission_time = p.get('admission_time', '')
                if admission_time:
                    # 提取月份
                    try:
                        # 格式：YYYY-MM-DD
                        if '-' in admission_time:
                            parts = admission_time.split('-')
                            if len(parts) >= 2:
                                month = f"{parts[0]}-{parts[1]}"
                                monthly_counts[month] += 1
                    except:
                        pass
            
            # 按月份排序
            sorted_months = sorted(monthly_counts.items(), key=lambda x: x[0])
            labels = [m[0] for m in sorted_months]
            sizes = [m[1] for m in sorted_months]
            
            # 创建图表
            fig = Figure(figsize=(8, 3), dpi=100)
            ax = fig.add_subplot(111)
            
            # 绘制折线图
            ax.plot(labels, sizes, marker='o', linestyle='-', color='#ff6b6b', linewidth=2)
            
            # 添加数值标签
            for i, (label, size) in enumerate(zip(labels, sizes)):
                ax.text(i, size, f'{size}', ha='center', va='bottom')
            
            ax.set_title('月度病例趋势', fontsize=12)
            ax.set_xlabel('月份', fontsize=10)
            ax.set_ylabel('病例数', fontsize=10)
            ax.grid(True, alpha=0.3)
            plt.xticks(rotation=45)
            
            # 嵌入到Tkinter
            canvas = FigureCanvasTkAgg(fig, master=self.trend_frame)
            canvas.draw()
            canvas.get_tk_widget().pack(fill=BOTH, expand=YES)
            
        except Exception as e:
            print(f"绘制趋势图表失败: {e}")
