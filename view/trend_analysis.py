# -*- coding: utf-8 -*-
"""
@Time: 2022/4/27 20:08 
@Author: Marigold
@Version: 0.0.1
@Description：趋势分析图表模块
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
import numpy as np

# 设置Matplotlib支持中文
matplotlib.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'SimSun', 'KaiTi', 'Arial Unicode MS']
matplotlib.rcParams['axes.unicode_minus'] = False  # 解决负号显示问题


class TrendAnalysisFrame(Frame):
    """趋势分析图表模块"""
    
    def __init__(self, master=None):
        Frame.__init__(self, master)
        self.root = master
        self.createPage()
        self.load_data()
    
    def createPage(self):
        """创建页面布局"""
        # 标题
        ttk.Label(self, text='疫情趋势分析', font='SimSun 20 bold').grid(row=0, column=0, columnspan=2, pady=20)
        
        # 控制区域
        self.create_controls()
        
        # 图表区域
        self.create_charts()
        
        # 刷新按钮
        ttk.Button(self, text='刷新数据', command=self.load_data, bootstyle="primary").grid(row=4, column=0, columnspan=2, pady=20)
    
    def create_controls(self):
        """创建控制区域"""
        control_frame = ttk.LabelFrame(self, text='图表选项', bootstyle="info")
        control_frame.grid(row=1, column=0, columnspan=2, padx=10, pady=10, sticky='ew')
        
        # 时间范围选择
        ttk.Label(control_frame, text='时间范围:', font='SimSun -12').grid(row=0, column=0, padx=5, pady=5, sticky='w')
        
        self.time_range = ttk.Combobox(control_frame, values=['全部', '近3个月', '近6个月', '近12个月'], 
                                        state='readonly', font='SimSun -12')
        self.time_range.grid(row=0, column=1, padx=5, pady=5, sticky='w')
        self.time_range.current(0)
        
        # 图表类型选择
        ttk.Label(control_frame, text='图表类型:', font='SimSun -12').grid(row=0, column=2, padx=5, pady=5, sticky='w')
        
        self.chart_type = ttk.Combobox(control_frame, values=['折线图', '柱状图', '面积图'], 
                                        state='readonly', font='SimSun -12')
        self.chart_type.grid(row=0, column=3, padx=5, pady=5, sticky='w')
        self.chart_type.current(0)
        
        # 应用按钮
        ttk.Button(control_frame, text='应用', command=self.apply_filters, bootstyle="success").grid(row=0, column=4, padx=20, pady=5)
    
    def create_charts(self):
        """创建图表区域"""
        # 图表样式
        chart_style = {'padx': 10, 'pady': 10, 'sticky': 'nsew'}
        
        # 疫情发展趋势图
        self.trend_frame = ttk.LabelFrame(self, text='疫情发展趋势图', bootstyle="primary")
        self.trend_frame.grid(row=2, column=0, columnspan=2, **chart_style)
        
        # 地域分布热力图（简化为柱状图+表格）
        self.heatmap_frame = ttk.LabelFrame(self, text='地域分布热力图', bootstyle="success")
        self.heatmap_frame.grid(row=3, column=0, **chart_style)
        
        # 症状严重程度趋势
        self.severity_frame = ttk.LabelFrame(self, text='症状严重程度趋势', bootstyle="warning")
        self.severity_frame.grid(row=3, column=1, **chart_style)
        
        # 配置行和列权重
        self.grid_rowconfigure(2, weight=1)
        self.grid_rowconfigure(3, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)
    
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
            
            # 保存数据供后续过滤使用
            self.all_patients = patients
            
            # 绘制图表
            self.draw_trend_chart(patients)
            self.draw_heatmap(patients)
            self.draw_severity_chart(patients)
            
        except Exception as e:
            print(f"加载数据失败: {e}")
            import traceback
            traceback.print_exc()
    
    def apply_filters(self):
        """应用筛选条件"""
        if not hasattr(self, 'all_patients'):
            return
        
        # 根据时间范围筛选
        time_range = self.time_range.get()
        filtered_patients = self.all_patients
        
        if time_range != '全部':
            # 简化处理，实际项目中需要根据日期筛选
            pass
        
        # 重新绘制图表
        self.draw_trend_chart(filtered_patients)
        self.draw_heatmap(filtered_patients)
        self.draw_severity_chart(filtered_patients)
    
    def draw_trend_chart(self, patients):
        """绘制疫情发展趋势图"""
        try:
            # 清除旧图表
            for widget in self.trend_frame.winfo_children():
                widget.destroy()
            
            # 统计月度数据
            monthly_data = {}
            
            for p in patients:
                admission_time = p.get('admission_time', '')
                if admission_time:
                    try:
                        if '-' in admission_time:
                            parts = admission_time.split('-')
                            if len(parts) >= 2:
                                month = f"{parts[0]}-{parts[1]}"
                                if month not in monthly_data:
                                    monthly_data[month] = {'confirmed': 0, 'recovered': 0, 'active': 0}
                                
                                monthly_data[month]['confirmed'] += 1
                                if p.get('is_recovery', 0) == 1:
                                    monthly_data[month]['recovered'] += 1
                                else:
                                    monthly_data[month]['active'] += 1
                    except:
                        pass
            
            # 按月份排序
            sorted_months = sorted(monthly_data.items(), key=lambda x: x[0])
            labels = [m[0] for m in sorted_months]
            confirmed = [m[1]['confirmed'] for m in sorted_months]
            recovered = [m[1]['recovered'] for m in sorted_months]
            active = [m[1]['active'] for m in sorted_months]
            
            # 创建图表
            fig = Figure(figsize=(10, 4), dpi=100)
            ax = fig.add_subplot(111)
            
            # 根据选择的图表类型绘制
            chart_type = self.chart_type.get() if hasattr(self, 'chart_type') else '折线图'
            
            if chart_type == '折线图':
                ax.plot(labels, confirmed, marker='o', label='确诊', color='#ff6b6b', linewidth=2)
                ax.plot(labels, recovered, marker='s', label='治愈', color='#51cf66', linewidth=2)
                ax.plot(labels, active, marker='^', label='现存', color='#ffd43b', linewidth=2)
            elif chart_type == '柱状图':
                x = np.arange(len(labels))
                width = 0.25
                ax.bar(x - width, confirmed, width, label='确诊', color='#ff6b6b')
                ax.bar(x, recovered, width, label='治愈', color='#51cf66')
                ax.bar(x + width, active, width, label='现存', color='#ffd43b')
                ax.set_xticks(x)
                ax.set_xticklabels(labels)
            elif chart_type == '面积图':
                ax.stackplot(labels, confirmed, recovered, active, 
                            labels=['确诊', '治愈', '现存'],
                            colors=['#ff6b6b', '#51cf66', '#ffd43b'], alpha=0.7)
            
            ax.set_title('疫情发展趋势', fontsize=14)
            ax.set_xlabel('月份', fontsize=12)
            ax.set_ylabel('病例数', fontsize=12)
            ax.legend()
            ax.grid(True, alpha=0.3)
            plt.xticks(rotation=45)
            
            # 嵌入到Tkinter
            canvas = FigureCanvasTkAgg(fig, master=self.trend_frame)
            canvas.draw()
            canvas.get_tk_widget().pack(fill=BOTH, expand=YES)
            
        except Exception as e:
            print(f"绘制趋势图表失败: {e}")
    
    def draw_heatmap(self, patients):
        """绘制地域分布热力图（简化版）"""
        try:
            # 清除旧图表
            for widget in self.heatmap_frame.winfo_children():
                widget.destroy()
            
            # 统计地区分布
            regions = []
            for p in patients:
                place = p.get('patient_place', '未知')
                # 简化处理，取前两个字符作为省份
                if len(place) >= 2:
                    regions.append(place[:2])
                else:
                    regions.append('未知')
            
            region_counts = Counter(regions)
            
            # 取前15个地区
            top_regions = region_counts.most_common(15)
            labels = [r[0] for r in top_regions]
            sizes = [r[1] for r in top_regions]
            
            # 创建图表（使用热力图风格的柱状图）
            fig = Figure(figsize=(5, 4), dpi=100)
            ax = fig.add_subplot(111)
            
            # 绘制带颜色渐变的柱状图
            norm = plt.Normalize(min(sizes), max(sizes))
            colors = plt.cm.Reds(norm(sizes))
            
            bars = ax.barh(labels, sizes, color=colors)
            
            # 添加数值标签
            for bar in bars:
                width = bar.get_width()
                ax.text(width, bar.get_y() + bar.get_height()/2.,
                        f'{int(width)}',
                        ha='left', va='center')
            
            ax.set_title('地域分布热力图（TOP15）', fontsize=12)
            ax.set_xlabel('病例数', fontsize=10)
            ax.invert_yaxis()  # 反转y轴，使最大值在顶部
            
            # 添加颜色条
            sm = plt.cm.ScalarMappable(cmap='Reds', norm=norm)
            sm.set_array([])
            cbar = fig.colorbar(sm, ax=ax, orientation='vertical')
            cbar.set_label('病例密度')
            
            # 嵌入到Tkinter
            canvas = FigureCanvasTkAgg(fig, master=self.heatmap_frame)
            canvas.draw()
            canvas.get_tk_widget().pack(fill=BOTH, expand=YES)
            
        except Exception as e:
            print(f"绘制热力图失败: {e}")
    
    def draw_severity_chart(self, patients):
        """绘制症状严重程度趋势图"""
        try:
            # 清除旧图表
            for widget in self.severity_frame.winfo_children():
                widget.destroy()
            
            # 统计不同症状等级的月度分布
            severity_monthly = {}
            severity_levels = ['轻型', '普通型', '重型', '危重型']
            
            for p in patients:
                admission_time = p.get('admission_time', '')
                level = p.get('level', '未知')
                
                if admission_time and level in severity_levels:
                    try:
                        if '-' in admission_time:
                            parts = admission_time.split('-')
                            if len(parts) >= 2:
                                month = f"{parts[0]}-{parts[1]}"
                                if month not in severity_monthly:
                                    severity_monthly[month] = {level: 0 for level in severity_levels}
                                
                                if level in severity_monthly[month]:
                                    severity_monthly[month][level] += 1
                    except:
                        pass
            
            # 按月份排序
            sorted_months = sorted(severity_monthly.items(), key=lambda x: x[0])
            labels = [m[0] for m in sorted_months]
            
            # 准备数据
            data = {level: [] for level in severity_levels}
            for month, levels in sorted_months:
                for level in severity_levels:
                    data[level].append(levels.get(level, 0))
            
            # 创建图表
            fig = Figure(figsize=(5, 4), dpi=100)
            ax = fig.add_subplot(111)
            
            # 绘制堆叠柱状图
            colors = ['#51cf66', '#ffd43b', '#ff922b', '#ff6b6b']
            bottom = np.zeros(len(labels))
            
            for i, (level, values) in enumerate(data.items()):
                ax.bar(labels, values, bottom=bottom, label=level, color=colors[i])
                bottom += np.array(values)
            
            ax.set_title('症状严重程度趋势', fontsize=12)
            ax.set_xlabel('月份', fontsize=10)
            ax.set_ylabel('病例数', fontsize=10)
            ax.legend()
            ax.grid(True, alpha=0.3)
            plt.xticks(rotation=45)
            
            # 嵌入到Tkinter
            canvas = FigureCanvasTkAgg(fig, master=self.severity_frame)
            canvas.draw()
            canvas.get_tk_widget().pack(fill=BOTH, expand=YES)
            
        except Exception as e:
            print(f"绘制症状严重程度图表失败: {e}")
