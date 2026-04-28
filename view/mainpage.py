# -*- coding: utf-8 -*-
"""
@Time: 2022/4/28 9:24 
@Author: Marigold
@Version: 0.0.1
@Description：
@WeChat Account: Marigold
"""
# -*- coding: utf-8 -*-
import tkinter
from tkinter import *
from ttkbootstrap.constants import *
import ttkbootstrap as ttk
from view.view import *  # 菜单栏对应的各个子页面
from view.dashboard import DashboardFrame
from view.trend_analysis import TrendAnalysisFrame
import view.login as login


class MainPage(object):
    def __init__(self, master=None):
        self.root = master  # 定义内部变量root
        self.root.geometry("1200x800")
        f = open('user.txt', 'r', encoding='utf-8')
        self.tablename = f.read()
        f.close()
        self.root.title('疫情医疗信息管理系统   ' + '欢迎您：' + self.tablename)
        # self.root.resizable(0, 0)
        self.createPage()

    def createPage(self):
        self.AddPatient = AddPatientFrame(self.root)  # 创建不同Frame
        self.Search = SearchFrame(self.root)
        self.Dashboard = DashboardFrame(self.root)  # 疫情数据仪表盘
        self.TrendAnalysis = TrendAnalysisFrame(self.root)  # 趋势分析图表
        # self.Editinfo = EditFrame(self.root)
        # self.Delete = DeleteFrame(self.root)
        self.Search.grid()  # 默认显示查询界面
        menubar = Menu(self.root)
        menubar.add_command(label='添加病例', command=self.add, font='SimSun -14')
        menubar.add_command(label='查询病例', command=self.search, font='SimSun -14')
        menubar.add_command(label='疫情数据仪表盘', command=self.dashboard, font='SimSun -14')
        menubar.add_command(label='趋势分析图表', command=self.trend_analysis, font='SimSun -14')
        # menubar.add_command(label='更新', command=self.edit, font='SimSun -14')
        # menubar.add_command(label='删除', command=self.delete, font='SimSun -14')
        # menubar.add_command(label='备份与恢复', command=self.copy, font='SimSun -14')
        menubar.add_command(label='切换账户', command=self.change, font='SimSun -14')
        self.root['menu'] = menubar  # 设置菜单栏

    def add(self):
        self.hide_all_frames()
        self.AddPatient.grid()

    def search(self):
        self.hide_all_frames()
        self.Search.grid()

    def dashboard(self):
        self.hide_all_frames()
        self.Dashboard.grid()
        self.Dashboard.load_data()

    def trend_analysis(self):
        self.hide_all_frames()
        self.TrendAnalysis.grid()
        self.TrendAnalysis.load_data()

    def hide_all_frames(self):
        """隐藏所有Frame"""
        self.AddPatient.grid_forget()
        self.Search.grid_forget()
        self.Dashboard.grid_forget()
        self.TrendAnalysis.grid_forget()

    def change(self):
        if askokcancel('提示', '确定要切换账户？'):
            self.root.destroy()
            root = tkinter.Tk()
            root.title("疫情医疗信息管理系统")
            login.LoginPage(root)
            root.mainloop()
