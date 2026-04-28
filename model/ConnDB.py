# -*- coding: utf-8 -*-
"""
@Time: 2022/4/27 20:08 
@Author: Marigold
@Version: 0.0.1
@Description：Excel数据操作封装类（替代原来的SQLServer连接）
@WeChat Account: Marigold
"""
from model.ExcelDB import ExcelDB


class ConnDB(object):
    def __init__(self, as_dict=True):
        super(ConnDB, self).__init__()
        self.as_dict = as_dict
        self.excel_db = ExcelDB(as_dict=as_dict)
        # 为了保持接口兼容，保留这些属性但不使用
        self.server = "127.0.0.1"
        self.port = "1433"
        self.user = "sa"
        self.password = "123456"
        self.charset = "utf-8"
        self.database = "EIMS"
        self.autocommit = True
        
        # 为了保持close方法的兼容性
        self.conn = True
        self.cur = True

    def ExecQuery(self, sql, args=(), restype="all"):
        """
        执行查询语句
        调用示例：
                ms = MSSQL(host="localhost",user="sa",pwd="123456",db="PythonWeiboStatistics")
                resList = ms.ExecQuery("SELECT id,NickName FROM WeiBoUser")
                for (id,NickName) in resList:
                    print str(id),NickName
        """
        return self.excel_db.ExecQuery(sql, args, restype)

    def ExecNonQuery(self, sql, args=()):
        """
        执行非查询语句

        调用示例：
            cur = self.__GetConnect()
            cur.execute(sql)
            self.conn.commit()
            self.conn.close()
        """
        self.excel_db.ExecNonQuery(sql, args)

    def close(self):
        """
        关闭连接（Excel操作中不需要，保留接口兼容性）
        """
        self.excel_db.close()
        return True
