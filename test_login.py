# -*- coding: utf-8 -*-
"""
测试登录功能
"""
import sys
import io

# 设置标准输出编码为UTF-8
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8')

from model.ConnDB import ConnDB
from model.user import User

def test_login():
    """测试登录功能"""
    print("开始测试登录功能...")
    
    # 测试连接数据库
    print("\n1. 测试数据库连接...")
    try:
        ms = ConnDB()
        print("OK 数据库连接成功")
    except Exception as e:
        print(f"FAIL 数据库连接失败: {e}")
        return False
    
    # 测试查询用户
    print("\n2. 测试查询用户...")
    try:
        # 模拟登录查询
        username = 'admin'
        sql = "select * from myUser where is_deleted=0 and username=%s"
        result = ms.ExecQuery(sql, (username,))
        
        print(f"SQL语句: {sql}")
        print(f"参数: {username}")
        print(f"查询结果数量: {len(result)}")
        
        if len(result) > 0:
            item = result[0]
            print(f"查询结果类型: {type(item)}")
            print(f"查询结果内容: {item}")
            
            # 尝试访问字段
            try:
                if isinstance(item, dict):
                    print(f"\n3. 测试字典访问...")
                    print(f"user_id: {item.get('user_id')}")
                    print(f"username: {item.get('username')}")
                    print(f"password: {item.get('password')}")
                    print(f"is_deleted: {item.get('is_deleted')}")
                    
                    # 尝试创建User对象
                    print("\n4. 测试创建User对象...")
                    user = User(item['user_id'], item['username'], item['password'], item['is_deleted'])
                    print(f"OK User对象创建成功")
                    print(f"用户ID: {user.get_user_id()}")
                    print(f"用户名: {user.get_username()}")
                    print(f"密码: {user.get_password()}")
                else:
                    print(f"\n3. 测试列表访问...")
                    print(f"结果是列表类型，索引访问:")
                    for i, val in enumerate(item):
                        print(f"  [{i}]: {val}")
            except Exception as e:
                print(f"FAIL 访问字段失败: {e}")
                import traceback
                traceback.print_exc()
                return False
        else:
            print("FAIL 没有找到用户")
            return False
        
    except Exception as e:
        print(f"FAIL 查询用户失败: {e}")
        import traceback
        traceback.print_exc()
        return False
    finally:
        ms.close()
    
    print("\nOK 登录功能测试通过！")
    return True

if __name__ == "__main__":
    test_login()
