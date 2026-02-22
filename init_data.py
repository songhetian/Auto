import pandas as pd

def create_test_excel():
    data = {
        '客户名称': ['张三', '李四', '王五', '赵六'],
        '发送消息内容': [
            '您好，张三！这是您的专属优惠券。',
            '李四您好，您的订单已发货，请注意查收。',
            '王五，祝您生日快乐！',
            '赵六，感谢您的评价！'
        ]
    }
    df = pd.DataFrame(data)
    df['发送状态'] = '' # 初始化状态列
    df.to_excel('test_data.xlsx', index=False)
    print("测试数据 test_data.xlsx 已生成。")

if __name__ == "__main__":
    create_test_excel()
