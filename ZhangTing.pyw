import akshare as ak
import pandas as pd
import tkinter as tk
from tkinter import ttk
from tkcalendar import DateEntry
from datetime import datetime
import os
import tempfile

def fetch_and_save_data():
    try:
        # 获取选择的日期并转换为所需格式
        selected_date = cal.get_date().strftime('%Y%m%d')
        
        # 获取数据
        stock_zt_pool_em_df = ak.stock_zt_pool_em(date=selected_date)
        
        # 获取系统临时文件夹路径
        temp_dir = tempfile.gettempdir()
        
        # 创建带日期的文件名，保存到临时文件夹
        filename = os.path.join(temp_dir, f'output_{selected_date}.xlsx')
        
        # 创建Excel写入器
        writer = pd.ExcelWriter(filename, engine='xlsxwriter')
        
        # 保存原始数据到 'origin' 工作表
        stock_zt_pool_em_df.to_excel(writer, index=False, sheet_name='origin')
        
        # 获取原始数据的工作表对象
        worksheet_origin = writer.sheets['origin']
        # 为原始数据添加自动筛选
        worksheet_origin.autofilter(0, 0, len(stock_zt_pool_em_df), len(stock_zt_pool_em_df.columns) - 1)
        
        # 剔除炸板次数>0的行
        filtered_df = stock_zt_pool_em_df[stock_zt_pool_em_df['炸板次数'] == 0]
        
        # 剔除首次封板时间>1000000的行
        first_time = filtered_df['首次封板时间'].astype(int)
        filtered_df = filtered_df[first_time <= 100000]

        # 剔除300,688,8开头的行
        filtered_df = filtered_df[~filtered_df['代码'].str.startswith(('30', '68', '8'))]

        # 保留涨停统计为2/2，连板数=2的行
        # 注意：连板数的数据类型是int64，不是字符串
        if '涨停统计' in filtered_df.columns and '连板数' in filtered_df.columns:
            filtered_df = filtered_df[
                (filtered_df['涨停统计'].astype(str) == '2/2')  
            ]
        elif '连板数' in filtered_df.columns:
            # 如果只有连板数字段，只按连板数筛选
            filtered_df = filtered_df[filtered_df['连板数'] == 2]
        elif '连扳数' in filtered_df.columns:
            # 兼容可能的"连扳数"字段名
            filtered_df = filtered_df[filtered_df['连扳数'] == 2]

        # 保存筛选后的数据到 '筛选' 工作表
        filtered_df.to_excel(writer, index=False, sheet_name='筛选')
        
        # 获取筛选数据的工作表对象
        worksheet_filtered = writer.sheets['筛选']
        # 为筛选后的数据添加自动筛选
        worksheet_filtered.autofilter(0, 0, len(filtered_df), len(filtered_df.columns) - 1)
        
        # 保存并关闭
        writer.close()
        
        # 自动打开文件
        os.startfile(filename)
        
        # 更新状态标签
        status_label.config(text=f"数据已保存并打开: {filename}", fg="green")
    except Exception as e:
        status_label.config(text=f"发生错误: {e}", fg="red")

# 创建主窗口
root = tk.Tk()
root.title("涨停数据统计")
root.geometry("400x300")  # 设置窗口大小

# 创建日期选择器
date_frame = ttk.Frame(root, padding="20")
date_frame.pack(fill=tk.X)

ttk.Label(date_frame, text="选择日期:").pack(side=tk.LEFT, padx=5)
cal = DateEntry(date_frame, width=12, background='darkblue',
                foreground='white', borderwidth=2, date_pattern='yyyy-mm-dd')
cal.pack(side=tk.LEFT, padx=5)

# 创建确认按钮
confirm_button = ttk.Button(root, text="确认", command=fetch_and_save_data)
confirm_button.pack(pady=20)

# 创建状态标签 (使用 tk.Label 而不是 ttk.Label)
status_label = tk.Label(root, text="", font=('Arial', 10))
status_label.pack(pady=10)

# 启动主循环
root.mainloop()
