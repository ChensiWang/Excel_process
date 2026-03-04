import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import os
import random


def read_excel_and_save_txt():
    # 打开文件对话框，选择Excel文件
    file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])

    if not file_path:
        return  # 如果没有选择文件，直接返回

    try:
        # 使用pandas读取Excel文件
        df = pd.read_excel(file_path)

        excel_file = pd.ExcelFile(file_path)
        sheet_names = excel_file.sheet_names

        new_excel_name = str(file_path).split("/")[-1].split(".")[0] + "_addoffset" + '.xlsx'
        print(new_excel_name)


        # 获取Excel文件所在的目录
        base_dir = os.path.dirname(file_path)

        with pd.ExcelWriter(new_excel_name)as writer:


            # 遍历每个Sheet名称，创建对应的文件夹
            for sheet_name in sheet_names:
                random_rows =[]
                folder_path = os.path.join(base_dir, sheet_name)
                if not os.path.exists(folder_path):
                    os.makedirs(folder_path)
                    print(f"文件夹已创建: {folder_path}")
                else:
                    print(f"文件夹已存在: {folder_path}")

                df_1 = pd.read_excel(file_path, sheet_name=sheet_name)

            # 检查是否存在 offset_x 和 offset_y 列
                if 'position_x' not in df_1.columns or 'position_y' not in df_1.columns:
                    messagebox.showerror("错误", f"Excel文件{sheet_name}中缺少 'position_x' 或 'position_y' 列！")
                    return

                else:
                    df_2 = pd.read_excel(file_path, sheet_name=sheet_name,usecols=['position_x','position_y'])
                    df_3 = pd.read_excel(file_path, sheet_name=sheet_name, usecols=['offset_x', 'offset_y'])

                    # 保留第一行数据
                    first_row = df_2.iloc[0:1].sample(n=1, random_state=42)
                    offset_x = df_3.at[0,'offset_x']
                    offset_y = df_3.at[0, 'offset_y']

                    offset_new = pd.DataFrame({'offset_x': [0,], 'offset_y':[0,]})
                    df_new = pd.merge(df_2['position_x'] + offset_x, df_2['position_y'] + offset_y, how='outer',left_index=True,right_index=True)
                    df_new_1 = pd.merge(df_new,offset_new, how='outer',left_index=True,right_index=True)

                    df_new_1.to_excel(writer,sheet_name=sheet_name,index=False)



                    # 随机抽取49行数据（排除第一行）
                    if len(df_2) > 50:  # 确保数据行数足够
                        random_rows = df_2.iloc[1:].sample(n=49, random_state=42)  # 随机抽取49行
                    else:
                        random_rows = df_2.iloc[1:]


                    # 将第一行和随机抽取的49行数据合并
                    result_df = pd.concat([first_row, random_rows])
                    #print(result_df)

                    # 将数据保存到txt文件
                    file_name = 'hs_sample.txt'
                    file_name_hs = 'hs.txt'
                    output_file_path = os.path.join(folder_path, file_name)
                    with open(output_file_path, 'w') as f:
                        for index, row in result_df.iterrows():
                            f.write(f"{round((row['position_x']+offset_x)/1000,9)}, {round((row['position_y']+offset_y)/1000,9)}\n")
                    output_file_path = os.path.join(folder_path, file_name_hs)
                    with open(output_file_path, 'w') as f:
                        for index, row in df_2.iterrows():
                            f.write(f"{round((row['position_x']+offset_x)/1000,9)}, {round((row['position_y']+offset_y)/1000,9)}\n")




                # 提示用户操作完成
        messagebox.showinfo("完成", f"数据已成功保存！")

    except Exception as e:
        # 如果发生错误，显示错误信息
        messagebox.showerror("错误", f"发生错误: {str(e)}")


# 创建主窗口
root = tk.Tk()
root.title("Excel process")

# 创建一个按钮，用于打开文件对话框
open_button = tk.Button(root, text="请选择Excel文件", command=read_excel_and_save_txt)
open_button.pack(pady=40)

# 运行主循环
root.mainloop()