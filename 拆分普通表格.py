import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import os

class TableSplitGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel表格拆分工具 - 保留表头")
        self.root.geometry("450x220")
        
        # 变量
        self.file_path = tk.StringVar()
        self.save_path = tk.StringVar()
        self.split_rows = tk.StringVar()
        
        # 布局
        tk.Label(root, text="Excel文件路径：").place(x=20, y=20)
        tk.Entry(root, textvariable=self.file_path, width=45).place(x=110, y=22)
        tk.Button(root, text="选择文件", command=self.select_file).place(x=360, y=18)
        
        tk.Label(root, text="保存文件夹：").place(x=20, y=60)
        tk.Entry(root, textvariable=self.save_path, width=45).place(x=110, y=62)
        tk.Button(root, text="选择目录", command=self.select_save_dir).place(x=360, y=58)
        
        tk.Label(root, text="每个文件拆分行数：").place(x=20, y=100)
        tk.Entry(root, textvariable=self.split_rows, width=20).place(x=160, y=102)
        
        tk.Button(root, text="开始拆分", command=self.split_excel, 
                  bg="#2196F3", fg="white", width=15, height=2).place(x=150, y=140)

    def select_file(self):
        path = filedialog.askopenfilename(
            title="选择要拆分的Excel表格",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
        )
        if path:
            self.file_path.set(path)

    def select_save_dir(self):
        path = filedialog.askdirectory(title="选择拆分后文件保存位置")
        if path:
            self.save_path.set(path)

    def split_excel(self):
        f_path = self.file_path.get().strip()
        s_dir = self.save_path.get().strip()
        row_str = self.split_rows.get().strip()

        if not f_path or not os.path.exists(f_path):
            messagebox.showerror("错误", "请选择有效的Excel文件！")
            return
        if not s_dir or not os.path.exists(s_dir):
            messagebox.showerror("错误", "请选择有效的保存文件夹！")
            return
        try:
            per_file = int(row_str)
            if per_file <= 0:
                raise
        except:
            messagebox.showerror("错误", "请输入正确的数字（大于0）！")
            return

        # 读取表格，自动保留第一行表头
        try:
            df = pd.read_excel(f_path, dtype=str)
        except Exception as e:
            messagebox.showerror("读取失败", f"无法读取文件：{str(e)}")
            return

        total = len(df)
        if total == 0:
            messagebox.showwarning("提示", "表格内无数据可拆分！")
            return

        # 开始拆分
        fname = os.path.splitext(os.path.basename(f_path))[0]
        count = 1
        for i in range(0, total, per_file):
            chunk = df.iloc[i:i+per_file]
            save_name = f"{fname}_拆分{count}.xlsx"
            save_full = os.path.join(s_dir, save_name)
            chunk.to_excel(save_full, index=False)
            count += 1

        messagebox.showinfo("完成", f"拆分成功！\n共生成 {count-1} 个文件")

if __name__ == "__main__":
    root = tk.Tk()
    app = TableSplitGUI(root)
    root.mainloop()