import tkinter as tk
from tkinter import filedialog, messagebox, Listbox
import pandas as pd
import os

class ExcelMergerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel 数据行合并工具")
        self.root.geometry("500x400")

        self.selected_files = []

        # ---
        
        # 
        self.main_frame = tk.Frame(self.root, padx=10, pady=10)
        self.main_frame.pack(fill=tk.BOTH, expand=True)

        # 
        self.select_button = tk.Button(self.main_frame, text="1. 选择要合并的 Excel 文件", command=self.select_files, height=2)
        self.select_button.pack(fill=tk.X, pady=5)

        # 
        self.list_frame = tk.Frame(self.main_frame)
        self.list_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        self.file_listbox = Listbox(self.list_frame)
        self.file_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.scrollbar = tk.Scrollbar(self.list_frame, orient=tk.VERTICAL)
        self.scrollbar.config(command=self.file_listbox.yview)
        self.scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.file_listbox.config(yscrollcommand=self.scrollbar.set)

        # 
        self.merge_button = tk.Button(self.main_frame, text="2. 开始合并", command=self.merge_files, height=2, state=tk.DISABLED)
        self.merge_button.pack(fill=tk.X, pady=5)

    def select_files(self):
        """打开文件对话框以选择文件"""
        # 打开文件对话框，允许选择多个 .xlsx 和 .xls 文件
        files = filedialog.askopenfilenames(
            title="请选择 Excel 文件",
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        
        if not files:
            return

        self.selected_files = list(files)
        
        # 更新列表框显示
        self.file_listbox.delete(0, tk.END)
        for f in self.selected_files:
            self.file_listbox.insert(tk.END, os.path.basename(f))

        # 如果选择了文件，则启用合并按钮
        if self.selected_files:
            self.merge_button.config(state=tk.NORMAL)
        else:
            self.merge_button.config(state=tk.DISABLED)

    def merge_files(self):
        """执行合并逻辑"""
        if not self.selected_files:
            messagebox.showwarning("没有文件", "请先选择要合并的 Excel 文件。" )
            return

        all_data_frames = []
        try:
            # 禁用按钮防止重复点击
            self.merge_button.config(state=tk.DISABLED)
            self.select_button.config(state=tk.DISABLED)
            self.root.update_idletasks() # 更新UI

            # 循环读取所有选择的文件
            for file_path in self.selected_files:
                df = pd.read_excel(file_path)
                all_data_frames.append(df)

            # 使用 concat 将所有数据行合并
            # ignore_index=True 会重新生成索引
            merged_df = pd.concat(all_data_frames, ignore_index=True)

            # 定义输出文件名
            output_filename = "合并后_output.xlsx"
            
            # 保存到新的 Excel 文件
            # index=False 表示不将 DataFrame 的索引写入到 Excel 文件中
            merged_df.to_excel(output_filename, index=False)

            messagebox.showinfo("成功", f"文件已成功合并！\n输出文件名为: {output_filename}")

        except Exception as e:
            messagebox.showerror("发生错误", f"处理文件时出错: \n{e}")
        finally:
            # 重新启用按钮
            self.select_button.config(state=tk.NORMAL)
            if self.selected_files:
                self.merge_button.config(state=tk.NORMAL)


if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelMergerApp(root)
    root.mainloop()
