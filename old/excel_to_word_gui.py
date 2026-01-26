import pandas as pd
from docx import Document
from docx.shared import Pt
from docx.enum.style import WD_STYLE_TYPE
import tkinter as tk
from tkinter import filedialog, messagebox
import os

def excel_to_word(excel_file, word_file, content_column):
    try:
        # 读取Excel文件
        df = pd.read_excel(excel_file)
        
        # 向前填充空值（处理合并单元格逻辑）
        df = df.ffill(axis=0)
        
        # 替换剩余NaN为空字符串
        df = df.fillna('')
        
        # 创建Word文档
        doc = Document()
        
        # 定义样式
        styles = doc.styles
        heading_styles = ['Heading 1', 'Heading 2', 'Heading 3', 'Heading 4', 'Heading 5']
        
        # 确保需要的标题样式存在
        for i, style_name in enumerate(heading_styles):
            if style_name not in styles:
                style = styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
                style.font.size = Pt(14 - i * 2)  # 字体大小递减
                style.font.name = 'Arial'
        
        # 获取列名（最后一列为内容列）
        columns = df.columns.tolist()
        if content_column not in columns:
            raise ValueError(f"指定的内容列 '{content_column}' 不存在于Excel表格中")
        
        # 目录列（除去内容列）
        heading_columns = [col for col in columns if col != content_column]
        
        # 用于跟踪当前的目录层级
        previous_headings = []
        
        # 遍历每一行
        for _, row in df.iterrows():
            current_headings = [str(row[col]).strip() for col in heading_columns]
            content = str(row[content_column]).strip()
            
            # 确定当前行与上一行的公共前缀长度
            common_prefix_length = 0
            for i, (curr, prev) in enumerate(zip(current_headings, previous_headings)):
                if curr != prev:
                    break
                common_prefix_length += 1
            
            # 为每一级目录添加标题
            for i in range(common_prefix_length, len(current_headings)):
                doc.add_paragraph(current_headings[i], style=heading_styles[i])
            
            # 添加非空内容
            if content:
                content_para = doc.add_paragraph(content)
                content_para.style = doc.styles['Normal']
                content_para.style.font.size = Pt(11)
                content_para.style.font.name = 'Arial'
            
            # 更新上一行的目录
            previous_headings = current_headings
        
        # 保存Word文档
        doc.save(word_file)
        messagebox.showinfo("成功", f"Word文档已保存为: {word_file}")
    
    except Exception as e:
        messagebox.showerror("错误", f"发生错误: {str(e)}")

def create_gui():
    root = tk.Tk()
    root.title("Excel转Word工具")
    root.geometry("400x200")

    # Excel文件选择
    tk.Label(root, text="选择Excel文件:").pack(pady=5)
    excel_file_var = tk.StringVar()
    tk.Entry(root, textvariable=excel_file_var, width=40).pack(pady=5)
    
    def browse_file():
        file_path = filedialog.askopenfilename(filetypes=[("Excel文件", "*.xlsx *.xls")])
        if file_path:
            excel_file_var.set(file_path)
    
    tk.Button(root, text="浏览", command=browse_file).pack(pady=5)

    # 内容列名输入
    tk.Label(root, text="输入内容列名:").pack(pady=5)
    content_column_var = tk.StringVar()
    tk.Entry(root, textvariable=content_column_var, width=40).pack(pady=5)

    # 转换按钮
    def convert():
        excel_file = excel_file_var.get()
        content_column = content_column_var.get().strip()
        if not excel_file:
            messagebox.showwarning("警告", "请先选择Excel文件")
            return
        if not content_column:
            messagebox.showwarning("警告", "请输入内容列名")
            return
        word_file = os.path.splitext(excel_file)[0] + ".docx"  # 输出Word文件名为Excel文件名+.docx
        excel_to_word(excel_file, word_file, content_column)

    tk.Button(root, text="转换为Word", command=convert).pack(pady=20)

    root.mainloop()

if __name__ == "__main__":
    create_gui()