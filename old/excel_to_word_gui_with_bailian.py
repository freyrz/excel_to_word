import pandas as pd
from docx import Document
from docx.shared import Pt
from docx.enum.style import WD_STYLE_TYPE
import tkinter as tk
from tkinter import filedialog, messagebox
import os
import requests
import json
import logging
import threading
from datetime import datetime

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('excel_to_word.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

def enhance_description(description, api_key):
    """使用阿里云百炼API丰富描述内容"""
    # sk-8a8677e76a47452bae64da2f038fa6a3
    logger.info(f"开始增强描述: {description[:50]}...")
    try:
        url = "https://dashscope.aliyuncs.com/api/v1/services/aigc/text-generation/generation"
        headers = {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json"
        }
        prompt = (
            f"将以下功能描述扩展为更详细、专业的描述，保持原有意思，字数控制在100-150字：\n"
            f"{description}\n\n"
            "请使用简洁、专业的语言，突出功能的技术性和应用场景。"
        )
        payload = {
            "model": "qwen-turbo",
            "input": {
                "messages": [
                    {"role": "user", "content": prompt}
                ]
            },
            "parameters": {
                "result_format": "message",
                "max_tokens": 200,
                "temperature": 0.7
            }
        }
        response = requests.post(url, headers=headers, json=payload, timeout=10)
        response.raise_for_status()
        result = response.json()
        enhanced = result.get("output", {}).get("choices", [{}])[0].get("message", {}).get("content", description).strip()
        logger.info("描述增强成功")
        return enhanced
    except Exception as e:
        logger.error(f"增强描述失败，使用原始描述: {str(e)}")
        return description

def excel_to_word(excel_file, word_file, content_column, api_key, status_label):
    try:
        logger.info(f"开始处理Excel文件: {excel_file}")
        # 读取Excel文件
        logger.info("读取Excel文件...")
        df = pd.read_excel(excel_file)
        logger.info(f"Excel文件读取完成，行数: {len(df)}")
        
        # 向前填充空值（处理合并单元格逻辑）
        df = df.ffill(axis=0)
        df = df.fillna('')
        
        # 创建Word文档
        doc = Document()
        
        # 定义样式
        styles = doc.styles
        heading_styles = ['Heading 1', 'Heading 2', 'Heading 3', 'Heading 4', 'Heading 5']
        for i, style_name in enumerate(heading_styles):
            if style_name not in styles:
                style = styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
                style.font.size = Pt(14 - i * 2)
                style.font.name = 'Arial'
        
        # 获取列名
        columns = df.columns.tolist()
        if content_column not in columns:
            raise ValueError(f"指定的内容列 '{content_column}' 不存在于Excel表格中")
        heading_columns = [col for col in columns if col != content_column]
        logger.info(f"目录列: {heading_columns}, 内容列: {content_column}")
        
        # 遍历每一行
        previous_headings = []
        for idx, row in df.iterrows():
            status_label.config(text=f"正在处理第 {idx+1}/{len(df)} 行...")
            logger.info(f"处理第 {idx+1} 行")
            current_headings = [str(row[col]).strip() for col in heading_columns]
            content = str(row[content_column]).strip()
            
            # 增强内容描述
            if content:
                content = enhance_description(content, api_key)
            
            # 确定公共前缀长度
            common_prefix_length = 0
            for i, (curr, prev) in enumerate(zip(current_headings, previous_headings)):
                if curr != prev:
                    break
                common_prefix_length += 1
            
            # 添加标题
            for i in range(common_prefix_length, len(current_headings)):
                doc.add_paragraph(current_headings[i], style=heading_styles[i])
                logger.info(f"添加标题 (层级 {i+1}): {current_headings[i]}")
            logger.info(f"添加内容")
            # 添加内容
            if content:
                content_para = doc.add_paragraph(content)
                content_para.style = doc.styles['Normal']
                content_para.style.font.size = Pt(11)
                content_para.style.font.name = 'Arial'
                logger.info(f"添加内容: {content[:50]}...")
            
            previous_headings = current_headings
        
        # 保存Word文档
        logger.info(f"保存Word文档: {word_file}")
        doc.save(word_file)
        status_label.config(text="处理完成！")
        messagebox.showinfo("成功", f"Word文档已保存为: {word_file}")
        logger.info("转换完成")
    
    except Exception as e:
        logger.error(f"转换失败: {str(e)}")
        status_label.config(text="处理失败！")
        messagebox.showerror("错误", f"发生错误: {str(e)}")

def create_gui():
    root = tk.Tk()
    root.title("Excel转Word工具（带百炼描述增强）")
    root.geometry("400x350")

    # Excel文件选择
    tk.Label(root, text="选择Excel文件:").pack(pady=5)
    excel_file_var = tk.StringVar()
    tk.Entry(root, textvariable=excel_file_var, width=40).pack(pady=5)
    
    def browse_file():
        file_path = filedialog.askopenfilename(filetypes=[("Excel文件", "*.xlsx *.xls")])
        if file_path:
            excel_file_var.set(file_path)
            logger.info(f"选择了Excel文件: {file_path}")
    
    tk.Button(root, text="浏览", command=browse_file).pack(pady=5)

    # 内容列名输入
    tk.Label(root, text="输入内容列名:").pack(pady=5)
    content_column_var = tk.StringVar()
    tk.Entry(root, textvariable=content_column_var, width=40).pack(pady=5)

    # API密钥输入
    tk.Label(root, text="输入阿里百炼API密钥:").pack(pady=5)
    api_key_var = tk.StringVar()
    tk.Entry(root, textvariable=api_key_var, width=40, show="*").pack(pady=5)

    # 状态标签
    status_label = tk.Label(root, text="等待开始...")
    status_label.pack(pady=5)

    # 转换按钮
    def convert():
        excel_file = excel_file_var.get()
        content_column = content_column_var.get().strip()
        api_key = api_key_var.get().strip()
        if not excel_file:
            messagebox.showwarning("警告", "请先选择Excel文件")
            logger.warning("未选择Excel文件")
            return
        if not content_column:
            messagebox.showwarning("警告", "请输入内容列名")
            logger.warning("未输入内容列名")
            return
        if not api_key:
            messagebox.showwarning("警告", "请输入阿里百炼API密钥")
            logger.warning("未输入API密钥")
            return
        word_file = os.path.splitext(excel_file)[0] + ".docx"
        status_label.config(text="开始处理...")
        # 使用线程运行转换，避免GUI冻结
        threading.Thread(target=excel_to_word, args=(excel_file, word_file, content_column, api_key, status_label), daemon=True).start()

    tk.Button(root, text="转换为Word", command=convert).pack(pady=20)

    root.mainloop()

if __name__ == "__main__":
    logger.info("程序启动")
    create_gui()