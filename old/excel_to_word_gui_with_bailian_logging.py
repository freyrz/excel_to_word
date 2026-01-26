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

# 配置日志
logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('excel_to_word.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

def enhance_description(description, api_key):
    """使用阿里云百炼API丰富描述内容"""
    logger.info(f"开始增强描述: {description[:50]}...")
    if not description:
        logger.warning("描述为空，跳过增强")
        return description
    try:
        url = "https://dashscope.aliyuncs.com/api/v1/services/aigc/text-generation/generation"
        headers = {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json"
        }
        prompt = (
            f"将以下功能描述扩展为更详细、专业的描述，保持原有意思，字数控制在200-350字：\n"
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
        logger.debug(f"发送API请求: {json.dumps(payload, ensure_ascii=False, indent=2)}")
        response = requests.post(url, headers=headers, json=payload, timeout=20)
        response.raise_for_status()
        result = response.json()
        logger.debug(f"API响应: {json.dumps(result, ensure_ascii=False, indent=2)}")
        
        choices = result.get("output", {}).get("choices", [])
        if not choices:
            logger.warning("API响应中无choices字段，使用原始描述")
            return description
        message = choices[0].get("message", {})
        enhanced = message.get("content", description).strip()
        if not enhanced:
            logger.warning("API响应中无有效内容，使用原始描述")
            return description
        logger.info("描述增强成功")
        return enhanced
    except requests.exceptions.HTTPError as e:
        logger.error(f"API HTTP错误: {str(e)}，响应: {e.response.text if e.response else '无响应'}")
        return description
    except requests.exceptions.RequestException as e:
        logger.error(f"API调用失败: {str(e)}")
        return description
    except Exception as e:
        logger.error(f"增强描述失败: {str(e)}")
        return description

def excel_to_word(excel_file, word_file, content_column, api_key, use_enhance, status_label):
    try:
        logger.info(f"开始处理Excel文件: {excel_file}")
        # 读取Excel文件
        logger.info("读取Excel文件...")
        df = pd.read_excel(excel_file)
        logger.info(f"Excel文件读取完成，行数: {len(df)}")
        
        # 检查重复行
        logger.info(f"检查重复行...")
        duplicates = df.duplicated().sum()
        if duplicates > 0:
            logger.warning(f"发现 {duplicates} 行重复数据，请检查Excel文件")
        
        # 向前填充空值（处理合并单元格逻辑）
        df = df.ffill(axis=0)
        df = df.fillna('')
        
        # 创建Word文档
        doc = Document()
        
        # 定义样式
        styles = doc.styles
        heading_styles = [f'Heading {i}' for i in range(1, 10)]  # Heading 1 to Heading 9
        max_heading_level = len(heading_styles) - 1
        for i, style_name in enumerate(heading_styles):
            if style_name not in styles:
                style = styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
                style.font.size = Pt(15 - i)
                style.font.name = 'Arial'
                style.font.bold = True
        
        # 获取列名并排除“序号”列
        df.columns = [col.strip() for col in df.columns]
        columns = df.columns.tolist()
        if content_column not in columns:
            raise ValueError(f"指定的内容列 '{content_column}' 不存在于Excel表格中")
        heading_columns = [col for col in columns if col != content_column and col != '序号']
        logger.info(f"目录列: {heading_columns}, 内容列: {content_column}")
        
        # 检查标题列数是否超限
        if len(heading_columns) > len(heading_styles):
            logger.warning(f"标题列数 ({len(heading_columns)}) 超过最大支持层级 ({len(heading_styles)})，将截断")
            heading_columns = heading_columns[:len(heading_styles)]
        
        # 遍历每一行
        previous_headings = []
        for idx, row in df.iterrows():
            status_label.config(text=f"正在处理第 {idx+1}/{len(df)} 行...")
            root.update()
            logger.info(f"处理第 {idx+1} 行，原始数据: {row.to_dict()}")
            current_headings = [str(row[col]).strip() for col in heading_columns]
            content = str(row[content_column]).strip()
            
            # 增强内容描述
            if content and use_enhance:
                content = enhance_description(content, api_key)
            
            # 确定公共前缀长度
            common_prefix_length = 0
            for i, (curr, prev) in enumerate(zip(current_headings, previous_headings)):
                if curr != prev:
                    break
                common_prefix_length += 1
            
            # 添加标题
            for i in range(common_prefix_length, len(current_headings)):
                if i > max_heading_level:
                    logger.warning(f"标题层级 {i+1} 超过最大支持层级 {len(heading_styles)}，忽略")
                    continue
                doc.add_paragraph(current_headings[i], style=heading_styles[i])
                logger.info(f"添加标题 (层级 {i+1}): {current_headings[i]}")
            
            # 添加内容（确保只添加一次）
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
    global root
    root = tk.Tk()
    root.title("Excel转Word工具（带百炼描述增强）")
    root.geometry("400x400")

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

    # 是否增强描述
    use_enhance_var = tk.BooleanVar(value=True)
    tk.Checkbutton(root, text="使用百炼API增强描述", variable=use_enhance_var).pack(pady=5)

    # 状态标签
    status_label = tk.Label(root, text="等待开始...")
    status_label.pack(pady=5)

    # 转换按钮
    def convert():
        excel_file = excel_file_var.get()
        content_column = content_column_var.get().strip()
        api_key = api_key_var.get().strip()
        use_enhance = use_enhance_var.get()
        if not excel_file:
            messagebox.showwarning("警告", "请先选择Excel文件")
            logger.warning("未选择Excel文件")
            return
        if not content_column:
            messagebox.showwarning("警告", "请输入内容列名")
            logger.warning("未输入内容列名")
            return
        if use_enhance and not api_key:
            messagebox.showwarning("警告", "请输入阿里百炼API密钥")
            logger.warning("未输入API密钥")
            return
        word_file = os.path.splitext(excel_file)[0] + ".docx"
        status_label.config(text="开始处理...")
        threading.Thread(target=excel_to_word, args=(excel_file, word_file, content_column, api_key, use_enhance, status_label), daemon=True).start()

    tk.Button(root, text="转换为Word", command=convert).pack(pady=20)

    root.mainloop()

if __name__ == "__main__":
    logger.info("程序启动")
    create_gui()