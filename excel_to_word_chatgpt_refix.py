import os
import json
import time
import threading
import logging
from typing import Dict, Any, Optional, List

import pandas as pd
import requests
import tkinter as tk
from tkinter import filedialog, messagebox

from docx import Document
from docx.shared import Pt
from docx.enum.style import WD_STYLE_TYPE  # kept for compatibility; not required in this version


# ----------------------------
# Logging 生成方案日志
# ----------------------------
logging.basicConfig(
    level=logging.DEBUG,  # change to logging.INFO if too verbose
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[
        logging.FileHandler("excel_to_word.log", encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
logger = logging.getLogger(__name__)


# ----------------------------
# API Enhancement
# ----------------------------
DASHSCOPE_URL = "https://dashscope.aliyuncs.com/api/v1/services/aigc/text-generation/generation"


def enhance_description(
    text: str,
    api_key: str,
    session: requests.Session,
    cache: Dict[str, str],
    timeout_sec: int = 20,
    max_retries: int = 3,
) -> str:
    """
    Enhance a short description using DashScope (Qwen).
    - Thread-safe in sense of not touching UI.
    - Includes retry/backoff for 429/5xx.
    - Uses in-memory cache to avoid duplicate calls.
    """
    text = (text or "").strip()
    if not text:
        logger.warning("Empty content, skipping enhancement.")
        return text

    if text in cache:
        logger.debug("Cache hit for content enhancement.")
        return cache[text]

    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
    }

    prompt = (
        "将以下功能描述扩展为更详细、专业的描述，保持原有意思，字数控制在200-350字：\n"
        f"{text}\n\n"
        "请使用简洁、专业的语言，突出功能的技术性和应用场景。"
    )

    payload: Dict[str, Any] = {
        "model": "qwen-turbo",
        "input": {
            "messages": [
                {"role": "user", "content": prompt},
            ]
        },
        "parameters": {
            "result_format": "message",
            "max_tokens": 512,       # increased to avoid truncation
            "temperature": 0.7,
        },
    }

    logger.info("Enhancing content via API...")
    logger.debug("API payload: %s", json.dumps(payload, ensure_ascii=False, indent=2))

    last_error: Optional[str] = None

    for attempt in range(max_retries + 1):
        try:
            resp = session.post(
                DASHSCOPE_URL,
                headers=headers,
                json=payload,
                timeout=timeout_sec,
            )

            # Retry on rate limit or transient server errors
            if resp.status_code in (429, 500, 502, 503, 504):
                last_error = f"HTTP {resp.status_code}: {resp.text[:300]}"
                if attempt < max_retries:
                    backoff = 2 ** attempt
                    logger.warning(
                        "Transient error (%s). Retrying in %ss (attempt %s/%s).",
                        resp.status_code,
                        backoff,
                        attempt + 1,
                        max_retries,
                    )
                    time.sleep(backoff)
                    continue
                logger.error("Max retries reached. Using original content.")
                cache[text] = text
                return text

            resp.raise_for_status()
            result = resp.json()
            logger.debug("API response: %s", json.dumps(result, ensure_ascii=False, indent=2))

            choices = result.get("output", {}).get("choices", [])
            if not choices:
                logger.warning("No choices in API response, using original.")
                cache[text] = text
                return text

            message = choices[0].get("message", {})
            enhanced = (message.get("content") or "").strip()
            if not enhanced:
                logger.warning("Empty enhanced content, using original.")
                cache[text] = text
                return text

            cache[text] = enhanced
            logger.info("Enhancement success.")
            return enhanced

        except requests.exceptions.RequestException as e:
            last_error = str(e)
            if attempt < max_retries:
                backoff = 2 ** attempt
                logger.warning(
                    "Request error: %s. Retrying in %ss (attempt %s/%s).",
                    last_error,
                    backoff,
                    attempt + 1,
                    max_retries,
                )
                time.sleep(backoff)
                continue
            logger.error("API request failed after retries: %s", last_error)
            cache[text] = text
            return text

        except Exception as e:
            logger.exception("Unexpected error during enhancement: %s", str(e))
            cache[text] = text
            return text

    logger.error("Enhancement failed: %s", last_error or "unknown")
    cache[text] = text
    return text


# ----------------------------
# Word generation helpers
# ----------------------------
def add_heading_paragraph(doc: Document, text: str, level: int, font_name: str = "Arial") -> None:
    """
    Add a heading paragraph safely:
    - Clamp level to [1, 9]
    - Skip empty headings
    - Ensure font is set at run level for reliability
    """
    heading_text = (text or "").strip()
    if not heading_text:
        return

    clamped_level = max(1, min(9, level))
    style_name = f"Heading {clamped_level}"

    p = doc.add_paragraph(style=style_name)
    run = p.add_run(heading_text)
    run.font.name = font_name
    # Optional: set heading sizes (Word style already has sizes; keeping minimal to avoid surprises)
    # If you want custom sizes, you can set run.font.size here.


def add_body_paragraph(doc: Document, text: str, font_name: str = "Arial", font_size_pt: int = 11) -> None:
    body_text = (text or "").strip()
    if not body_text:
        return
    p = doc.add_paragraph()
    run = p.add_run(body_text)
    run.font.name = font_name
    run.font.size = Pt(font_size_pt)


def add_toc(doc: Document) -> None:
    """
    Add a Table of Contents at the beginning of the document.
    """
    # Add a paragraph for TOC
    toc_para = doc.add_paragraph()
    toc_run = toc_para.add_run()
    
    # Insert TOC field (Word will auto-generate based on headings)
    fldChar1 = toc_run._element
    instrText = type(fldChar1)(None)
    instrText.tag = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}instrText'
    instrText.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}space', 'preserve')
    instrText.text = 'TOC \\o "1-2" \\h \\z \\u'
    
    fldData = type(fldChar1)(None)
    fldData.tag = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fldData'
    
    fldChar2 = type(fldChar1)(None)
    fldChar2.tag = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fldChar'
    
    fldChar1.insert(0, instrText)
    fldChar1.insert(1, fldData)
    
    logger.info("Added Table of Contents to document")


# ----------------------------
# Excel -> Word worker (background thread)
# ----------------------------
def detect_index_column(columns: list) -> Optional[str]:
    """
    Detect and return the index/serial number column name.
    Common names: 序号, 编号, 序序号, index, id, 等.
    """
    index_keywords = ["序号", "编号", "序序号", "index", "id", "序", "#"]
    columns_lower = [str(c).lower() for c in columns]
    
    for col, col_lower in zip(columns, columns_lower):
        for keyword in index_keywords:
            if keyword.lower() in col_lower:
                logger.info("Detected index column: %s", col)
                return col
    return None


def detect_content_column(df: pd.DataFrame, heading_cols: list) -> str:
    """
    Auto-detect the content/description column.
    Priority: Last non-heading column, or the one with longest average text.
    """
    candidate_cols = [c for c in df.columns if c not in heading_cols]
    
    if not candidate_cols:
        raise ValueError("No suitable content column found.")
    
    if len(candidate_cols) == 1:
        logger.info("Using only remaining column as content: %s", candidate_cols[0])
        return candidate_cols[0]
    
    # Calculate average text length for each candidate
    best_col = candidate_cols[0]
    best_avg_len = 0
    
    for col in candidate_cols:
        avg_len = df[col].astype(str).str.len().mean()
        logger.debug("Column '%s' avg text length: %.1f", col, avg_len)
        if avg_len > best_avg_len:
            best_avg_len = avg_len
            best_col = col
    
    logger.info("Selected content column: %s (avg length: %.1f)", best_col, best_avg_len)
    return best_col


def excel_to_word_worker(
    root: tk.Tk,
    status_label: tk.Label,
    excel_path: str,
    output_path: str,
    content_col: str,
    api_key: str,
    use_enhance: bool,
) -> None:
    # UI helpers (thread-safe)
    def ui_set(text: str) -> None:
        root.after(0, lambda: status_label.config(text=text))

    def ui_info(title: str, msg: str) -> None:
        root.after(0, lambda: messagebox.showinfo(title, msg))

    def ui_error(title: str, msg: str) -> None:
        root.after(0, lambda: messagebox.showerror(title, msg))

    try:
        logger.info("Reading Excel: %s", excel_path)
        ui_set("读取Excel中...")

        df = pd.read_excel(excel_path)
        logger.info("Excel loaded. Rows=%s, Cols=%s", len(df), len(df.columns))

        # Normalize column names
        df.columns = [str(c).strip() for c in df.columns]
        columns = df.columns.tolist()

        # Auto-detect and exclude index column
        index_col = detect_index_column(columns)
        excluded_cols = {index_col} if index_col else set()
        
        # If content_col is not specified, auto-detect it
        heading_cols = [c for c in columns if c not in excluded_cols and c != content_col]
        
        if not content_col or content_col not in columns:
            logger.info("Content column not specified or invalid. Auto-detecting...")
            content_col = detect_content_column(df, heading_cols)
            ui_set(f"自动检测到内容列: {content_col}")
        
        # Re-calculate heading columns after knowing content column
        heading_cols = [c for c in columns if c != content_col and c != index_col]
        
        if not heading_cols:
            logger.warning("No heading columns found (after excluding content and index columns).")
            # If no heading columns, treat all non-content columns as single-level headings
            heading_cols = [c for c in columns if c != content_col and c != index_col]
            if not heading_cols and len(columns) > 1:
                heading_cols = [columns[0]]

        logger.info("Heading columns: %s | Content column: %s | Index column: %s", 
                    heading_cols, content_col, index_col)

        # Create a temporary document to collect content first
        doc_temp = Document()

        # API session & cache
        session = requests.Session()
        cache: Dict[str, str] = {}

        prev_headings = []

        total = len(df)
        for idx, row in df.iterrows():
            ui_set(f"正在处理第 {idx + 1}/{total} 行...")

            current_headings = [str(row[c]).strip() for c in heading_cols]
            content = str(row[content_col]).strip()

            # Common prefix length
            common = 0
            for cur, prev in zip(current_headings, prev_headings):
                if cur != prev:
                    break
                common += 1

            # Add headings (skip empties; clamp levels)
            for i in range(common, len(current_headings)):
                add_heading_paragraph(doc_temp, current_headings[i], level=i + 1, font_name="Arial")

            # Enhance content (optional)
            if content and use_enhance:
                content = enhance_description(
                    content,
                    api_key=api_key,
                    session=session,
                    cache=cache,
                    timeout_sec=20,
                    max_retries=3,
                )

            # Add body content
            if content:
                add_body_paragraph(doc_temp, content, font_name="Arial", font_size_pt=11)

            prev_headings = current_headings

        # Create final document with TOC at the beginning
        doc = Document()
        
        # Add title
        title_para = doc.add_paragraph()
        title_run = title_para.add_run("目录")
        title_run.font.name = "Arial"
        title_run.font.size = Pt(14)
        title_run.bold = True
        
        # Add TOC
        add_toc(doc)
        
        # Add page break
        doc.add_page_break()
        
        # Copy all content from temp document
        for element in doc_temp.element.body:
            doc.element.body.append(element)

        ui_set("保存Word中...")
        logger.info("Saving Word: %s", output_path)
        doc.save(output_path)

        ui_set("处理完成！")
        ui_info("成功", f"Word文档已保存为: {output_path}")
        logger.info("Done.")

    except Exception as e:
        logger.exception("Conversion failed: %s", str(e))
        ui_set("处理失败！")
        ui_error("错误", f"发生错误: {str(e)}")


# ----------------------------
# GUI
# ----------------------------
def create_gui() -> None:
    root = tk.Tk()
    root.title("Excel转Word工具（自动识别列，智能生成目录）")
    root.geometry("420x380")

    excel_path_var = tk.StringVar()
    api_key_var = tk.StringVar()
    use_enhance_var = tk.BooleanVar(value=True)

    tk.Label(root, text="选择Excel文件:").pack(pady=6)
    tk.Entry(root, textvariable=excel_path_var, width=48).pack(pady=4)

    def browse_excel() -> None:
        path = filedialog.askopenfilename(filetypes=[("Excel文件", "*.xlsx *.xls")])
        if path:
            excel_path_var.set(path)
            logger.info("Selected Excel: %s", path)

    tk.Button(root, text="浏览", command=browse_excel).pack(pady=4)

    tk.Label(root, text="输入阿里百炼API密钥 (可选):").pack(pady=6)
    tk.Entry(root, textvariable=api_key_var, width=48, show="*").pack(pady=4)

    tk.Checkbutton(root, text="使用百炼API增强描述", variable=use_enhance_var).pack(pady=8)

    status_label = tk.Label(root, text="等待开始...")
    status_label.pack(pady=8)

    def start_convert() -> None:
        excel_path = excel_path_var.get().strip()
        api_key = api_key_var.get().strip()
        use_enhance = bool(use_enhance_var.get())

        if not excel_path:
            messagebox.showwarning("警告", "请先选择Excel文件")
            return
        if not os.path.exists(excel_path):
            messagebox.showwarning("警告", "Excel文件不存在，请重新选择")
            return
        if use_enhance and not api_key:
            messagebox.showwarning("警告", "已勾选增强描述，请输入API密钥")
            return

        output_path = os.path.splitext(excel_path)[0] + ".docx"
        status_label.config(text="开始处理...")

        # Pass empty string for content_col to trigger auto-detection
        t = threading.Thread(
            target=excel_to_word_worker,
            args=(root, status_label, excel_path, output_path, "", api_key, use_enhance),
            daemon=True,
        )
        t.start()

    tk.Button(root, text="转换为Word", command=start_convert).pack(pady=18)

    root.mainloop()


if __name__ == "__main__":
    logger.info("Program start.")
    create_gui()