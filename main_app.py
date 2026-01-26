import tkinter as tk
from tkinter import ttk
from old.excel_to_word_gui_with_bailian_logging import create_gui as create_excel_to_word_gui
from old.baojia import choose_directory_and_generate_quote as create_quote_gui

def main():
    # 创建主窗口
    root = tk.Tk()
    root.title("多功能工具集")
    root.geometry("300x150")

    main_frame = ttk.Frame(root, padding="20 20 20 20")
    main_frame.pack(fill=tk.BOTH, expand=True)

    main_frame.columnconfigure(0, weight=1)

    btn_excel_to_word = ttk.Button(main_frame, text="功能清单转Word方案", command=create_excel_to_word_gui)
    btn_excel_to_word.grid(row=0, column=0, pady=10, sticky="ew")

    btn_generate_quote = ttk.Button(main_frame, text="方案生成报价单", command=create_quote_gui)
    btn_generate_quote.grid(row=1, column=0, pady=10, sticky="ew")

    root.mainloop()

if __name__ == "__main__":
    main()
