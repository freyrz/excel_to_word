import pandas as pd
from tkinter import filedialog, messagebox, simpledialog
import tkinter as tk
from tkinter import ttk  # 导入 ttk 来使用 Treeview
from docx import Document
import os


def extract_directory_tree(docx_file):
    """
    读取文档，提取所有目录，并构建一个目录树（包括系统、模块等）。
    """
    doc = Document(docx_file)
    directory_tree = {}
    system_name = ""
    module_name = ""
    
    # 假设文档中的目录级别是 1 到 3（Heading 1, Heading 2, Heading 3）
    for para in doc.paragraphs:
        if para.style.name == 'Heading 1':  # 系统名称（一级标题）
            system_name = para.text.strip()
            directory_tree[system_name] = {'modules': {}, 'sub_modules': []}
        elif para.style.name == 'Heading 2':  # 二级模块名称（标题二）
            module_name = para.text.strip()
            directory_tree[system_name]['modules'][module_name] = []
        elif para.style.name == 'Heading 3':  # 三级模块名称（标题三）
            sub_module_name = para.text.strip()
            directory_tree[system_name]['modules'][module_name].append(sub_module_name)

    return directory_tree


def display_directory_tree_in_treeview(directory_tree, treeview):
    """
    将目录树展示在 Treeview 控件中。
    """
    for system, details in directory_tree.items():
        system_item = treeview.insert('', 'end', text=system, open=True)
        for module, submodules in details['modules'].items():
            module_item = treeview.insert(system_item, 'end', text=module)
            for submodule in submodules:
                treeview.insert(module_item, 'end', text=submodule)


def generate_quote_for_node(directory_tree, selected_system, selected_module):
    """
    生成选定节点（系统和模块）下的报价单。
    对于二级模块，合计其下所有三级模块的数量。
    """
    # 提取系统和模块数据
    selected_data = directory_tree[selected_system]['modules'][selected_module]
    project_data = []

    # 假设每个模块下的单价和数量（这里使用假数据，你可以根据实际需求调整）
    unit_price = 1000
    total_quantity = len(selected_data) * 5  # 假设每个模块有5个数量

    # 合计该二级模块下的子模块
    for sub_module in selected_data:
        project_data.append({
            "Submodule": sub_module,
            "Unit Price": unit_price,
            "Quantity": 5,
            "Total Price": unit_price * 5
        })

    # 合计显示二级模块的总价格
    total_price = unit_price * total_quantity
    project_data.append({
        "Submodule": "合计",
        "Unit Price": unit_price,
        "Quantity": total_quantity,
        "Total Price": total_price
    })

    return project_data


def fill_quote_template(project_data, save_directory):
    """
    根据提取的数据，生成报价单，并保存到指定目录。
    """
    columns = ["Submodule", "Unit Price", "Quantity", "Total Price"]
    df = pd.DataFrame(columns=columns)

    # 填充数据
    for data in project_data:
        df = pd.concat([df, pd.DataFrame([data])], ignore_index=True)

    # 生成 Excel 文件路径
    output_file = os.path.join(save_directory, "Updated_报价单.xlsx")

    # 保存报价单到 Excel 文件
    df.to_excel(output_file, index=False)
    return output_file


def choose_directory_and_generate_quote():
    """
    让用户选择项目方案文件，然后展示目录树，选择节点生成报价单
    """
    root = tk.Tk()
    root.withdraw()  # 隐藏主窗口

    # 选择项目方案文件
    docx_file = filedialog.askopenfilename(title="选择项目方案文件", filetypes=[("Word文件", "*.docx")])
    if not docx_file:
        messagebox.showerror("错误", "未选择项目方案文件!")
        return

    # 获取 Word 文件所在的目录
    save_directory = os.path.dirname(docx_file)

    # 读取目录树
    directory_tree = extract_directory_tree(docx_file)

    # 创建一个新的窗口来显示 Treeview
    window = tk.Tk()
    window.title("选择系统和模块")

    # 创建 Treeview 控件
    treeview = ttk.Treeview(window)
    treeview.pack(fill='both', expand=True)

    # 展示目录树
    display_directory_tree_in_treeview(directory_tree, treeview)

    # 添加选择按钮
    def on_select():
        selected_item = treeview.selection()[0]
        selected_node = treeview.item(selected_item, 'text')

        # 判断选中的节点是系统、模块还是子模块
        parent_item = treeview.parent(selected_item)
        if parent_item == '':
            selected_system = selected_node
            selected_module = None
        else:
            selected_system = treeview.item(parent_item, 'text')
            selected_module = selected_node

        if selected_module:
            # 生成报价单数据
            project_data = generate_quote_for_node(directory_tree, selected_system, selected_module)

            # 根据方案数据填充报价单，并保存在相同目录下
            output_file = fill_quote_template(project_data, save_directory)
            messagebox.showinfo("完成", f"报价单已生成并保存为 {output_file}")
        else:
            messagebox.showerror("错误", "请选择模块！")

    select_button = tk.Button(window, text="选择并生成报价单", command=on_select)
    select_button.pack()

    window.mainloop()


# 启动程序



if __name__ == "__main__":
    choose_directory_and_generate_quote()
