import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, simpledialog
import configparser
import json
import os
import sys
import threading
import logging

import Mapping as ConfMap
import CollectCSV_Dev as CCSV

EXE_PATH = os.path.dirname(os.path.abspath(sys.argv[0]))

#日志 Handler：把日志刷到 Tkinter Text
class TextHandler(logging.Handler):
    """日志 Handler：把日志刷到 Tkinter Text"""
    
    def __init__(self, text_widget, max_lines=1000):
        super().__init__()
        self.text_widget = text_widget
        self.max_lines = max_lines  # 限制日志行数防止内存溢出
        self.setFormatter(logging.Formatter(
            "%(asctime)s [%(levelname)s]: %(message)s", 
            datefmt='%Y-%m-%d %H:%M:%S'
        ))

    def emit(self, record):
        try:
            msg = self.format(record)
            
            def append():
                # 添加颜色编码
                self.text_widget.configure(state='normal')
                
                # 限制日志行数
                lines = int(self.text_widget.index('end-1c').split('.')[0])
                if lines > self.max_lines:
                    self.text_widget.delete('1.0', f'{lines - self.max_lines}.0')
                
                # 根据级别添加不同颜色
                if record.levelno >= logging.ERROR:
                    tag = "error"
                elif record.levelno >= logging.WARNING:
                    tag = "warning"
                elif record.levelno >= logging.INFO:
                    tag = "info"
                else:
                    tag = "debug"
                
                self.text_widget.insert(tk.END, msg + '\n', tag)
                self.text_widget.configure(state='disabled')
                self.text_widget.yview(tk.END)
            
            self.text_widget.after(0, append)
        except Exception:
            pass  # 避免日志记录本身出错

# 创建一个自定义的Combobox类，封装映射逻辑：
class MappedCombobox(ttk.Combobox):
    def __init__(self, parent, value_mapping, **kwargs):
        """
        value_mapping: 实际值到显示文本的映射，如 {'first': '最早', 'last': '最新'}
        """
        self.value_mapping = value_mapping
        self.display_mapping = {v: k for k, v in value_mapping.items()}
        
        # 显示用户友好的文本
        display_values = list(self.value_mapping.values())
        super().__init__(parent, values=display_values, **kwargs)
    
    def set_actual_value(self, actual_value):
        """设置实际值"""
        if actual_value in self.value_mapping:
            self.set(self.value_mapping[actual_value])
    
    def get_actual_value(self):
        """获取实际值"""
        display_text = self.get()
        return self.display_mapping.get(display_text, list(self.value_mapping.keys())[0])

# GUI
class CSVSummaryGUI:

    Geometry_Width = 890
    Geometry_Heigh = 850
    str_Space = " " * 50

    def __init__(self, root):
        self.root = root
        self.root.title("测试项CSV文件汇总工具 V2.1.1")
        self.root.geometry(f"{self.Geometry_Width}x{self.Geometry_Heigh}")

        # 设置程序Logo
        icon_path = os.path.join(EXE_PATH,"AAC_Logo.ico")
        icon_path2 = os.path.join(EXE_PATH, "_internal", "AAC_Logo.ico")
        if os.path.exists(icon_path):
            self.root.iconbitmap(icon_path)
        elif os.path.exists(icon_path2):
            self.root.iconbitmap(icon_path2)
        
        # 日志先初始化，后面再把 Handler 绑到 Text
        self.logger = logging.getLogger()
        self.logger.setLevel(logging.INFO)

        # 程序运行状态
        self.is_running = False
        self.stop_requested = False
        
        # 配置文件路径
        self.ini_path = "_1_Configurations.ini"
        self.json_path = "_2_CSVFiles.json"
        
        # 配置数据
        self.ini_data = None
        self.json_data = None
        
        # 加载配置文件
        self.load_config_files()
        
        # 创建界面
        self.create_widgets()
        
        # 初始化显示配置
        self.display_ini_config()
        self.display_json_config()
        
        # 更新控件状态
        self.update_widgets_state()

    def load_config_files(self):
        """加载配置文件"""
        # 加载INI文件 (GB2312编码)
        self.ini_data = configparser.ConfigParser(inline_comment_prefixes=(';', '#'))
        if os.path.exists(self.ini_path):
            try:
                with open(self.ini_path, 'r', encoding='gb2312') as f:
                    self.ini_data.read_file(f)
            except UnicodeDecodeError:
                # 如果GB2312解码失败，尝试其他编码
                with open(self.ini_path, 'r', encoding='utf-8') as f:
                    self.ini_data.read_file(f)
        else:
            # 创建默认INI配置
            self.create_default_ini()
        
        # 加载JSON文件 (UTF-8编码)
        if os.path.exists(self.json_path):
            with open(self.json_path, 'r', encoding='utf-8') as f:
                self.json_data = json.load(f)
        else:
            # 创建默认JSON配置
            self.create_default_json()
    
    def create_default_ini(self):
        """创建默认INI配置"""
        self.ini_data['Directory'] = {
            'source_path': './source',
            'output_path': './output'
        }
        self.ini_data['Setting'] = {
            'skip_empty_lines': 'True',
            'overwrite_existing': 'False',
            'include_subfolders': 'True',
            'create_backup': 'False',
            'verbose_logging': 'True'
        }
        self.ini_data['Header'] = {
            'id_column': 'ID',
            'name_column': 'Name',
            'value_column': 'Value'
        }
        self.ini_data['Switch'] = {
            'enable_validation': 'True',
            'enable_logging': 'False',
            'enable_notifications': 'True',
            'processing_modes': 'standard,extended,validation'
        }
        
        with open(self.ini_path, 'w', encoding='gb2312') as f:
            self.ini_data.write(f)
    
    def create_default_json(self):
        """创建默认JSON配置"""
        self.json_data = {
            "FileName_TestItem": [
                "item1",
                "item2"
            ]
        }
        
        with open(self.json_path, 'w', encoding='utf-8') as f:
            json.dump(self.json_data, f, indent=4, ensure_ascii=False)
    
    def create_widgets(self):
        """创建界面组件"""
        # 主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 配置网格权重
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(0, weight=1)
        
        # 创建标签页
        self.create_notebook(main_frame)
    
    def create_notebook(self, parent):
        """创建标签页"""
        self.notebook = ttk.Notebook(parent)
        self.notebook.pack(fill=tk.BOTH, expand=True)
        
        # 创建各个标签页
        self.setup_config_tab()
        self.setup_log_tab()
        self.setup_help_tab()
    
    def setup_config_tab(self):
        """配置信息标签页"""
        self.config_frame = ttk.Frame(self.notebook, padding="5")
        self.notebook.add(self.config_frame, text="配置信息")
        
        # 创建配置按钮区域
        self.create_config_buttons(self.config_frame)
        
        # 创建上下两个部分
        self.paned_window = ttk.PanedWindow(self.config_frame, orient=tk.VERTICAL)
        self.paned_window.pack(fill=tk.BOTH, expand=True)
        
        # INI配置部分
        ini_frame = ttk.LabelFrame(self.paned_window, text="INI配置", padding="5")
        self.paned_window.add(ini_frame, weight=85)
        
        # JSON配置部分
        json_frame = ttk.LabelFrame(self.paned_window, text="JSON配置", padding="5")
        self.paned_window.add(json_frame, weight=15)
        
        # 设置INI配置区域
        self.setup_ini_frame(ini_frame)
        
        # 设置JSON配置区域
        self.setup_json_frame(json_frame)
    
    def create_config_buttons(self, parent):
        """创建配置信息标签页的按钮"""
        self.config_buttons_frame = ttk.Frame(parent)
        self.config_buttons_frame.pack(fill=tk.X, pady=5)
        
        buttons = [
            ("保存配置", self.save_config),
            ("保存并运行", self.save_and_run),
            ("取消修改", self.cancel_changes)
        ]
        
        for i, (text, command) in enumerate(buttons):
            btn = ttk.Button(self.config_buttons_frame, text=text, command=command)
            btn.grid(row=0, column=i, padx=5)
    
    def setup_ini_frame(self, parent):
        """设置INI配置区域"""
        # 创建滚动框架
        canvas = tk.Canvas(parent)
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        self.ini_scroll_frame = ttk.Frame(canvas)
        
        self.ini_scroll_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=self.ini_scroll_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # 存储INI输入字段的引用
        self.ini_entries = {}
    
    def setup_json_frame(self, parent):
        """设置JSON配置区域"""
        # 创建顶部按钮
        button_frame = ttk.Frame(parent)
        button_frame.pack(fill=tk.X, pady=5)
        
        self.add_json_btn = ttk.Button(button_frame, text="添加项", command=self.add_json_item)
        self.add_json_btn.pack(side=tk.LEFT, padx=5)
        
        self.del_json_btn = ttk.Button(button_frame, text="删除选中", command=self.delete_json_item)
        self.del_json_btn.pack(side=tk.LEFT, padx=5)
        
        self.up_json_btn = ttk.Button(button_frame, text="上移", command=self.move_json_item_up)
        self.up_json_btn.pack(side=tk.LEFT, padx=5)
        
        self.down_json_btn = ttk.Button(button_frame, text="下移", command=self.move_json_item_down)
        self.down_json_btn.pack(side=tk.LEFT, padx=5)
        
        # 创建Treeview框架
        tree_frame = ttk.Frame(parent)
        tree_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建Treeview和滚动条
        self.json_tree = ttk.Treeview(tree_frame, columns=("No.", "Test Item"), show="headings", height=10)
        
        # 设置表头
        self.json_tree.heading("No.", text="No.")
        self.json_tree.heading("Test Item", text="Test Item")
        
        # 设置列宽
        self.json_tree.column("No.", width=50, anchor="center")
        self.json_tree.column("Test Item", width=850, anchor="w")
        
        scrollbar = ttk.Scrollbar(tree_frame, orient="vertical", command=self.json_tree.yview)
        self.json_tree.configure(yscrollcommand=scrollbar.set)
        
        self.json_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 绑定双击事件用于编辑
        self.json_tree.bind("<Double-Button-1>", self.edit_json_item)
    
    def setup_log_tab(self):
        """运行日志标签页"""
        self.log_frame = ttk.Frame(self.notebook, padding="5")
        self.notebook.add(self.log_frame, text="运行日志")
        
        # 顶部按钮区
        btn_frame = ttk.Frame(self.log_frame)
        btn_frame.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Button(btn_frame, text="清空日志", command=self.clear_log).pack(side=tk.RIGHT)

        # 增强的文本区域
        self.log_text = scrolledtext.ScrolledText(
            self.log_frame, 
            wrap=tk.WORD, 
            width=80, 
            height=30,
            font=("Consolas", 10),
            bg='#f5f5f5'
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)
        self.log_text.config(state=tk.DISABLED)
        
        # 配置颜色标签
        self.log_text.tag_config("error", foreground="#FF0000")
        self.log_text.tag_config("warning", foreground="#FF00FF")
        self.log_text.tag_config("info", foreground="#000000")
        self.log_text.tag_config("debug", foreground="#0000FF")
        
        # 添加TextHandler
        text_handler = TextHandler(self.log_text)
        text_handler.setLevel(logging.DEBUG)
        self.logger.addHandler(text_handler)

    def clear_log(self):
        """清空日志框"""
        self.log_text.config(state=tk.NORMAL)
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state=tk.DISABLED)

    def setup_help_tab(self):
        """功能说明标签页"""
        self.help_frame = ttk.Frame(self.notebook, padding="5")
        self.notebook.add(self.help_frame, text="功能说明")

        # 用 tk.Text 做富文本显示
        Font_ENG = "Times New Roman"
        Font_CHN = "宋体"
        help_text = tk.Text(
            self.help_frame,
            wrap='word',
            padx=10, pady=10,
            bd=0,  # 无边框
            highlightthickness=0,
            spacing1=2,  # 行间距
            font=(Font_ENG, 12),
            state='normal',
            bg='white'
        )

        # 定义样式
        help_text.tag_configure('bold', font=(Font_ENG, 12, 'bold'))
        help_text.tag_configure('title_2', font=(Font_ENG, 12, 'bold'), foreground="#004D6D")
        help_text.tag_configure('warning', font=(Font_ENG, 12, 'bold'), foreground='red')
        help_text.tag_configure('title', font=(Font_ENG, 14, 'bold'), foreground="#004D6D")

        # 一段一段插入，同时指定 tag
        def insert(txt, *tags):
            help_text.insert('end', txt, tags)

        insert('CSV文件汇总工具使用说明与注意事项~\n\n', 'title')

        insert('Step 1: ', 'title_2')
        insert('在同一目录下新建2个文件夹路径分别用于存储"原始数据"和"汇总处理后数据"；\n\n')

        insert('Step 2: ', 'title_2')
        insert('在JSON配置框内设置所需汇总数据的CSV文件名称，建议复制完整CSV文件名称然后仅删除开头的编号；\n')
        insert('    > 例如"_P08FX10_DoThink_Image_V2_MiSFR_VD11"；\n')
        insert('    > 针对多个CSV名称设置情况，建议直接编辑"_2_CSVFiles.json"文件，编辑完成后点击"取消修改"；\n\n')

        insert('Step 3: ', 'title_2')
        insert('在INI配置框内设置原始数据路径和汇总导出数据路径（注意将原始测试数据存放在对应路径中~）；\n')
        insert('    > 设置所需功能，例如去重、保留最新测试数据、删除fail数据、输出正态分布图等；\n')
        insert('    > 输出汇总数据的XLSX文件耗时较久，可按需设置相关参数；\n\n')

        insert('Step 4: ', 'title_2')
        insert('所有设置完成后单击"保存并运行"，注意关注Log信息，Check所检索的文件名称和数量是否OK；\n\n')

        insert('Step 5: ', 'title_2')
        insert('在"结果导出路径"中"Collected_{时间戳}"存在3个文件夹，S1_Merged、S2_Filtered和S3_CPK；\n')
        insert('    > "S1_Merged"中存放了测试数据汇总和处理后的结果；\n')
        insert('    > "S2_Filtered"中存放了在"S1_Merged"结果基础上所有测试项根据ID取交集的结果，Golden挑选时使用；\n')
        insert('    > "S3_CPK"中存放了CPK计算结果或正态分布图（可选）；\n\n')

        insert('!Warning!  注意：\n', 'warning')
        insert('1. 针对QC和MTK平台的LSC数据，无法通过文件名称区分站位，请小心Check Log信息！！！\n')
        insert('2. 当某个测试项数据报错时，其可能在测试途中出现程式变动导致增加若干列数据，表头与数据对应出现异常！！！\n')
        insert('3. 请谨慎使用该程序！！！\n\n')

        insert('Build: 2024.09\nUpdated: 2025.11.18\n@PERRY\nBR~ :]', 'bold')

        help_text.config(state='disabled')  # 设为只读
        help_text.pack(fill='both', expand=True)
    
    def display_ini_config(self):
        """显示INI配置到界面，按照2行2列布局"""
        # 清除现有输入字段
        for widget in self.ini_scroll_frame.winfo_children():
            widget.destroy()
        
        self.ini_entries = {}
        
        # 创建2x2网格布局的框架
        grid_frame = ttk.Frame(self.ini_scroll_frame)
        grid_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 配置网格权重
        self.ini_scroll_frame.columnconfigure(0, weight=1)
        self.ini_scroll_frame.rowconfigure(0, weight=1)
        grid_frame.columnconfigure(0, weight=1)
        grid_frame.columnconfigure(1, weight=3)
        grid_frame.rowconfigure(0, weight=1)
        grid_frame.rowconfigure(1, weight=1)
        
        # 为每个section创建框架
        section_frames = {}
        
        # 第一行：Directory section (占据两列)
        section_frames["Directory"] = ttk.LabelFrame(grid_frame, text="Directory", padding="5")
        section_frames["Directory"].grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), padx=5, pady=5)
        section_frames["Directory"].columnconfigure(1, weight=1)
        
        # 获取所有sections
        sections = list(self.ini_data.sections())
        
        # 第二行第一列：第二个section
        if len(sections) > 1:
            section_frames[sections[1]] = ttk.LabelFrame(grid_frame, text=sections[1], padding="5")
            section_frames[sections[1]].grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=5, pady=5)
            section_frames[sections[1]].columnconfigure(1, weight=1)
        
        # 第二行第二列：第三和第四个section的容器
        if len(sections) > 2:
            right_column = ttk.Frame(grid_frame)
            right_column.grid(row=1, column=1, sticky=(tk.W, tk.E, tk.N, tk.S), padx=5, pady=5)
            right_column.columnconfigure(0, weight=1)
            right_column.rowconfigure(0, weight=1)
            right_column.rowconfigure(1, weight=1)
            
            # 第三个section
            section_frames[sections[2]] = ttk.LabelFrame(right_column, text=sections[2], padding="5")
            section_frames[sections[2]].grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=5, pady=5)
            section_frames[sections[2]].columnconfigure(1, weight=1)
            
            # 第四个section
            if len(sections) > 3:
                section_frames[sections[3]] = ttk.LabelFrame(right_column, text=sections[3], padding="5")
                section_frames[sections[3]].grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=5, pady=5)
                section_frames[sections[3]].columnconfigure(1, weight=1)
        
        # 填充每个section的内容
        for section in self.ini_data.sections():
            frame = section_frames.get(section)
            if not frame:
                continue
                
            row = 0
            # 设置LabelFrame的文本
            frame.config(text=ConfMap.SECTION_NAME.get(section, section))

            for key, value in self.ini_data[section].items():
                # 取Key中文
                cn_Key = ConfMap.KEY_NAME.get((section, key), key)
                ttk.Label(frame, text=cn_Key).grid(
                    row=row, column=0, sticky=tk.W, padx=(0, 5), pady=2
                )
                
                if section == "Directory":  # Directory section使用更宽的输入框
                    entry = ttk.Entry(frame, width=100)
                    entry.insert(0, value)
                    entry.grid(row=row, column=1, sticky=(tk.W, tk.E), pady=2, padx=(0, 5))

                elif key == "keep_duplicate":  # 特殊处理keep_duplicate选项
                    value_mapping = {'first': '最早', 'last': '最新'}
                    entry = MappedCombobox(frame, value_mapping, width=5, state="readonly")
                    entry.set_actual_value(value)  # 设置实际值
                    entry.grid(row=row, column=1, sticky=tk.W, pady=2, padx=(0, 5))

                elif key == "switch_dirdataforcpk":  # 特殊处理switch_dirdataforcpk选项
                    value_mapping = {'0': 'S1_Merged', '1': 'S2_Filtered'}
                    entry = MappedCombobox(frame, value_mapping, width=10, state="readonly")
                    entry.set_actual_value(value)  # 设置实际值
                    entry.grid(row=row, column=1, sticky=tk.W, pady=2, padx=(0, 5))

                elif ',' in value:  # 多项选择
                    entry = tk.Listbox(frame, height=4, selectmode=tk.MULTIPLE, exportselection=0)
                    options = [opt.strip() for opt in value.split(',')]
                    for i, opt in enumerate(options):
                        entry.insert(tk.END, opt)
                        if opt:  # 非空选项默认选中
                            entry.select_set(i)
                    entry.grid(row=row, column=1, sticky=(tk.W, tk.E), pady=2, padx=(0, 5))
                
                elif value.strip().lower() in ('true', 'false'):  # 布尔值
                    var = tk.IntVar(frame, 1 if value.strip().lower() == 'true' else 0)
                    entry = ttk.Checkbutton(frame, variable=var)
                    entry.variable = var
                    entry.grid(row=row, column=1, sticky=tk.W, pady=2, padx=(0, 5))
                
                else:  # 文本输入
                    entry = ttk.Entry(frame, width=20)
                    entry.insert(0, value)
                    entry.grid(row=row, column=1, sticky=(tk.W, tk.E), pady=2, padx=(0, 5))
                
                self.ini_entries[f"{section}_{key}"] = entry
                row += 1
    
    def display_json_config(self):
        """显示JSON配置到界面"""
        self.refresh_json_tree()
    
    def refresh_json_tree(self):
        """刷新JSON树形显示"""
        # 清空现有数据
        for item in self.json_tree.get_children():
            self.json_tree.delete(item)
        
        # 添加带序号的数据
        for i, item in enumerate(self.json_data["FileName_TestItem"], 1):
            self.json_tree.insert("", "end", values=(i, item))
    
    def add_json_item(self):
        """添加JSON项"""
        new_item = simpledialog.askstring("添加项", f"{self.str_Space}请输入新项名称:{self.str_Space}")
        if new_item:
            self.json_data["FileName_TestItem"].append(new_item)
            self.refresh_json_tree()
    
    def delete_json_item(self):
        """删除选中的JSON项"""
        selection = self.json_tree.selection()
        if selection:
            index = int(self.json_tree.item(selection[0])['values'][0]) - 1
            del self.json_data["FileName_TestItem"][index]
            self.refresh_json_tree()
    
    def move_json_item_up(self):
        """上移选中的JSON项"""
        selection = self.json_tree.selection()
        if selection:
            index = int(self.json_tree.item(selection[0])['values'][0]) - 1
            if index > 0:
                items = self.json_data["FileName_TestItem"]
                items[index], items[index-1] = items[index-1], items[index]
                self.refresh_json_tree()
                # 重新选中移动后的项目
                self.json_tree.selection_set(self.json_tree.get_children()[index-1])
    
    def move_json_item_down(self):
        """下移选中的JSON项"""
        selection = self.json_tree.selection()
        if selection:
            index = int(self.json_tree.item(selection[0])['values'][0]) - 1
            items = self.json_data["FileName_TestItem"]
            if index < len(items) - 1:
                items[index], items[index+1] = items[index+1], items[index]
                self.refresh_json_tree()
                # 重新选中移动后的项目
                self.json_tree.selection_set(self.json_tree.get_children()[index+1])
    
    def edit_json_item(self, event):
        """编辑选中的JSON项"""
        selection = self.json_tree.selection()
        if selection:
            index = int(self.json_tree.item(selection[0])['values'][0]) - 1
            old_value = self.json_data["FileName_TestItem"][index]
            new_value = simpledialog.askstring("编辑项", f"{self.str_Space}修改项名称:{self.str_Space}", initialvalue=old_value)
            if new_value:
                self.json_data["FileName_TestItem"][index] = new_value
                self.refresh_json_tree()
    
    def save_config(self):
        """保存配置到文件"""
        result = messagebox.askyesno("确认", "确定保存当前界面配置参数?")
        if result:
            try:
                # 保存INI配置
                for key, entry in self.ini_entries.items():
                    section, option = key.split('_', 1)
                    
                    if hasattr(entry, 'variable'):  # 开关选择
                        value = 'true' if entry.variable.get() else 'false'
                    elif isinstance(entry, tk.Listbox):  # 多项选择
                        selected = [entry.get(i) for i in entry.curselection()]
                        value = ','.join(selected)
                    elif hasattr(entry, 'get_actual_value'):  # 自定义Combobox
                        value = entry.get_actual_value()
                    else:  # 普通输入
                        value = entry.get()
                    
                    self.ini_data[section][option] = value
                
                with open(self.ini_path, 'w', encoding='gb2312') as f:
                    self.ini_data.write(f)
                
                # 保存JSON配置
                with open(self.json_path, 'w', encoding='utf-8') as f:
                    json.dump(self.json_data, f, indent=4, ensure_ascii=False)
                
                self.log("配置已成功保存")
                messagebox.showinfo("成功", "配置已成功保存")
                
            except Exception as e:
                self.log(f"保存配置时出错: {str(e)}")
                messagebox.showerror("错误", f"保存配置时出错: {str(e)}")

        return result
    
    def save_and_run(self):
        """保存配置并运行程序"""
        if self.save_config(): 
            self.clear_log()
            self.run_program()
    
    def cancel_changes(self):
        """取消修改，重新加载配置"""
        result = messagebox.askyesno("确认", "确定要放弃所有未保存的修改吗?（重新加载配置文件）")
        if result:
            self.load_config_files()
            self.display_ini_config()
            self.display_json_config()
            self.log("已放弃未保存的修改")
    
    def run_program(self):
        """运行主程序"""
        if self.is_running:
            self.log("程序已在运行中")
            return
            
        self.is_running = True
        self.stop_requested = False
        self.update_widgets_state()
        
        # 切换到运行日志页面
        self.notebook.select(1)  # 选择第二个标签页（运行日志）
        
        # 在后台线程中运行程序
        self.thread = threading.Thread(target=self.run_program_thread)
        self.thread.daemon = True
        self.thread.start()
    
    def run_program_thread(self):
        """程序运行线程"""
        self.log("开始运行CSV汇总程序...")
        
        try:
            # --------------------业务实现-------------------- #
            CCSV.CollectCSV_task()

            if not self.stop_requested:
                self.log("程序运行完成")
        except Exception as e:
            self.log(f"程序运行出错: {str(e)}")
        
        # 运行完成
        self.is_running = False
        self.update_widgets_state()
    
    def stop_program(self):
        """中止运行中的程序"""
        if self.is_running:
            self.stop_requested = True
            self.log("正在停止程序...")
        else:
            self.log("程序未在运行中")
    
    def log(self, message):
        """添加日志信息"""
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, f"{message}\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)
    
    def update_widgets_state(self):
        """更新控件状态（根据运行状态启用/禁用）"""
        state = "normal" if not self.is_running else "disabled"
        
        # 更新INI配置控件状态
        for entry in self.ini_entries.values():
            if isinstance(entry, tk.Listbox):
                # 列表框需要特殊处理
                if state == "normal":
                    entry.config(state=tk.NORMAL, selectbackground=entry.cget("bg"))
                else:
                    entry.config(state=tk.DISABLED, selectbackground="light gray")
            else:
                entry.config(state=state)
        
        # 更新JSON配置控件状态
        if state == "normal":
            # 启用状态
            self.add_json_btn.config(state="normal")
            self.del_json_btn.config(state="normal")
            self.up_json_btn.config(state="normal")
            self.down_json_btn.config(state="normal")
            self.json_tree.config(selectmode="browse")  # 恢复选择模式
        else:
            # 禁用状态
            self.add_json_btn.config(state="disabled")
            self.del_json_btn.config(state="disabled")
            self.up_json_btn.config(state="disabled")
            self.down_json_btn.config(state="disabled")
            self.json_tree.config(selectmode="none")  # 禁用选择
        
        # 更新配置按钮状态
        for widget in self.config_buttons_frame.winfo_children():
            if isinstance(widget, ttk.Button):
                widget.config(state=state)

# 运行程序
if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(sys.argv[0])))
    root = tk.Tk()
    app = CSVSummaryGUI(root)
    root.mainloop()