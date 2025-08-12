import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import os
import pathlib
from threading import Thread
import threading
import openpyxl
from openpyxl import load_workbook
from openpyxl.utils import range_boundaries, coordinate_to_tuple, get_column_letter, column_index_from_string
import logging
from datetime import datetime
import traceback
import json
import time

# 导入语言管理器
from language_manager import get_text, LanguageManager

class ExcelDataCopyTool:
    def __init__(self):
        # 初始化语言管理器
        self.language_manager = LanguageManager()
        
        self.root = tk.Tk()
        self.root.title(self.language_manager.get_text("app_title"))
        self.root.geometry("1200x800")
        self.root.minsize(800, 600)
        
        # 数据存储
        self.selected_folders = []
        self.excel_files = []
        self.include_subfolders = tk.BooleanVar(value=True)
        self.is_processing = False

        # 新增：源文件和目标文件路径配置
        self.source_file_path = ""
        self.destination_file_path = ""

        # 新增：交互式映射数据
        self.interactive_mappings = {}  # 存储用户创建的映射关系
        self.current_source_wb = None
        self.current_dest_wb = None

        # 新增：批量处理数据
        self.batch_source_folder = ""  # 源文件夹路径
        self.batch_dest_file = ""      # 目标文件路径
        self.batch_processing = False  # 批量处理状态
        self.batch_progress = {"current": 0, "total": 0, "file": ""}  # 进度信息
        
        # 配置映射关系
        self.mapping_config = {
            "资源配置-6-学校教学仪器设备统计表": {
                "target_sheet": "Sheet1",
                "source_cells": ["DYNAMIC", "C3", "F2", "F3", "F31", "C4"],
                "target_cells": ["C{}", "D{}", "E{}", "F{}", "G{}", "H{}"],
                "format_rules": {
                    "F31": {"type": "decimal", "places": 2},  # 保留2位小数
                    "C4": {"type": "decimal", "places": 2}    # 保留2位小数
                }
            },
            "资源配置-7-学校多媒体设备统计表": {
                "target_sheet": "Sheet2", 
                "source_cells": ["DYNAMIC", "C3", "F2", "F3", "D31", "C4"],
                "target_cells": ["C{}", "D{}", "E{}", "F{}", "G{}", "H{}"],
                "format_rules": {
                    "D31": {"type": "integer"},               # 保留整数
                    "C4": {"type": "decimal", "places": 1}    # 保留1位小数
                }
            },
            "政府保障-3-音乐美术教室统计": {
                "target_sheet": "Sheet3",
                "source_cells": ["DYNAMIC", "F2", "F3", "E4", "G4"],
                "target_cells": ["C{}", "F{}", "E{}", "J{}", "H{}" ],
                "format_rules": {}
            }
        }
        
        # 目标文件路径
        self.target_file_path = r"E:\2025\优质均衡\生均仪器百生多媒体档案\1.xlsx"
        
        # 设置日志
        self.setup_logging()
        
        # 创建界面
        self.create_widgets()
        
        # 应用当前语言设置
        self.apply_language()
    
    def setup_logging(self):
        """设置日志配置"""
        log_filename = f"excel_copy_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler(log_filename, encoding='utf-8'),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
        
    def create_widgets(self):
        """创建主界面组件"""
        # 创建菜单栏
        self.create_menu_bar()
        
        # 主框架
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # 创建选项卡
        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        # 文件选择选项卡
        self.create_file_selection_tab(self.notebook)

        # 新增：交互式映射配置选项卡
        self.create_interactive_mapping_tab(self.notebook)

        # 新增：批量处理选项卡
        self.create_batch_processing_tab(self.notebook)

        # 配置管理选项卡
        self.create_config_tab(self.notebook)

        # 处理执行选项卡
        self.create_process_tab(self.notebook)

        # 日志查看选项卡
        self.create_log_tab(self.notebook)
        
    def create_menu_bar(self):
        """创建菜单栏"""
        self.menubar = tk.Menu(self.root)
        self.root.config(menu=self.menubar)

        # 语言菜单
        self.language_menu = tk.Menu(self.menubar, tearoff=0)
        self.language_menu.add_command(label=self.language_manager.get_text("menu_language_zh_CN"), command=lambda: self.change_language("zh_CN"))
        self.language_menu.add_command(label=self.language_manager.get_text("menu_language_en_US"), command=lambda: self.change_language("en_US"))

        # 帮助菜单
        self.help_menu = tk.Menu(self.menubar, tearoff=0)
        self.help_menu.add_command(label=self.language_manager.get_text("menu_about"), command=self.show_about)

        # 添加菜单到菜单栏
        self.update_menu_labels()

    def update_menu_labels(self):
        """更新菜单标签"""
        if hasattr(self, 'menubar'):
            # 清除现有菜单
            self.menubar.delete(0, tk.END)

            # 重新添加菜单
            self.menubar.add_cascade(label=self.language_manager.get_text("menu_language"), menu=self.language_menu)
            self.menubar.add_cascade(label=self.language_manager.get_text("menu_help"), menu=self.help_menu)

            # 更新帮助菜单中的项目
            self.help_menu.entryconfig(0, label=self.language_manager.get_text("menu_about"))
        
    def change_language(self, language_code):
        """切换语言"""
        self.language_manager.set_language(language_code)
        self.apply_language()
        
    def apply_language(self):
        """应用当前语言设置"""
        # 更新窗口标题
        self.root.title(self.language_manager.get_text("app_title"))

        # 更新菜单标签
        self.update_menu_labels()

        # 更新选项卡标签
        self.update_tab_labels()

        # 更新按钮和标签文本
        self.update_ui_texts()

        # 刷新映射显示（如果存在）
        if hasattr(self, 'mapping_type_var'):
            self.refresh_mapping_display()
        
    def update_tab_labels(self):
        """更新选项卡标签"""
        # 更新选项卡标签
        if hasattr(self, 'notebook'):
            # 定义选项卡的语言键映射
            tab_keys = [
                "tab_file_selection",
                "tab_interactive_mapping", 
                "tab_batch_processing",
                "tab_mapping_config",
                "tab_data_processing",
                "tab_log_view"
            ]
            
            for i in range(self.notebook.index('end')):
                if i < len(tab_keys):
                    self.notebook.tab(i, text=self.language_manager.get_text(tab_keys[i]))
        
    def update_ui_texts(self):
        """更新UI文本"""
        try:
            # 更新所有组件的文本
            for widget in self.root.winfo_children():
                if isinstance(widget, tk.Menu):
                    continue
                self._update_widget_texts(widget)

            # 更新表格列标题
            self.update_treeview_headers()

            # 更新动态文本变量
            self.update_dynamic_texts()
        except Exception as e:
            logging.error(f"更新UI文本失败: {str(e)}")

    def update_dynamic_texts(self):
        """更新动态文本变量"""
        try:
            # 更新批量处理状态文本
            if hasattr(self, 'batch_mapping_status_var'):
                current_value = self.batch_mapping_status_var.get()
                if "没有找到交互式映射" in current_value or "No interactive mappings found" in current_value:
                    self.batch_mapping_status_var.set(self.language_manager.get_text("messages.no_interactive_mappings"))

            # 更新批量处理统计信息
            if hasattr(self, 'batch_stats_var'):
                current_value = self.batch_stats_var.get()
                if "Waiting to start" in current_value or "等待开始" in current_value:
                    self.batch_stats_var.set(self.language_manager.get_text("status_waiting_to_start"))

            # 更新当前文件显示
            if hasattr(self, 'batch_current_file_var'):
                current_value = self.batch_current_file_var.get()
                if current_value == "None" or current_value == "无":
                    self.batch_current_file_var.set(self.language_manager.get_text("status_none"))

        except Exception as e:
            logging.error(f"更新动态文本失败: {str(e)}")

    def update_treeview_headers(self):
        """更新所有表格的列标题"""
        try:
            # 更新文件列表表格
            if hasattr(self, 'file_tree'):
                file_columns = [
                    self.language_manager.get_text("column_filename"),
                    self.language_manager.get_text("column_path"),
                    self.language_manager.get_text("column_size"),
                    self.language_manager.get_text("column_modified_time")
                ]
                for i, col_text in enumerate(file_columns):
                    self.file_tree.heading(f"#{i+1}", text=col_text)

            # 更新交互式映射表格
            if hasattr(self, 'interactive_mapping_tree'):
                mapping_columns = [
                    self.language_manager.get_text("column_mapping_id"),
                    self.language_manager.get_text("column_source_file"),
                    self.language_manager.get_text("column_source_sheet"),
                    self.language_manager.get_text("column_source_cell"),
                    self.language_manager.get_text("column_destination_file"),
                    self.language_manager.get_text("column_destination_sheet"),
                    self.language_manager.get_text("column_destination_cell")
                ]
                for i, col_text in enumerate(mapping_columns):
                    self.interactive_mapping_tree.heading(f"#{i+1}", text=col_text)

            # 更新映射配置表格
            if hasattr(self, 'mapping_tree'):
                config_columns = [
                    self.language_manager.get_text("column_mapping_id_source_sheet"),
                    self.language_manager.get_text("column_source_cell"),
                    self.language_manager.get_text("column_target_sheet"),
                    self.language_manager.get_text("column_target_cell"),
                    self.language_manager.get_text("column_mapping_type")
                ]
                for i, col_text in enumerate(config_columns):
                    self.mapping_tree.heading(f"#{i+1}", text=col_text)

            # 更新处理结果表格
            if hasattr(self, 'result_tree'):
                result_columns = [
                    self.language_manager.get_text("column_filename"),
                    self.language_manager.get_text("column_status"),
                    self.language_manager.get_text("column_processing_time"),
                    self.language_manager.get_text("column_details")
                ]
                for i, col_text in enumerate(result_columns):
                    self.result_tree.heading(f"#{i+1}", text=col_text)

        except Exception as e:
            logging.error(f"更新表格列标题失败: {str(e)}")
    
    def _update_widget_texts(self, widget):
        """递归更新组件的文本"""
        try:
            # 检查组件是否有存储的语言键
            if hasattr(widget, 'language_key'):
                language_key = widget.language_key
                try:
                    # 根据组件类型更新相应的属性
                    if isinstance(widget, ttk.LabelFrame):
                        widget.configure(text=self.language_manager.get_text(language_key))
                    elif isinstance(widget, ttk.Button):
                        widget.configure(text=self.language_manager.get_text(language_key))
                    elif isinstance(widget, ttk.Label):
                        widget.configure(text=self.language_manager.get_text(language_key))
                    elif isinstance(widget, ttk.Checkbutton):
                        widget.configure(text=self.language_manager.get_text(language_key))
                except Exception as e:
                    logging.error(f"更新组件 {language_key} 失败: {str(e)}")
            
            # 递归更新子组件
            for child in widget.winfo_children():
                self._update_widget_texts(child)
                
        except Exception as e:
            logging.error(f"更新组件文本失败: {str(e)}")
        
    def show_about(self):
        """显示关于对话框"""
        about_text = f"""
{self.language_manager.get_text("app_title")}

{self.language_manager.get_text("about_version")}: 1.0.0
{self.language_manager.get_text("about_description")}

{self.language_manager.get_text("about_features")}:
• {self.language_manager.get_text("feature_multi_language")}
• {self.language_manager.get_text("feature_visual_mapping")}
• {self.language_manager.get_text("feature_batch_processing")}
• {self.language_manager.get_text("feature_data_validation")}
• {self.language_manager.get_text("feature_formula_handling")}

{self.language_manager.get_text("about_copyright")}
        """
        messagebox.showinfo(self.language_manager.get_text("dialog_about"), about_text.strip())
    
    def create_file_selection_tab(self, notebook):
        """创建文件选择选项卡"""
        file_frame = ttk.Frame(notebook)
        notebook.add(file_frame, text=self.language_manager.get_text("tab_file_selection"))
        
        # 文件夹选择区域
        folder_frame = ttk.LabelFrame(file_frame, text=self.language_manager.get_text("label_source_folder_selection"), padding=10)
        folder_frame.pack(fill=tk.X, pady=(0, 10))
        # 存储语言键以便后续更新
        folder_frame.language_key = "label_source_folder_selection"
        
        # 按钮区域
        button_frame = ttk.Frame(folder_frame)
        button_frame.pack(fill=tk.X)
        
        select_folder_btn = ttk.Button(button_frame, text=self.language_manager.get_text("button_select_folder"), 
                  command=self.select_folder)
        select_folder_btn.pack(side=tk.LEFT, padx=(0, 10))
        select_folder_btn.language_key = "button_select_folder"
        
        clear_selection_btn = ttk.Button(button_frame, text=self.language_manager.get_text("button_clear_selection"), 
                  command=self.clear_folders)
        clear_selection_btn.pack(side=tk.LEFT, padx=(0, 10))
        clear_selection_btn.language_key = "button_clear_selection"
        
        include_subfolders_cb = ttk.Checkbutton(button_frame, text=self.language_manager.get_text("checkbox_include_subfolders"), 
                       variable=self.include_subfolders,
                       command=self.refresh_file_list)
        include_subfolders_cb.pack(side=tk.LEFT)
        include_subfolders_cb.language_key = "checkbox_include_subfolders"
        
        # 选择的文件夹列表
        selected_folders_label = ttk.Label(folder_frame, text=self.language_manager.get_text("label_selected_folders"))
        selected_folders_label.pack(anchor=tk.W, pady=(10, 5))
        selected_folders_label.language_key = "label_selected_folders"
        
        folder_list_frame = ttk.Frame(folder_frame)
        folder_list_frame.pack(fill=tk.BOTH, expand=True)
        
        self.folder_listbox = tk.Listbox(folder_list_frame, height=6)
        folder_scrollbar = ttk.Scrollbar(folder_list_frame, orient=tk.VERTICAL, 
                                        command=self.folder_listbox.yview)
        self.folder_listbox.config(yscrollcommand=folder_scrollbar.set)
        
        self.folder_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        folder_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Excel文件列表区域
        files_frame = ttk.LabelFrame(file_frame, text=self.language_manager.get_text("label_scanned_excel_files"), padding=10)
        files_frame.pack(fill=tk.BOTH, expand=True)
        files_frame.language_key = "label_scanned_excel_files"
        
        # 文件操作按钮
        file_button_frame = ttk.Frame(files_frame)
        file_button_frame.pack(fill=tk.X, pady=(0, 10))
        
        scan_files_btn = ttk.Button(file_button_frame, text=self.language_manager.get_text("button_scan_files"), 
                  command=self.scan_files)
        scan_files_btn.pack(side=tk.LEFT, padx=(0, 10))
        scan_files_btn.language_key = "button_scan_files"
        
        refresh_list_btn = ttk.Button(file_button_frame, text=self.language_manager.get_text("button_refresh_list"), 
                  command=self.refresh_file_list)
        refresh_list_btn.pack(side=tk.LEFT)
        refresh_list_btn.language_key = "button_refresh_list"
        
        # 文件列表
        file_list_frame = ttk.Frame(files_frame)
        file_list_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建Treeview显示文件信息
        columns = (self.language_manager.get_text("column_filename"), self.language_manager.get_text("column_path"), self.language_manager.get_text("column_size"), self.language_manager.get_text("column_modified_time"))
        self.file_tree = ttk.Treeview(file_list_frame, columns=columns, show="headings", height=12)
        
        for col in columns:
            self.file_tree.heading(col, text=col)
            self.file_tree.column(col, width=200 if col == self.language_manager.get_text("column_path") else 150)
        
        file_tree_scrollbar = ttk.Scrollbar(file_list_frame, orient=tk.VERTICAL, 
                                           command=self.file_tree.yview)
        self.file_tree.config(yscrollcommand=file_tree_scrollbar.set)
        
        self.file_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        file_tree_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

    def create_interactive_mapping_tab(self, notebook):
        """创建交互式映射配置选项卡"""
        mapping_frame = ttk.Frame(notebook)
        notebook.add(mapping_frame, text=self.language_manager.get_text("tab_interactive_mapping"))
        
        # 文件路径配置区域
        file_config_frame = ttk.LabelFrame(mapping_frame, text=self.language_manager.get_text("label_file_path_config"), padding=10)
        file_config_frame.pack(fill=tk.X, pady=(0, 10))
        file_config_frame.language_key = "label_file_path_config"

        # 源文件配置
        source_frame = ttk.Frame(file_config_frame)
        source_frame.pack(fill=tk.X, pady=(0, 5))

        source_label = ttk.Label(source_frame, text=self.language_manager.get_text("label_source_excel_file"))
        source_label.pack(side=tk.LEFT)
        source_label.language_key = "label_source_excel_file"
        self.source_path_var = tk.StringVar(value=self.source_file_path)
        source_entry = ttk.Entry(source_frame, textvariable=self.source_path_var, width=60)
        source_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(10, 10))

        source_browse_btn = ttk.Button(source_frame, text=self.language_manager.get_text("button_browse"),
                  command=self.select_source_file)
        source_browse_btn.pack(side=tk.LEFT, padx=(0, 10))
        source_browse_btn.language_key = "button_browse"

        source_open_btn = ttk.Button(source_frame, text=self.language_manager.get_text("button_open"),
                  command=self.open_source_file)
        source_open_btn.pack(side=tk.LEFT)
        source_open_btn.language_key = "button_open"

        # 目标文件配置
        dest_frame = ttk.Frame(file_config_frame)
        dest_frame.pack(fill=tk.X, pady=(5, 0))

        dest_label = ttk.Label(dest_frame, text=self.language_manager.get_text("label_destination_excel_file"))
        dest_label.pack(side=tk.LEFT)
        dest_label.language_key = "label_destination_excel_file"
        self.dest_path_var = tk.StringVar(value=self.destination_file_path)
        dest_entry = ttk.Entry(dest_frame, textvariable=self.dest_path_var, width=60)
        dest_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(10, 10))

        dest_browse_btn = ttk.Button(dest_frame, text=self.language_manager.get_text("button_browse"),
                  command=self.select_destination_file)
        dest_browse_btn.pack(side=tk.LEFT, padx=(0, 10))
        dest_browse_btn.language_key = "button_browse"

        dest_open_btn = ttk.Button(dest_frame, text=self.language_manager.get_text("button_open"),
                  command=self.open_destination_file)
        dest_open_btn.pack(side=tk.LEFT)
        dest_open_btn.language_key = "button_open"

        # 映射操作区域
        mapping_control_frame = ttk.LabelFrame(mapping_frame, text=self.language_manager.get_text("label_mapping_operations"), padding=10)
        mapping_control_frame.pack(fill=tk.X, pady=(0, 10))
        mapping_control_frame.language_key = "label_mapping_operations"

        control_buttons_frame = ttk.Frame(mapping_control_frame)
        control_buttons_frame.pack(fill=tk.X)

        new_mapping_btn = ttk.Button(control_buttons_frame, text=self.language_manager.get_text("button_new_mapping"),
                  command=self.create_new_mapping)
        new_mapping_btn.pack(side=tk.LEFT, padx=(0, 10))
        new_mapping_btn.language_key = "button_new_mapping"

        save_mapping_btn = ttk.Button(control_buttons_frame, text=self.language_manager.get_text("button_save_mapping"),
                  command=self.save_mappings)
        save_mapping_btn.pack(side=tk.LEFT, padx=(0, 10))
        save_mapping_btn.language_key = "button_save_mapping"

        load_mapping_btn = ttk.Button(control_buttons_frame, text=self.language_manager.get_text("button_load_mapping"),
                  command=self.load_mappings)
        load_mapping_btn.pack(side=tk.LEFT, padx=(0, 10))
        load_mapping_btn.language_key = "button_load_mapping"

        clear_mapping_btn = ttk.Button(control_buttons_frame, text=self.language_manager.get_text("button_clear_mapping"),
                  command=self.clear_mappings)
        clear_mapping_btn.pack(side=tk.LEFT, padx=(0, 10))
        clear_mapping_btn.language_key = "button_clear_mapping"

        validate_mapping_btn = ttk.Button(control_buttons_frame, text=self.language_manager.get_text("button_validate_mapping"),
                  command=self.validate_mappings)
        validate_mapping_btn.pack(side=tk.LEFT)
        validate_mapping_btn.language_key = "button_validate_mapping"

        # 当前映射显示区域
        current_mapping_frame = ttk.LabelFrame(mapping_frame, text=self.language_manager.get_text("label_current_mappings"), padding=10)
        current_mapping_frame.pack(fill=tk.BOTH, expand=True)
        current_mapping_frame.language_key = "label_current_mappings"

        # 创建映射关系表格
        mapping_columns = (self.language_manager.get_text("column_mapping_id"), self.language_manager.get_text("column_source_file"), self.language_manager.get_text("column_source_sheet"), self.language_manager.get_text("column_source_cell"), self.language_manager.get_text("column_destination_file"), self.language_manager.get_text("column_destination_sheet"), self.language_manager.get_text("column_destination_cell"))
        self.interactive_mapping_tree = ttk.Treeview(current_mapping_frame, columns=mapping_columns,
                                                    show="headings", height=15)

        for col in mapping_columns:
            self.interactive_mapping_tree.heading(col, text=col)
            if col in [self.language_manager.get_text("column_source_file"), self.language_manager.get_text("column_destination_file")]:
                self.interactive_mapping_tree.column(col, width=150)
            else:
                self.interactive_mapping_tree.column(col, width=100)

        interactive_mapping_scrollbar = ttk.Scrollbar(current_mapping_frame, orient=tk.VERTICAL,
                                                     command=self.interactive_mapping_tree.yview)
        self.interactive_mapping_tree.config(yscrollcommand=interactive_mapping_scrollbar.set)

        self.interactive_mapping_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        interactive_mapping_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 绑定双击事件删除映射
        self.interactive_mapping_tree.bind("<Double-1>", self.delete_mapping)

        # 添加高级映射按钮
        advanced_button_frame = ttk.Frame(mapping_control_frame)
        advanced_button_frame.pack(fill=tk.X, pady=(10, 0))

        visual_mapping_btn = ttk.Button(advanced_button_frame, text=self.language_manager.get_text("button_visual_mapping"),
                  command=self.show_visual_mapping_dialog)
        visual_mapping_btn.pack(side=tk.LEFT, padx=(0, 10))
        visual_mapping_btn.language_key = "button_visual_mapping"

        batch_mapping_btn = ttk.Button(advanced_button_frame, text=self.language_manager.get_text("button_batch_mapping"),
                  command=self.show_batch_mapping_dialog)
        batch_mapping_btn.pack(side=tk.LEFT)
        batch_mapping_btn.language_key = "button_batch_mapping"

    def create_batch_processing_tab(self, notebook):
        """创建批量处理选项卡"""
        batch_frame = ttk.Frame(notebook)
        notebook.add(batch_frame, text=self.language_manager.get_text("tab_batch_processing"))

        # 主要内容区域
        main_content = ttk.Frame(batch_frame)
        main_content.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 配置区域
        config_frame = ttk.LabelFrame(main_content, text=self.language_manager.get_text("batch_processing_config"), padding=10)
        config_frame.pack(fill=tk.X, pady=(0, 10))

        # 源文件夹选择
        source_folder_frame = ttk.Frame(config_frame)
        source_folder_frame.pack(fill=tk.X, pady=(0, 10))

        source_folder_label = ttk.Label(source_folder_frame, text=self.language_manager.get_text("source_folder"))
        source_folder_label.pack(side=tk.LEFT, padx=(0, 10))
        source_folder_label.language_key = "source_folder"

        self.batch_source_folder_var = tk.StringVar()
        source_folder_entry = ttk.Entry(source_folder_frame, textvariable=self.batch_source_folder_var, width=60)
        source_folder_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))

        browse_source_btn = ttk.Button(source_folder_frame, text=self.language_manager.get_text("button_browse"),
                  command=self.browse_batch_source_folder)
        browse_source_btn.pack(side=tk.LEFT)
        browse_source_btn.language_key = "button_browse"

        # 目标文件选择
        dest_file_frame = ttk.Frame(config_frame)
        dest_file_frame.pack(fill=tk.X, pady=(0, 10))

        dest_file_label = ttk.Label(dest_file_frame, text=self.language_manager.get_text("target_file_label"))
        dest_file_label.pack(side=tk.LEFT, padx=(0, 10))
        dest_file_label.language_key = "target_file_label"

        self.batch_dest_file_var = tk.StringVar()
        dest_file_entry = ttk.Entry(dest_file_frame, textvariable=self.batch_dest_file_var, width=60)
        dest_file_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))

        browse_dest_btn = ttk.Button(dest_file_frame, text=self.language_manager.get_text("button_browse"),
                  command=self.browse_batch_dest_file)
        browse_dest_btn.pack(side=tk.LEFT)
        browse_dest_btn.language_key = "button_browse"

        # 映射配置状态
        mapping_status_frame = ttk.Frame(config_frame)
        mapping_status_frame.pack(fill=tk.X, pady=(0, 10))

        mapping_status_label = ttk.Label(mapping_status_frame, text=self.language_manager.get_text("mapping_config_status"))
        mapping_status_label.pack(side=tk.LEFT, padx=(0, 10))
        mapping_status_label.language_key = "mapping_config_status"

        self.batch_mapping_status_var = tk.StringVar(value=self.language_manager.get_text("messages.no_interactive_mappings"))
        ttk.Label(mapping_status_frame, textvariable=self.batch_mapping_status_var,
                 foreground="red").pack(side=tk.LEFT, padx=(0, 20))

        refresh_status_btn = ttk.Button(mapping_status_frame, text=self.language_manager.get_text("button_refresh_mapping_status"),
                  command=self.refresh_batch_mapping_status)
        refresh_status_btn.pack(side=tk.LEFT)
        refresh_status_btn.language_key = "button_refresh_mapping_status"

        # 处理选项
        options_frame = ttk.LabelFrame(config_frame, text=self.language_manager.get_text("processing_options"), padding=5)
        options_frame.pack(fill=tk.X, pady=(10, 0))

        self.batch_append_mode_var = tk.BooleanVar(value=True)
        append_mode_cb = ttk.Checkbutton(options_frame, text=self.language_manager.get_text("append_mode"),
                       variable=self.batch_append_mode_var)
        append_mode_cb.pack(anchor=tk.W)
        append_mode_cb.language_key = "append_mode"

        self.batch_backup_var = tk.BooleanVar(value=True)
        backup_cb = ttk.Checkbutton(options_frame, text=self.language_manager.get_text("backup_before_processing"),
                       variable=self.batch_backup_var)
        backup_cb.pack(anchor=tk.W)
        backup_cb.language_key = "backup_before_processing"

        # 控制按钮区域
        control_frame = ttk.Frame(main_content)
        control_frame.pack(fill=tk.X, pady=(0, 10))

        start_btn = ttk.Button(control_frame, text=self.language_manager.get_text("button_start_batch_processing"),
                  command=self.start_batch_processing)
        start_btn.pack(side=tk.LEFT, padx=(0, 10))
        start_btn.language_key = "button_start_batch_processing"

        stop_btn = ttk.Button(control_frame, text=self.language_manager.get_text("button_stop_processing"),
                  command=self.stop_batch_processing)
        stop_btn.pack(side=tk.LEFT, padx=(0, 10))
        stop_btn.language_key = "button_stop_processing"

        preview_btn = ttk.Button(control_frame, text=self.language_manager.get_text("button_preview_processing"),
                  command=self.preview_batch_processing)
        preview_btn.pack(side=tk.LEFT)
        preview_btn.language_key = "button_preview_processing"

        # 进度显示区域
        progress_frame = ttk.LabelFrame(main_content, text=self.language_manager.get_text("processing_progress"), padding=10)
        progress_frame.pack(fill=tk.BOTH, expand=True)

        # 总体进度
        overall_progress_frame = ttk.Frame(progress_frame)
        overall_progress_frame.pack(fill=tk.X, pady=(0, 10))

        overall_progress_label = ttk.Label(overall_progress_frame, text=self.language_manager.get_text("overall_progress"))
        overall_progress_label.pack(side=tk.LEFT, padx=(0, 10))
        overall_progress_label.language_key = "overall_progress"

        self.batch_progress_var = tk.StringVar(value="0/0 (0%)")
        ttk.Label(overall_progress_frame, textvariable=self.batch_progress_var).pack(side=tk.LEFT)

        self.batch_progress_bar = ttk.Progressbar(progress_frame, mode='determinate')
        self.batch_progress_bar.pack(fill=tk.X, pady=(0, 10))

        # 当前文件信息
        current_file_frame = ttk.Frame(progress_frame)
        current_file_frame.pack(fill=tk.X, pady=(0, 10))

        current_file_label = ttk.Label(current_file_frame, text=self.language_manager.get_text("current_file"))
        current_file_label.pack(side=tk.LEFT, padx=(0, 10))
        current_file_label.language_key = "current_file"

        self.batch_current_file_var = tk.StringVar(value=self.language_manager.get_text("status_none"))
        ttk.Label(current_file_frame, textvariable=self.batch_current_file_var,
                 foreground="blue").pack(side=tk.LEFT)

        # 统计信息
        stats_frame = ttk.Frame(progress_frame)
        stats_frame.pack(fill=tk.X)

        self.batch_stats_var = tk.StringVar(value=self.language_manager.get_text("status_waiting_to_start"))
        ttk.Label(stats_frame, textvariable=self.batch_stats_var).pack(side=tk.LEFT)

    def create_config_tab(self, notebook):
        """创建配置管理选项卡"""
        config_frame = ttk.Frame(notebook)
        notebook.add(config_frame, text=self.language_manager.get_text("tab_mapping_config"))
        
        # 目标文件配置
        target_frame = ttk.LabelFrame(config_frame, text=self.language_manager.get_text("target_file_config"), padding=10)
        target_frame.pack(fill=tk.X, pady=(0, 10))
        target_frame.language_key = "target_file_config"

        target_path_label = ttk.Label(target_frame, text=self.language_manager.get_text("target_excel_file_path"))
        target_path_label.pack(anchor=tk.W)
        target_path_label.language_key = "target_excel_file_path"
        target_path_frame = ttk.Frame(target_frame)
        target_path_frame.pack(fill=tk.X, pady=(5, 0))
        
        self.target_path_var = tk.StringVar(value=self.target_file_path)
        target_entry = ttk.Entry(target_path_frame, textvariable=self.target_path_var, width=80)
        target_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        
        browse_btn = ttk.Button(target_path_frame, text=self.language_manager.get_text("button_browse"), 
                  command=self.select_target_file)
        browse_btn.pack(side=tk.RIGHT)
        browse_btn.language_key = "button_browse"
        
        # 映射类型选择
        mapping_type_frame = ttk.Frame(config_frame)
        mapping_type_frame.pack(fill=tk.X, pady=(0, 10))

        mapping_type_label = ttk.Label(mapping_type_frame, text=self.language_manager.get_text("mapping_type"))
        mapping_type_label.pack(side=tk.LEFT, padx=(0, 10))
        mapping_type_label.language_key = "mapping_type"

        self.mapping_type_var = tk.StringVar(value="interactive")
        self.mapping_type_display = {
            "interactive": self.language_manager.get_text("mapping_type_interactive"),
            "legacy": self.language_manager.get_text("mapping_type_legacy")
        }
        mapping_type_combo = ttk.Combobox(mapping_type_frame, textvariable=self.mapping_type_var,
                                         values=list(self.mapping_type_display.keys()),
                                         state="readonly", width=15)
        mapping_type_combo.pack(side=tk.LEFT, padx=(0, 20))

        # 显示当前映射类型的中文名称
        self.mapping_type_label = ttk.Label(mapping_type_frame, text=self.language_manager.get_text("mapping_type_interactive"), foreground="blue")
        self.mapping_type_label.pack(side=tk.LEFT, padx=(0, 20))
        self.mapping_type_label.language_key = "mapping_type_interactive"

        # 刷新按钮
        refresh_btn = ttk.Button(mapping_type_frame, text=self.language_manager.get_text("button_refresh_display"),
                  command=self.refresh_mapping_display)
        refresh_btn.pack(side=tk.LEFT, padx=(0, 10))
        refresh_btn.language_key = "button_refresh_display"

        # 从交互式映射加载按钮
        load_mappings_btn = ttk.Button(mapping_type_frame, text=self.language_manager.get_text("button_load_interactive_mappings"),
                  command=self.load_interactive_mappings_to_config)
        load_mappings_btn.pack(side=tk.LEFT, padx=(0, 10))
        load_mappings_btn.language_key = "button_load_interactive_mappings"

        # 数据验证按钮
        validate_data_btn = ttk.Button(mapping_type_frame, text="验证数据质量",
                  command=self.validate_mapping_data_quality)
        validate_data_btn.pack(side=tk.LEFT)
        validate_data_btn.language_key = "button_validate_data_quality"

        # 映射规则显示
        mapping_frame = ttk.LabelFrame(config_frame, text=self.language_manager.get_text("data_mapping_rules"), padding=10)
        mapping_frame.pack(fill=tk.BOTH, expand=True)
        mapping_frame.language_key = "data_mapping_rules"

        # 创建映射规则表格 - 更新列名以适应两种映射类型
        mapping_columns = (self.language_manager.get_text("column_mapping_id_source_sheet"), self.language_manager.get_text("column_source_cell"), self.language_manager.get_text("column_target_sheet"), self.language_manager.get_text("column_target_cell"), self.language_manager.get_text("column_mapping_type"))
        self.mapping_tree = ttk.Treeview(mapping_frame, columns=mapping_columns,
                                        show="headings", height=15)

        for col in mapping_columns:
            self.mapping_tree.heading(col, text=col)
            if col == self.language_manager.get_text("column_mapping_id_source_sheet"):
                self.mapping_tree.column(col, width=250)
            else:
                self.mapping_tree.column(col, width=150)

        mapping_scrollbar = ttk.Scrollbar(mapping_frame, orient=tk.VERTICAL,
                                         command=self.mapping_tree.yview)
        self.mapping_tree.config(yscrollcommand=mapping_scrollbar.set)

        self.mapping_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        mapping_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 绑定映射类型选择变化事件
        mapping_type_combo.bind('<<ComboboxSelected>>', lambda e: self.refresh_mapping_display())

        # 加载映射配置到表格
        self.load_mapping_config()
        
    def create_process_tab(self, notebook):
        """创建处理执行选项卡"""
        process_frame = ttk.Frame(notebook)
        notebook.add(process_frame, text=self.language_manager.get_text("tab_data_processing"))
        
        # 处理控制区域
        control_frame = ttk.LabelFrame(process_frame, text=self.language_manager.get_text("processing_control"), padding=10)
        control_frame.pack(fill=tk.X, pady=(0, 10))
        control_frame.language_key = "processing_control"

        button_frame = ttk.Frame(control_frame)
        button_frame.pack(fill=tk.X)

        self.start_button = ttk.Button(button_frame, text=self.language_manager.get_text("button_start_processing"),
                                      command=self.start_processing)
        self.start_button.pack(side=tk.LEFT, padx=(0, 10))
        self.start_button.language_key = "button_start_processing"

        self.stop_button = ttk.Button(button_frame, text=self.language_manager.get_text("button_stop_processing"),
                                     command=self.stop_processing, state=tk.DISABLED)
        self.stop_button.pack(side=tk.LEFT, padx=(0, 10))
        self.stop_button.language_key = "button_stop_processing"

        # 新增：交互式映射执行按钮
        execute_btn = ttk.Button(button_frame, text=self.language_manager.get_text("button_execute_interactive_mappings"),
                  command=self.execute_interactive_mappings)
        execute_btn.pack(side=tk.LEFT, padx=(10, 0))
        execute_btn.language_key = "button_execute_interactive_mappings"
        
        # 进度显示区域
        progress_frame = ttk.LabelFrame(process_frame, text=self.language_manager.get_text("processing_progress"), padding=10)
        progress_frame.pack(fill=tk.X, pady=(0, 10))
        progress_frame.language_key = "processing_progress"
        
        self.progress_var = tk.StringVar(value=self.language_manager.get_text("status_ready"))
        progress_label = ttk.Label(progress_frame, textvariable=self.progress_var)
        progress_label.pack(anchor=tk.W)
        
        self.progress_bar = ttk.Progressbar(progress_frame, mode='determinate')
        self.progress_bar.pack(fill=tk.X, pady=(5, 0))
        
        # 结果统计区域
        result_frame = ttk.LabelFrame(process_frame, text=self.language_manager.get_text("label_processing_results"), padding=10)
        result_frame.pack(fill=tk.BOTH, expand=True)
        result_frame.language_key = "label_processing_results"
        
        # 结果统计表格
        result_columns = (self.language_manager.get_text("column_filename"), self.language_manager.get_text("column_status"), self.language_manager.get_text("column_processing_time"), self.language_manager.get_text("column_details"))
        self.result_tree = ttk.Treeview(result_frame, columns=result_columns, 
                                       show="headings", height=15)
        
        for col in result_columns:
            self.result_tree.heading(col, text=col)
            self.result_tree.column(col, width=200)
        
        result_scrollbar = ttk.Scrollbar(result_frame, orient=tk.VERTICAL, 
                                        command=self.result_tree.yview)
        self.result_tree.config(yscrollcommand=result_scrollbar.set)
        
        self.result_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        result_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
    def create_log_tab(self, notebook):
        """创建日志查看选项卡"""
        log_frame = ttk.Frame(notebook)
        notebook.add(log_frame, text=self.language_manager.get_text("tab_log_view"))
        
        # 日志控制
        log_control_frame = ttk.Frame(log_frame)
        log_control_frame.pack(fill=tk.X, pady=(0, 10))
        
        clear_log_btn = ttk.Button(log_control_frame, text=self.language_manager.get_text("button_clear_log"), 
                  command=self.clear_log)
        clear_log_btn.pack(side=tk.LEFT, padx=(0, 10))
        clear_log_btn.language_key = "button_clear_log"
        
        save_log_btn = ttk.Button(log_control_frame, text=self.language_manager.get_text("button_save_log"), 
                  command=self.save_log)
        save_log_btn.pack(side=tk.LEFT)
        save_log_btn.language_key = "button_save_log"
        
        # 日志显示区域
        self.log_text = scrolledtext.ScrolledText(log_frame, height=25, width=100)
        self.log_text.pack(fill=tk.BOTH, expand=True)
        
    def select_folder(self):
        """选择文件夹"""
        folder = filedialog.askdirectory(title=self.language_manager.get_text("dialog_select_folder_title"))
        if folder and folder not in self.selected_folders:
            self.selected_folders.append(folder)
            self.update_folder_list()
            self.log_message(self.language_manager.get_text("message_folder_added").format(folder=folder))
        
    def clear_folders(self):
        """清空文件夹选择"""
        self.selected_folders.clear()
        self.update_folder_list()
        self.clear_file_list()
        self.log_message(self.language_manager.get_text("message_folders_cleared"))
        
    def update_folder_list(self):
        """更新文件夹列表显示"""
        self.folder_listbox.delete(0, tk.END)
        for folder in self.selected_folders:
            self.folder_listbox.insert(tk.END, folder)
            
    def scan_files(self):
        """扫描Excel文件"""
        if not self.selected_folders:
            messagebox.showwarning(self.language_manager.get_text("messages.warning"), self.language_manager.get_text("messages.no_folders_selected"))
            return

        self.excel_files.clear()
        self.clear_file_list()

        try:
            for folder in self.selected_folders:
                self.scan_folder(folder)

            self.update_file_list()
            self.log_message(self.language_manager.get_text("dialog_messages.scan_complete_found_files").format(len(self.excel_files)))

        except Exception as e:
            self.log_message(self.language_manager.get_text("dialog_messages.scan_folder_error").format("", str(e)))
            messagebox.showerror(self.language_manager.get_text("messages.error"), self.language_manager.get_text("dialog_messages.scan_folder_error").format("", str(e)))
    
    def scan_folder(self, folder_path):
        """递归扫描文件夹中的Excel文件"""
        try:
            folder_path = pathlib.Path(folder_path)
            
            if self.include_subfolders.get():
                pattern = "**/*.xlsx"
                xlsx_files = list(folder_path.rglob(pattern))
                pattern = "**/*.xls"
                xls_files = list(folder_path.rglob(pattern))
            else:
                xlsx_files = list(folder_path.glob("*.xlsx"))
                xls_files = list(folder_path.glob("*.xls"))
            
            all_files = xlsx_files + xls_files
            
            for file_path in all_files:
                if file_path.is_file():
                    file_info = {
                        'path': str(file_path),
                        'name': file_path.name,
                        'size': file_path.stat().st_size,
                        'modified': datetime.fromtimestamp(file_path.stat().st_mtime)
                    }
                    self.excel_files.append(file_info)
                    
        except Exception as e:
            self.log_message(self.language_manager.get_text("dialog_messages.scan_folder_error").format(folder_path, str(e)))

    def refresh_file_list(self):
        """刷新文件列表"""
        if self.selected_folders:
            self.scan_files()

    def clear_file_list(self):
        """清空文件列表"""
        for item in self.file_tree.get_children():
            self.file_tree.delete(item)

    def update_file_list(self):
        """更新文件列表显示"""
        self.clear_file_list()

        for file_info in self.excel_files:
            size_mb = round(file_info['size'] / (1024 * 1024), 2)
            modified_str = file_info['modified'].strftime("%Y-%m-%d %H:%M:%S")

            self.file_tree.insert("", "end", values=(
                file_info['name'],
                file_info['path'],
                f"{size_mb} MB",
                modified_str
            ))
    
    def select_target_file(self):
        """选择目标Excel文件"""
        file_path = filedialog.asksaveasfilename(
            title=self.language_manager.get_text("dialog_titles.select_target_file"),
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if file_path:
            self.target_path_var.set(file_path)
            self.target_file_path = file_path
            self.log_message(self.language_manager.get_text("dialog_messages.target_file_set").format(file_path))

    def select_source_file(self):
        """选择源Excel文件"""
        file_path = filedialog.askopenfilename(
            title=self.language_manager.get_text("dialog_titles.select_source_file"),
            filetypes=[("Excel files", "*.xlsx;*.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.source_path_var.set(file_path)
            self.source_file_path = file_path
            self.log_message(self.language_manager.get_text("dialog_messages.source_file_set").format(file_path))

    def select_destination_file(self):
        """选择目标Excel文件"""
        file_path = filedialog.askopenfilename(
            title=self.language_manager.get_text("dialog_titles.select_destination_file"),
            filetypes=[("Excel files", "*.xlsx;*.xls"), ("All files", "*.*")]
        )
        if file_path:
            self.dest_path_var.set(file_path)
            self.destination_file_path = file_path
            self.log_message(self.language_manager.get_text("dialog_messages.target_file_set").format(file_path))

    def open_source_file(self):
        """打开源Excel文件"""
        if not self.source_file_path or not os.path.exists(self.source_file_path):
            messagebox.showwarning(self.language_manager.get_text("messages.warning"), self.language_manager.get_text("dialog_messages.please_select_valid_source_file"))
            return

        try:
            self.current_source_wb = load_workbook(self.source_file_path, data_only=True)
            self.log_message(self.language_manager.get_text("dialog_messages.file_opened_successfully").format(self.source_file_path))
            self.log_message(self.language_manager.get_text("dialog_messages.source_worksheets").format(', '.join(self.current_source_wb.sheetnames)))

            # 打开Excel文件供用户查看
            os.startfile(self.source_file_path)

        except Exception as e:
            messagebox.showerror(self.language_manager.get_text("messages.error"), self.language_manager.get_text("dialog_messages.open_source_file_failed").format(str(e)))
            self.log_message(self.language_manager.get_text("dialog_messages.open_source_file_failed").format(str(e)))

    def open_destination_file(self):
        """打开目标Excel文件"""
        if not self.destination_file_path or not os.path.exists(self.destination_file_path):
            messagebox.showwarning(self.language_manager.get_text("messages.warning"), self.language_manager.get_text("dialog_messages.please_select_valid_target_file"))
            return

        try:
            self.current_dest_wb = load_workbook(self.destination_file_path)
            self.log_message(self.language_manager.get_text("dialog_messages.target_file_opened").format(self.destination_file_path))
            self.log_message(self.language_manager.get_text("dialog_messages.target_worksheets").format(', '.join(self.current_dest_wb.sheetnames)))

            # 打开Excel文件供用户查看
            os.startfile(self.destination_file_path)

        except Exception as e:
            messagebox.showerror(self.language_manager.get_text("messages.error"), self.language_manager.get_text("dialog_messages.open_target_file_failed").format(str(e)))
            self.log_message(self.language_manager.get_text("dialog_messages.open_target_file_failed").format(str(e)))

    def create_new_mapping(self):
        """创建新的映射关系"""
        if not self.current_source_wb or not self.current_dest_wb:
            messagebox.showwarning(self.language_manager.get_text("messages.warning"), self.language_manager.get_text("dialog_messages.please_open_source_and_target"))
            return

        # 创建映射配置对话框
        self.show_mapping_dialog()

    def show_mapping_dialog(self):
        """显示映射配置对话框"""
        dialog = tk.Toplevel(self.root)
        dialog.title(self.language_manager.get_text("dialog_titles.create_cell_mapping"))
        dialog.geometry("600x400")
        dialog.transient(self.root)
        dialog.grab_set()

        # 源文件配置
        source_frame = ttk.LabelFrame(dialog, text=self.language_manager.get_text("dialog_labels.source_file_config"), padding=10)
        source_frame.pack(fill=tk.X, padx=10, pady=(10, 5))

        ttk.Label(source_frame, text=self.language_manager.get_text("dialog_labels.worksheet")).grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        source_sheet_var = tk.StringVar()
        source_sheet_combo = ttk.Combobox(source_frame, textvariable=source_sheet_var,
                                         values=self.current_source_wb.sheetnames, state="readonly")
        source_sheet_combo.grid(row=0, column=1, sticky=tk.W+tk.E, padx=(0, 10))

        ttk.Label(source_frame, text=self.language_manager.get_text("dialog_labels.cell")).grid(row=0, column=2, sticky=tk.W, padx=(10, 10))
        source_cell_var = tk.StringVar()
        source_cell_entry = ttk.Entry(source_frame, textvariable=source_cell_var, width=10)
        source_cell_entry.grid(row=0, column=3, sticky=tk.W)

        source_frame.columnconfigure(1, weight=1)

        # 目标文件配置
        dest_frame = ttk.LabelFrame(dialog, text=self.language_manager.get_text("dialog_labels.target_file_config"), padding=10)
        dest_frame.pack(fill=tk.X, padx=10, pady=5)

        ttk.Label(dest_frame, text=self.language_manager.get_text("dialog_labels.worksheet")).grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        dest_sheet_var = tk.StringVar()
        dest_sheet_combo = ttk.Combobox(dest_frame, textvariable=dest_sheet_var,
                                       values=self.current_dest_wb.sheetnames, state="readonly")
        dest_sheet_combo.grid(row=0, column=1, sticky=tk.W+tk.E, padx=(0, 10))

        ttk.Label(dest_frame, text=self.language_manager.get_text("dialog_labels.cell")).grid(row=0, column=2, sticky=tk.W, padx=(10, 10))
        dest_cell_var = tk.StringVar()
        dest_cell_entry = ttk.Entry(dest_frame, textvariable=dest_cell_var, width=10)
        dest_cell_entry.grid(row=0, column=3, sticky=tk.W)

        dest_frame.columnconfigure(1, weight=1)

        # 预览区域
        preview_frame = ttk.LabelFrame(dialog, text=self.language_manager.get_text("dialog_labels.data_preview"), padding=10)
        preview_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        preview_text = tk.Text(preview_frame, height=8, width=70)
        preview_scrollbar = ttk.Scrollbar(preview_frame, orient=tk.VERTICAL, command=preview_text.yview)
        preview_text.config(yscrollcommand=preview_scrollbar.set)

        preview_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        preview_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 按钮区域
        button_frame = ttk.Frame(dialog)
        button_frame.pack(fill=tk.X, padx=10, pady=(5, 10))

        def preview_mapping():
            """预览映射数据"""
            try:
                source_sheet = source_sheet_var.get()
                source_cell = source_cell_var.get().upper()
                dest_sheet = dest_sheet_var.get()
                dest_cell = dest_cell_var.get().upper()

                if not all([source_sheet, source_cell, dest_sheet, dest_cell]):
                    preview_text.delete(1.0, tk.END)
                    preview_text.insert(tk.END, self.language_manager.get_text("dialog_messages.please_fill_complete_mapping"))
                    return

                # 获取源数据
                source_ws = self.current_source_wb[source_sheet]
                source_value = source_ws[source_cell].value

                # 获取目标数据
                dest_ws = self.current_dest_wb[dest_sheet]
                dest_value = dest_ws[dest_cell].value

                preview_info = self.language_manager.get_text("dialog_messages.source_cell_info").format(source_sheet, source_cell, source_value) + "\n"
                preview_info += self.language_manager.get_text("dialog_messages.target_cell_info").format(dest_sheet, dest_cell, dest_value) + "\n"
                preview_info += self.language_manager.get_text("dialog_messages.mapping_operation").format(source_value, dest_cell)

                preview_text.delete(1.0, tk.END)
                preview_text.insert(tk.END, preview_info)

            except Exception as e:
                preview_text.delete(1.0, tk.END)
                preview_text.insert(tk.END, self.language_manager.get_text("dialog_messages.preview_failed").format(str(e)))

        def save_mapping():
            """保存映射关系"""
            try:
                source_sheet = source_sheet_var.get()
                source_cell = source_cell_var.get().upper()
                dest_sheet = dest_sheet_var.get()
                dest_cell = dest_cell_var.get().upper()

                if not all([source_sheet, source_cell, dest_sheet, dest_cell]):
                    messagebox.showwarning(self.language_manager.get_text("messages.warning"), self.language_manager.get_text("dialog_messages.please_fill_complete_mapping"))
                    return

                # 生成映射ID
                mapping_id = f"MAP_{len(self.interactive_mappings) + 1:03d}"

                # 保存映射关系
                self.interactive_mappings[mapping_id] = {
                    "source_file": self.source_file_path,
                    "source_sheet": source_sheet,
                    "source_cell": source_cell,
                    "dest_file": self.destination_file_path,
                    "dest_sheet": dest_sheet,
                    "dest_cell": dest_cell
                }

                # 更新界面显示
                self.update_interactive_mapping_display()

                self.log_message(self.language_manager.get_text("dialog_messages.mapping_created").format(f"{source_sheet}!{source_cell}", f"{dest_sheet}!{dest_cell}"))
                dialog.destroy()

            except Exception as e:
                messagebox.showerror(self.language_manager.get_text("messages.error"), self.language_manager.get_text("dialog_messages.save_mapping_failed").format(str(e)))

        ttk.Button(button_frame, text=self.language_manager.get_text("dialog_buttons.preview"), command=preview_mapping).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(button_frame, text=self.language_manager.get_text("dialog_buttons.save_mapping"), command=save_mapping).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(button_frame, text=self.language_manager.get_text("dialog_buttons.cancel"), command=dialog.destroy).pack(side=tk.RIGHT)

        # 绑定变化事件自动预览
        for var in [source_sheet_var, source_cell_var, dest_sheet_var, dest_cell_var]:
            var.trace('w', lambda *args: preview_mapping())

    def load_mapping_config(self):
        """加载映射配置到界面"""
        for item in self.mapping_tree.get_children():
            self.mapping_tree.delete(item)

        mapping_type = getattr(self, 'mapping_type_var', None)
        if mapping_type and mapping_type.get() == "interactive":
            # 显示交互式映射
            self.load_interactive_mappings_display()
        else:
            # 显示传统映射规则
            self.load_legacy_mappings_display()

    def load_interactive_mappings_display(self):
        """显示交互式映射"""
        if not hasattr(self, 'interactive_mappings') or not self.interactive_mappings:
            # 如果没有交互式映射，显示提示
            self.mapping_tree.insert("", "end", values=(
                self.language_manager.get_text("dialog_messages.no_interactive_mappings_display"),
                self.language_manager.get_text("dialog_messages.create_mappings_prompt"),
                "", "",
                self.language_manager.get_text("dialog_messages.interactive_type")
            ))
            return

        for mapping_id, mapping in self.interactive_mappings.items():
            self.mapping_tree.insert("", "end", values=(
                mapping_id,
                mapping['source_cell'],
                mapping['dest_sheet'],
                mapping['dest_cell'],
                self.language_manager.get_text("dialog_messages.interactive_type")
            ))

    def load_legacy_mappings_display(self):
        """显示传统映射规则"""
        for sheet_name, config in self.mapping_config.items():
            target_sheet = config['target_sheet']
            source_cells = config['source_cells']
            target_cells = config['target_cells']

            for src_cell, tgt_template in zip(source_cells, target_cells):
                if src_cell and tgt_template:
                    self.mapping_tree.insert("", "end", values=(
                        sheet_name,
                        src_cell,
                        target_sheet,
                        tgt_template,
                        self.language_manager.get_text("dialog_messages.legacy_rules_type")
                    ))

    def refresh_mapping_display(self):
        """刷新映射显示"""
        # 更新映射类型标签
        if hasattr(self, 'mapping_type_label'):
            mapping_type = self.mapping_type_var.get()
            # 重新获取当前语言的显示文本
            self.mapping_type_display = {
                "interactive": self.language_manager.get_text("mapping_type_interactive"),
                "legacy": self.language_manager.get_text("mapping_type_legacy")
            }
            display_text = self.mapping_type_display.get(mapping_type, mapping_type)
            self.mapping_type_label.config(text=display_text)

        self.load_mapping_config()

    def load_interactive_mappings_to_config(self):
        """从交互式映射加载到配置界面"""
        if not hasattr(self, 'interactive_mappings') or not self.interactive_mappings:
            messagebox.showwarning(self.language_manager.get_text("messages.warning"), self.language_manager.get_text("dialog_messages.no_interactive_mappings_warning"))
            return

        # 切换到交互式映射显示
        self.mapping_type_var.set("interactive")
        self.refresh_mapping_display()

        messagebox.showinfo(self.language_manager.get_text("messages.success"), self.language_manager.get_text("dialog_messages.mappings_loaded_count").format(len(self.interactive_mappings)))

    def update_interactive_mapping_display(self):
        """更新交互式映射显示"""
        # 清空现有显示
        for item in self.interactive_mapping_tree.get_children():
            self.interactive_mapping_tree.delete(item)

        # 添加映射关系
        for mapping_id, mapping in self.interactive_mappings.items():
            source_file = os.path.basename(mapping['source_file'])
            dest_file = os.path.basename(mapping['dest_file'])

            self.interactive_mapping_tree.insert("", "end", values=(
                mapping_id,
                source_file,
                mapping['source_sheet'],
                mapping['source_cell'],
                dest_file,
                mapping['dest_sheet'],
                mapping['dest_cell']
            ))

    def delete_mapping(self, event):
        """删除选中的映射关系"""
        selection = self.interactive_mapping_tree.selection()
        if not selection:
            return

        item = selection[0]
        values = self.interactive_mapping_tree.item(item, 'values')
        mapping_id = values[0]

        if messagebox.askyesno("确认删除", f"确定要删除映射 {mapping_id} 吗？"):
            if mapping_id in self.interactive_mappings:
                del self.interactive_mappings[mapping_id]
                self.update_interactive_mapping_display()
                self.log_message(f"已删除映射: {mapping_id}")

    def save_mappings(self):
        """保存映射配置到文件"""
        if not self.interactive_mappings:
            messagebox.showwarning("警告", "没有映射关系可保存")
            return

        file_path = filedialog.asksaveasfilename(
            title="保存映射配置",
            defaultextension=".json",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")]
        )

        if file_path:
            try:
                import json
                with open(file_path, 'w', encoding='utf-8') as f:
                    json.dump(self.interactive_mappings, f, ensure_ascii=False, indent=2)
                messagebox.showinfo("成功", f"映射配置已保存到: {file_path}")
                self.log_message(f"映射配置已保存到: {file_path}")

                # 如果映射配置界面存在，自动刷新显示
                if hasattr(self, 'mapping_type_var'):
                    self.mapping_type_var.set("interactive")
                    self.refresh_mapping_display()
            except Exception as e:
                messagebox.showerror("错误", f"保存映射配置失败: {str(e)}")

    def load_mappings(self):
        """从文件加载映射配置"""
        file_path = filedialog.askopenfilename(
            title="加载映射配置",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")]
        )

        if file_path:
            try:
                import json
                with open(file_path, 'r', encoding='utf-8') as f:
                    loaded_mappings = json.load(f)

                self.interactive_mappings.update(loaded_mappings)
                self.update_interactive_mapping_display()
                messagebox.showinfo("成功", f"已加载 {len(loaded_mappings)} 个映射关系")
                self.log_message(f"从 {file_path} 加载了 {len(loaded_mappings)} 个映射关系")

                # 如果映射配置界面存在，自动刷新显示
                if hasattr(self, 'mapping_type_var'):
                    self.mapping_type_var.set("interactive")
                    self.refresh_mapping_display()
            except Exception as e:
                messagebox.showerror("错误", f"加载映射配置失败: {str(e)}")

    def clear_mappings(self):
        """清空所有映射关系"""
        if not self.interactive_mappings:
            messagebox.showinfo("提示", "没有映射关系需要清空")
            return

        if messagebox.askyesno("确认清空", "确定要清空所有映射关系吗？"):
            self.interactive_mappings.clear()
            self.update_interactive_mapping_display()
            self.log_message("已清空所有映射关系")

    def show_visual_mapping_dialog(self):
        """显示可视化映射对话框"""
        if not self.current_source_wb or not self.current_dest_wb:
            messagebox.showwarning("警告", "请先打开源文件和目标文件")
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("可视化单元格映射")
        dialog.geometry("1200x800")
        dialog.transient(self.root)
        dialog.grab_set()

        # 创建主框架
        main_frame = ttk.Frame(dialog)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 创建左右分栏
        paned_window = ttk.PanedWindow(main_frame, orient=tk.HORIZONTAL)
        paned_window.pack(fill=tk.BOTH, expand=True)

        # 源文件面板
        source_frame = ttk.LabelFrame(paned_window, text="源文件", padding=10)
        paned_window.add(source_frame, weight=1)

        # 目标文件面板
        dest_frame = ttk.LabelFrame(paned_window, text="目标文件", padding=10)
        paned_window.add(dest_frame, weight=1)

        # 创建工作表选择和单元格网格
        self.create_worksheet_viewer(source_frame, self.current_source_wb, "source", dialog)
        self.create_worksheet_viewer(dest_frame, self.current_dest_wb, "dest", dialog)

        # 底部控制面板
        control_frame = ttk.Frame(main_frame)
        control_frame.pack(fill=tk.X, pady=(10, 0))

        # 当前选择显示
        selection_frame = ttk.LabelFrame(control_frame, text="当前选择", padding=10)
        selection_frame.pack(fill=tk.X, pady=(0, 10))

        self.source_selection_var = tk.StringVar(value="未选择")
        self.dest_selection_var = tk.StringVar(value="未选择")

        ttk.Label(selection_frame, text="源单元格:").grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        ttk.Label(selection_frame, textvariable=self.source_selection_var).grid(row=0, column=1, sticky=tk.W, padx=(0, 20))

        ttk.Label(selection_frame, text="目标单元格:").grid(row=0, column=2, sticky=tk.W, padx=(0, 10))
        ttk.Label(selection_frame, textvariable=self.dest_selection_var).grid(row=0, column=3, sticky=tk.W)

        # 操作按钮
        button_frame = ttk.Frame(control_frame)
        button_frame.pack(fill=tk.X)

        ttk.Button(button_frame, text="创建映射",
                  command=lambda: self.create_visual_mapping(dialog)).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(button_frame, text="清除选择",
                  command=self.clear_visual_selection).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(button_frame, text="关闭",
                  command=dialog.destroy).pack(side=tk.RIGHT)

        # 初始化选择状态
        self.visual_source_selection = None
        self.visual_dest_selection = None

    def create_worksheet_viewer(self, parent, workbook, file_type, dialog):
        """创建增强的工作表查看器"""
        # 工作表选择和导航控制
        control_frame = ttk.Frame(parent)
        control_frame.pack(fill=tk.X, pady=(0, 10))

        # 第一行：工作表选择
        sheet_frame = ttk.Frame(control_frame)
        sheet_frame.pack(fill=tk.X, pady=(0, 5))

        ttk.Label(sheet_frame, text="工作表:").pack(side=tk.LEFT, padx=(0, 10))

        sheet_var = tk.StringVar()
        sheet_combo = ttk.Combobox(sheet_frame, textvariable=sheet_var,
                                  values=workbook.sheetnames, state="readonly", width=20)
        sheet_combo.pack(side=tk.LEFT, padx=(0, 20))

        # 工作表统计信息
        stats_var = tk.StringVar(value="选择工作表查看统计信息")
        stats_label = ttk.Label(sheet_frame, textvariable=stats_var, foreground="blue")
        stats_label.pack(side=tk.LEFT)

        # 第二行：导航控制
        nav_frame = ttk.Frame(control_frame)
        nav_frame.pack(fill=tk.X, pady=(0, 5))

        # 直接跳转到单元格
        ttk.Label(nav_frame, text="跳转到:").pack(side=tk.LEFT, padx=(0, 5))
        goto_var = tk.StringVar()
        goto_entry = ttk.Entry(nav_frame, textvariable=goto_var, width=10)
        goto_entry.pack(side=tk.LEFT, padx=(0, 5))

        ttk.Button(nav_frame, text="跳转",
                  command=lambda: self.goto_cell(goto_var.get(), file_type)).pack(side=tk.LEFT, padx=(0, 10))

        # 快速导航按钮
        ttk.Button(nav_frame, text="首行",
                  command=lambda: self.goto_cell("A1", file_type)).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(nav_frame, text="末行",
                  command=lambda: self.goto_last_row(file_type)).pack(side=tk.LEFT, padx=(0, 5))

        # 数据追加模式（仅对目标文件显示）
        if file_type == "dest":
            append_var = tk.BooleanVar()
            append_check = ttk.Checkbutton(nav_frame, text="追加模式", variable=append_var,
                                          command=lambda: self.toggle_append_mode(append_var.get(), file_type))
            append_check.pack(side=tk.LEFT, padx=(10, 5))

            # 追加位置显示
            append_info_var = tk.StringVar(value="")
            append_info_label = ttk.Label(nav_frame, textvariable=append_info_var, foreground="green")
            append_info_label.pack(side=tk.LEFT, padx=(5, 0))
        else:
            append_var = None
            append_info_var = None

        # 第三行：分页控制
        page_frame = ttk.Frame(control_frame)
        page_frame.pack(fill=tk.X)

        ttk.Label(page_frame, text="显示范围:").pack(side=tk.LEFT, padx=(0, 5))

        # 起始行列输入
        ttk.Label(page_frame, text="行:").pack(side=tk.LEFT, padx=(5, 2))
        start_row_var = tk.StringVar(value="1")
        start_row_entry = ttk.Entry(page_frame, textvariable=start_row_var, width=6)
        start_row_entry.pack(side=tk.LEFT, padx=(0, 5))

        ttk.Label(page_frame, text="列:").pack(side=tk.LEFT, padx=(5, 2))
        start_col_var = tk.StringVar(value="A")
        start_col_entry = ttk.Entry(page_frame, textvariable=start_col_var, width=4)
        start_col_entry.pack(side=tk.LEFT, padx=(0, 10))

        # 显示大小控制
        ttk.Label(page_frame, text="显示:").pack(side=tk.LEFT, padx=(5, 2))
        rows_to_show_var = tk.StringVar(value="30")
        rows_entry = ttk.Entry(page_frame, textvariable=rows_to_show_var, width=4)
        rows_entry.pack(side=tk.LEFT, padx=(0, 2))
        ttk.Label(page_frame, text="行").pack(side=tk.LEFT, padx=(0, 5))

        cols_to_show_var = tk.StringVar(value="20")
        cols_entry = ttk.Entry(page_frame, textvariable=cols_to_show_var, width=4)
        cols_entry.pack(side=tk.LEFT, padx=(0, 2))
        ttk.Label(page_frame, text="列").pack(side=tk.LEFT, padx=(0, 10))

        ttk.Button(page_frame, text="刷新视图",
                  command=lambda: self.refresh_grid_view(file_type)).pack(side=tk.LEFT)

        # 单元格网格框架
        grid_frame = ttk.Frame(parent)
        grid_frame.pack(fill=tk.BOTH, expand=True)

        # 创建滚动画布
        canvas = tk.Canvas(grid_frame, bg='white')
        v_scrollbar = ttk.Scrollbar(grid_frame, orient=tk.VERTICAL, command=canvas.yview)
        h_scrollbar = ttk.Scrollbar(grid_frame, orient=tk.HORIZONTAL, command=canvas.xview)
        scrollable_frame = ttk.Frame(canvas)

        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)

        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        h_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)

        # 存储控件引用以便后续使用
        viewer_data = {
            'workbook': workbook,
            'file_type': file_type,
            'sheet_var': sheet_var,
            'stats_var': stats_var,
            'goto_var': goto_var,
            'start_row_var': start_row_var,
            'start_col_var': start_col_var,
            'rows_to_show_var': rows_to_show_var,
            'cols_to_show_var': cols_to_show_var,
            'append_var': append_var,
            'append_info_var': append_info_var if file_type == "dest" else None,
            'canvas': canvas,
            'scrollable_frame': scrollable_frame,
            'current_worksheet': None,
            'grid_buttons': {},
            'last_data_row': 0
        }

        # 存储viewer数据
        if not hasattr(self, 'worksheet_viewers'):
            self.worksheet_viewers = {}
        self.worksheet_viewers[file_type] = viewer_data

        def update_grid():
            """更新单元格网格"""
            self.update_worksheet_grid(file_type)

        def update_stats():
            """更新工作表统计信息"""
            sheet_name = sheet_var.get()
            if not sheet_name:
                stats_var.set("选择工作表查看统计信息")
                return

            try:
                worksheet = workbook[sheet_name]
                viewer_data['current_worksheet'] = worksheet

                # 计算实际数据范围
                max_row_with_data = 0
                max_col_with_data = 0
                total_cells_with_data = 0

                for row in worksheet.iter_rows():
                    for cell in row:
                        if cell.value is not None:
                            max_row_with_data = max(max_row_with_data, cell.row)
                            max_col_with_data = max(max_col_with_data, cell.column)
                            total_cells_with_data += 1

                if max_row_with_data == 0:
                    stats_var.set("工作表为空")
                else:
                    max_col_letter = get_column_letter(max_col_with_data)
                    # 更详细的统计信息
                    stats_info = f"数据范围: A1:{max_col_letter}{max_row_with_data} | "
                    stats_info += f"数据行数: {max_row_with_data} | 数据列数: {max_col_with_data} | "
                    stats_info += f"有数据单元格: {total_cells_with_data}"

                    # 如果是目标文件且有追加模式信息，添加下一个可用行
                    if file_type == "dest":
                        next_row = max_row_with_data + 1
                        stats_info += f" | 下一可用行: {next_row}"

                    stats_var.set(stats_info)

                # 存储统计信息到viewer_data
                viewer_data['last_data_row'] = max_row_with_data
                viewer_data['last_data_col'] = max_col_with_data
                viewer_data['total_data_cells'] = total_cells_with_data

                # 更新网格
                update_grid()

            except Exception as e:
                stats_var.set(f"统计失败: {str(e)}")

        # 绑定工作表选择变化事件
        sheet_combo.bind('<<ComboboxSelected>>', lambda e: update_stats())

        # 绑定导航控件事件
        goto_entry.bind('<Return>', lambda e: self.goto_cell(goto_var.get(), file_type))
        start_row_entry.bind('<Return>', lambda e: self.refresh_grid_view(file_type))
        start_col_entry.bind('<Return>', lambda e: self.refresh_grid_view(file_type))
        rows_entry.bind('<Return>', lambda e: self.refresh_grid_view(file_type))
        cols_entry.bind('<Return>', lambda e: self.refresh_grid_view(file_type))

        # 默认选择第一个工作表
        if workbook.sheetnames:
            sheet_combo.set(workbook.sheetnames[0])
            update_stats()

    def create_tooltip(self, widget, text):
        """创建工具提示"""
        def on_enter(event):
            tooltip = tk.Toplevel()
            tooltip.wm_overrideredirect(True)
            tooltip.wm_geometry(f"+{event.x_root+10}+{event.y_root+10}")
            label = tk.Label(tooltip, text=text, background="lightyellow",
                           relief="solid", borderwidth=1, font=("Arial", 9))
            label.pack()
            widget.tooltip = tooltip

        def on_leave(event):
            if hasattr(widget, 'tooltip'):
                widget.tooltip.destroy()
                del widget.tooltip

        widget.bind("<Enter>", on_enter)
        widget.bind("<Leave>", on_leave)

    def select_cell(self, cell_address, sheet_name, file_type, dialog):
        """选择单元格"""
        if file_type == "source":
            self.visual_source_selection = {
                "sheet": sheet_name,
                "cell": cell_address,
                "file": self.source_file_path
            }
            self.source_selection_var.set(f"{sheet_name}!{cell_address}")
        else:
            self.visual_dest_selection = {
                "sheet": sheet_name,
                "cell": cell_address,
                "file": self.destination_file_path
            }
            self.dest_selection_var.set(f"{sheet_name}!{cell_address}")

        self.log_message(f"已选择{file_type}单元格: {sheet_name}!{cell_address}")

    def select_cell_with_visual_feedback(self, cell_address, sheet_name, file_type, dialog, button):
        """带视觉反馈的单元格选择"""
        # 先重置之前选择的按钮样式
        if hasattr(self, f'selected_{file_type}_button') and getattr(self, f'selected_{file_type}_button'):
            prev_button = getattr(self, f'selected_{file_type}_button')
            # 恢复按钮的原始背景色
            if file_type == "dest":
                # 检查是否是可写入区域
                viewer_data = self.worksheet_viewers.get(file_type, {})
                worksheet = viewer_data.get('current_worksheet')
                if worksheet:
                    row, col = coordinate_to_tuple(cell_address)
                    if row > worksheet.max_row:
                        prev_button.configure(bg='lightgreen', relief=tk.RAISED)  # 可写入区域
                    else:
                        prev_button.configure(bg='white', relief=tk.RAISED)  # 普通区域
                else:
                    prev_button.configure(bg='white', relief=tk.RAISED)
            else:
                prev_button.configure(bg='white', relief=tk.RAISED)

        # 设置当前按钮样式
        if file_type == "source":
            button.configure(bg='lightblue', relief=tk.SUNKEN)
            self.selected_source_button = button
        else:
            button.configure(bg='lightgreen', relief=tk.SUNKEN)
            self.selected_dest_button = button

        # 调用原始选择方法
        self.select_cell(cell_address, sheet_name, file_type, dialog)

    def clear_visual_selection(self):
        """清除可视化选择"""
        # 重置按钮样式
        if hasattr(self, 'selected_source_button') and self.selected_source_button:
            self.selected_source_button.configure(bg='white', relief=tk.RAISED)
            self.selected_source_button = None

        if hasattr(self, 'selected_dest_button') and self.selected_dest_button:
            # 恢复目标按钮的原始背景色
            viewer_data = self.worksheet_viewers.get("dest", {})
            worksheet = viewer_data.get('current_worksheet')
            if worksheet and hasattr(self, 'visual_dest_selection') and self.visual_dest_selection:
                # 检查之前选择的单元格是否是可写入区域
                cell_address = self.visual_dest_selection.get('cell', '')
                if cell_address:
                    try:
                        row, col = coordinate_to_tuple(cell_address)
                        if row > worksheet.max_row:
                            self.selected_dest_button.configure(bg='lightgreen', relief=tk.RAISED)  # 可写入区域
                        else:
                            self.selected_dest_button.configure(bg='white', relief=tk.RAISED)  # 普通区域
                    except:
                        self.selected_dest_button.configure(bg='white', relief=tk.RAISED)
                else:
                    self.selected_dest_button.configure(bg='white', relief=tk.RAISED)
            else:
                self.selected_dest_button.configure(bg='white', relief=tk.RAISED)
            self.selected_dest_button = None

        self.visual_source_selection = None
        self.visual_dest_selection = None
        self.source_selection_var.set("未选择")
        self.dest_selection_var.set("未选择")

    def create_visual_mapping(self, dialog):
        """创建可视化映射"""
        if not self.visual_source_selection or not self.visual_dest_selection:
            messagebox.showwarning("警告", "请先选择源单元格和目标单元格")
            return

        try:
            # 生成映射ID
            mapping_id = f"MAP_{len(self.interactive_mappings) + 1:03d}"

            # 保存映射关系
            self.interactive_mappings[mapping_id] = {
                "source_file": self.visual_source_selection["file"],
                "source_sheet": self.visual_source_selection["sheet"],
                "source_cell": self.visual_source_selection["cell"],
                "dest_file": self.visual_dest_selection["file"],
                "dest_sheet": self.visual_dest_selection["sheet"],
                "dest_cell": self.visual_dest_selection["cell"]
            }

            # 更新界面显示
            self.update_interactive_mapping_display()

            # 清除选择
            self.clear_visual_selection()

            self.log_message(f"已创建可视化映射: {mapping_id}")
            messagebox.showinfo("成功", f"映射 {mapping_id} 创建成功！")

        except Exception as e:
            messagebox.showerror("错误", f"创建映射失败: {str(e)}")

    def show_batch_mapping_dialog(self):
        """显示批量映射对话框"""
        if not self.current_source_wb or not self.current_dest_wb:
            messagebox.showwarning("警告", "请先打开源文件和目标文件")
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("批量单元格映射")
        dialog.geometry("800x600")
        dialog.transient(self.root)
        dialog.grab_set()

        # 配置框架
        config_frame = ttk.LabelFrame(dialog, text="批量映射配置", padding=10)
        config_frame.pack(fill=tk.X, padx=10, pady=10)

        # 源配置
        source_config_frame = ttk.Frame(config_frame)
        source_config_frame.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(source_config_frame, text="源工作表:").grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        source_sheet_var = tk.StringVar()
        source_sheet_combo = ttk.Combobox(source_config_frame, textvariable=source_sheet_var,
                                         values=self.current_source_wb.sheetnames, state="readonly")
        source_sheet_combo.grid(row=0, column=1, sticky=tk.W+tk.E, padx=(0, 20))

        ttk.Label(source_config_frame, text="起始单元格:").grid(row=0, column=2, sticky=tk.W, padx=(0, 10))
        source_start_var = tk.StringVar(value="A1")
        source_start_entry = ttk.Entry(source_config_frame, textvariable=source_start_var, width=10)
        source_start_entry.grid(row=0, column=3, sticky=tk.W, padx=(0, 20))

        ttk.Label(source_config_frame, text="结束单元格:").grid(row=0, column=4, sticky=tk.W, padx=(0, 10))
        source_end_var = tk.StringVar(value="C10")
        source_end_entry = ttk.Entry(source_config_frame, textvariable=source_end_var, width=10)
        source_end_entry.grid(row=0, column=5, sticky=tk.W)

        source_config_frame.columnconfigure(1, weight=1)

        # 目标配置
        dest_config_frame = ttk.Frame(config_frame)
        dest_config_frame.pack(fill=tk.X)

        ttk.Label(dest_config_frame, text="目标工作表:").grid(row=0, column=0, sticky=tk.W, padx=(0, 10))
        dest_sheet_var = tk.StringVar()
        dest_sheet_combo = ttk.Combobox(dest_config_frame, textvariable=dest_sheet_var,
                                       values=self.current_dest_wb.sheetnames, state="readonly")
        dest_sheet_combo.grid(row=0, column=1, sticky=tk.W+tk.E, padx=(0, 20))

        ttk.Label(dest_config_frame, text="起始单元格:").grid(row=0, column=2, sticky=tk.W, padx=(0, 10))
        dest_start_var = tk.StringVar(value="A1")
        dest_start_entry = ttk.Entry(dest_config_frame, textvariable=dest_start_var, width=10)
        dest_start_entry.grid(row=0, column=3, sticky=tk.W)

        dest_config_frame.columnconfigure(1, weight=1)

        # 预览区域
        preview_frame = ttk.LabelFrame(dialog, text="批量映射预览", padding=10)
        preview_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

        # 创建预览表格
        preview_columns = ("源单元格", "源值", "目标单元格", "目标值")
        preview_tree = ttk.Treeview(preview_frame, columns=preview_columns, show="headings", height=15)

        for col in preview_columns:
            preview_tree.heading(col, text=col)
            preview_tree.column(col, width=150)

        preview_scrollbar = ttk.Scrollbar(preview_frame, orient=tk.VERTICAL, command=preview_tree.yview)
        preview_tree.config(yscrollcommand=preview_scrollbar.set)

        preview_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        preview_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 按钮区域
        button_frame = ttk.Frame(dialog)
        button_frame.pack(fill=tk.X, padx=10, pady=(0, 10))

        def preview_batch_mapping():
            """预览批量映射"""
            try:
                # 清空预览
                for item in preview_tree.get_children():
                    preview_tree.delete(item)

                source_sheet = source_sheet_var.get()
                source_start = source_start_var.get().upper()
                source_end = source_end_var.get().upper()
                dest_sheet = dest_sheet_var.get()
                dest_start = dest_start_var.get().upper()

                if not all([source_sheet, source_start, source_end, dest_sheet, dest_start]):
                    return

                # 解析单元格范围
                min_col, min_row, max_col, max_row = range_boundaries(f"{source_start}:{source_end}")

                source_ws = self.current_source_wb[source_sheet]
                dest_ws = self.current_dest_wb[dest_sheet]

                # 解析目标起始位置
                dest_row, dest_col = coordinate_to_tuple(dest_start)

                # 生成映射预览
                for row in range(min_row, max_row + 1):
                    for col in range(min_col, max_col + 1):
                        source_cell = f"{get_column_letter(col)}{row}"
                        source_value = source_ws[source_cell].value

                        # 计算目标单元格位置
                        target_row = dest_row + (row - min_row)
                        target_col = dest_col + (col - min_col)
                        target_cell = f"{get_column_letter(target_col)}{target_row}"
                        target_value = dest_ws[target_cell].value

                        preview_tree.insert("", "end", values=(
                            f"{source_sheet}!{source_cell}",
                            str(source_value) if source_value else "",
                            f"{dest_sheet}!{target_cell}",
                            str(target_value) if target_value else ""
                        ))

            except Exception as e:
                messagebox.showerror("错误", f"预览失败: {str(e)}")

        def create_batch_mapping():
            """创建批量映射"""
            try:
                source_sheet = source_sheet_var.get()
                source_start = source_start_var.get().upper()
                source_end = source_end_var.get().upper()
                dest_sheet = dest_sheet_var.get()
                dest_start = dest_start_var.get().upper()

                if not all([source_sheet, source_start, source_end, dest_sheet, dest_start]):
                    messagebox.showwarning("警告", "请填写完整的配置信息")
                    return

                # 解析单元格范围
                min_col, min_row, max_col, max_row = range_boundaries(f"{source_start}:{source_end}")
                dest_row, dest_col = coordinate_to_tuple(dest_start)

                created_count = 0

                # 创建批量映射
                for row in range(min_row, max_row + 1):
                    for col in range(min_col, max_col + 1):
                        source_cell = f"{get_column_letter(col)}{row}"

                        # 计算目标单元格位置
                        target_row = dest_row + (row - min_row)
                        target_col = dest_col + (col - min_col)
                        target_cell = f"{get_column_letter(target_col)}{target_row}"

                        # 生成映射ID
                        mapping_id = f"BATCH_{len(self.interactive_mappings) + 1:03d}"

                        # 保存映射关系
                        self.interactive_mappings[mapping_id] = {
                            "source_file": self.source_file_path,
                            "source_sheet": source_sheet,
                            "source_cell": source_cell,
                            "dest_file": self.destination_file_path,
                            "dest_sheet": dest_sheet,
                            "dest_cell": target_cell
                        }
                        created_count += 1

                # 更新界面显示
                self.update_interactive_mapping_display()

                messagebox.showinfo("成功", f"成功创建 {created_count} 个批量映射！")
                self.log_message(f"创建了 {created_count} 个批量映射")
                dialog.destroy()

            except Exception as e:
                messagebox.showerror("错误", f"创建批量映射失败: {str(e)}")

        ttk.Button(button_frame, text="预览", command=preview_batch_mapping).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(button_frame, text="创建批量映射", command=create_batch_mapping).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(button_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT)

    def execute_interactive_mappings(self):
        """执行交互式映射"""
        if not self.interactive_mappings:
            messagebox.showwarning("警告", "没有可执行的交互式映射")
            return

        # 验证映射前提条件
        self.log_message("正在验证映射前提条件...")
        validation_result = self.validate_mapping_prerequisites(self.interactive_mappings)

        if not validation_result["valid"]:
            error_msg = "映射验证失败，无法执行：\n\n" + "\n".join(validation_result["issues"])
            messagebox.showerror("验证失败", error_msg)
            self.log_message("映射验证失败，操作已取消")
            return

        # 显示警告（如果有）
        if validation_result["warnings"]:
            warning_msg = "发现以下警告：\n\n" + "\n".join(validation_result["warnings"]) + "\n\n是否继续执行？"
            if not messagebox.askyesno("警告", warning_msg):
                return

        # 确认执行
        if not messagebox.askyesno("确认执行", f"确定要执行 {len(self.interactive_mappings)} 个交互式映射吗？"):
            return

        try:
            self.log_message("开始执行交互式映射...")

            # 按文件分组映射
            file_groups = {}
            for mapping_id, mapping in self.interactive_mappings.items():
                source_file = mapping['source_file']
                dest_file = mapping['dest_file']
                key = (source_file, dest_file)

                if key not in file_groups:
                    file_groups[key] = []
                file_groups[key].append((mapping_id, mapping))

            total_executed = 0

            # 逐组执行映射
            for (source_file, dest_file), mappings in file_groups.items():
                try:
                    # 打开源文件和目标文件
                    source_wb = load_workbook(source_file, data_only=True)
                    dest_wb = load_workbook(dest_file)

                    self.log_message(f"处理文件对: {os.path.basename(source_file)} -> {os.path.basename(dest_file)}")

                    # 执行映射
                    for mapping_id, mapping in mappings:
                        try:
                            source_sheet = source_wb[mapping['source_sheet']]
                            dest_sheet = dest_wb[mapping['dest_sheet']]

                            # 读取源数据
                            source_value = source_sheet[mapping['source_cell']].value

                            # 写入目标位置
                            dest_sheet[mapping['dest_cell']] = source_value

                            self.log_message(f"执行映射 {mapping_id}: {mapping['source_sheet']}!{mapping['source_cell']}({source_value}) -> {mapping['dest_sheet']}!{mapping['dest_cell']}")
                            total_executed += 1

                        except Exception as e:
                            self.log_message(f"执行映射 {mapping_id} 失败: {str(e)}")

                    # 保存目标文件
                    dest_wb.save(dest_file)
                    self.log_message(f"已保存目标文件: {dest_file}")

                    source_wb.close()
                    dest_wb.close()

                except Exception as e:
                    self.log_message(f"处理文件对失败: {str(e)}")

            messagebox.showinfo("完成", f"交互式映射执行完成！\n成功执行: {total_executed} 个映射")
            self.log_message(f"交互式映射执行完成，成功执行 {total_executed} 个映射")

        except Exception as e:
            error_msg = f"执行交互式映射失败: {str(e)}"
            messagebox.showerror("错误", error_msg)
            self.log_message(error_msg)

    def validate_mappings(self):
        """验证映射关系"""
        if not self.interactive_mappings:
            messagebox.showinfo("提示", "没有映射关系需要验证")
            return

        # 创建验证结果对话框
        dialog = tk.Toplevel(self.root)
        dialog.title("映射验证结果")
        dialog.geometry("800x600")
        dialog.transient(self.root)
        dialog.grab_set()

        # 验证结果显示
        result_frame = ttk.LabelFrame(dialog, text="验证结果", padding=10)
        result_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 创建结果表格
        result_columns = ("映射ID", "状态", "问题描述", "源文件", "目标文件")
        result_tree = ttk.Treeview(result_frame, columns=result_columns, show="headings", height=20)

        for col in result_columns:
            result_tree.heading(col, text=col)
            if col in ["源文件", "目标文件"]:
                result_tree.column(col, width=150)
            elif col == "问题描述":
                result_tree.column(col, width=200)
            else:
                result_tree.column(col, width=100)

        result_scrollbar = ttk.Scrollbar(result_frame, orient=tk.VERTICAL, command=result_tree.yview)
        result_tree.config(yscrollcommand=result_scrollbar.set)

        result_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        result_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 统计信息
        stats_frame = ttk.Frame(dialog)
        stats_frame.pack(fill=tk.X, padx=10, pady=(0, 10))

        stats_label = ttk.Label(stats_frame, text="验证中...")
        stats_label.pack(side=tk.LEFT)

        # 关闭按钮
        ttk.Button(dialog, text="关闭", command=dialog.destroy).pack(pady=(0, 10))

        # 执行验证
        def perform_validation():
            valid_count = 0
            invalid_count = 0

            for mapping_id, mapping in self.interactive_mappings.items():
                issues = []
                status = "有效"

                try:
                    # 检查源文件
                    if not os.path.exists(mapping['source_file']):
                        issues.append("源文件不存在")
                        status = "无效"

                    # 检查目标文件
                    if not os.path.exists(mapping['dest_file']):
                        issues.append("目标文件不存在")
                        status = "无效"

                    # 如果文件存在，检查工作表和单元格
                    if status == "有效":
                        try:
                            # 检查源工作表和单元格
                            source_wb = load_workbook(mapping['source_file'], data_only=True)
                            if mapping['source_sheet'] not in source_wb.sheetnames:
                                issues.append(f"源工作表 '{mapping['source_sheet']}' 不存在")
                                status = "无效"
                            else:
                                source_sheet = source_wb[mapping['source_sheet']]
                                try:
                                    source_sheet[mapping['source_cell']]
                                except:
                                    issues.append(f"源单元格 '{mapping['source_cell']}' 无效")
                                    status = "无效"
                            source_wb.close()

                            # 检查目标工作表和单元格
                            dest_wb = load_workbook(mapping['dest_file'])
                            if mapping['dest_sheet'] not in dest_wb.sheetnames:
                                issues.append(f"目标工作表 '{mapping['dest_sheet']}' 不存在")
                                status = "无效"
                            else:
                                dest_sheet = dest_wb[mapping['dest_sheet']]
                                try:
                                    dest_sheet[mapping['dest_cell']]
                                except:
                                    issues.append(f"目标单元格 '{mapping['dest_cell']}' 无效")
                                    status = "无效"
                            dest_wb.close()

                        except Exception as e:
                            issues.append(f"文件访问错误: {str(e)}")
                            status = "无效"

                    if status == "有效":
                        valid_count += 1
                    else:
                        invalid_count += 1

                    # 添加到结果表格
                    result_tree.insert("", "end", values=(
                        mapping_id,
                        status,
                        "; ".join(issues) if issues else "无问题",
                        os.path.basename(mapping['source_file']),
                        os.path.basename(mapping['dest_file'])
                    ))

                except Exception as e:
                    invalid_count += 1
                    result_tree.insert("", "end", values=(
                        mapping_id,
                        "错误",
                        f"验证失败: {str(e)}",
                        os.path.basename(mapping.get('source_file', '')),
                        os.path.basename(mapping.get('dest_file', ''))
                    ))

            # 更新统计信息
            total_count = len(self.interactive_mappings)
            stats_text = f"总计: {total_count} 个映射 | 有效: {valid_count} 个 | 无效: {invalid_count} 个"
            stats_label.config(text=stats_text)

            self.log_message(f"映射验证完成: {stats_text}")

        # 在新线程中执行验证以避免界面冻结
        import threading
        validation_thread = threading.Thread(target=perform_validation)
        validation_thread.daemon = True
        validation_thread.start()

    def validate_mapping_data_quality(self):
        """验证映射数据质量并生成报告"""
        if not hasattr(self, 'interactive_mappings') or not self.interactive_mappings:
            messagebox.showwarning(self.language_manager.get_text("messages.warning"), "没有可验证的映射关系！\n请先创建映射关系。")
            return

        # 显示进度对话框
        progress_dialog = tk.Toplevel(self.root)
        progress_dialog.title("数据质量验证")
        progress_dialog.geometry("400x150")
        progress_dialog.transient(self.root)
        progress_dialog.grab_set()

        # 进度标签
        progress_label = ttk.Label(progress_dialog, text="正在验证数据质量...")
        progress_label.pack(pady=20)

        # 进度条
        progress_bar = ttk.Progressbar(progress_dialog, mode='indeterminate')
        progress_bar.pack(fill=tk.X, padx=20, pady=10)
        progress_bar.start()

        def run_validation():
            try:
                # 执行数据质量验证
                validation_result = self.validate_data_quality(self.interactive_mappings, generate_report=True)

                # 在主线程中更新UI
                self.root.after(0, lambda: self.show_validation_results(validation_result, progress_dialog))

            except Exception as e:
                error_msg = f"数据验证失败: {str(e)}"
                self.root.after(0, lambda: self.show_validation_error(error_msg, progress_dialog))

        # 在后台线程中运行验证
        validation_thread = threading.Thread(target=run_validation)
        validation_thread.daemon = True
        validation_thread.start()

    def show_validation_results(self, validation_result, progress_dialog):
        """显示验证结果"""
        progress_dialog.destroy()

        # 创建结果显示窗口
        result_window = tk.Toplevel(self.root)
        result_window.title("数据质量验证结果")
        result_window.geometry("800x600")
        result_window.transient(self.root)

        # 创建主框架
        main_frame = ttk.Frame(result_window)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 统计信息框架
        stats_frame = ttk.LabelFrame(main_frame, text="验证统计", padding=10)
        stats_frame.pack(fill=tk.X, pady=(0, 10))

        stats_text = f"""总映射数: {validation_result['total_mappings']}
有效映射: {validation_result['valid_mappings']}
无效映射: {validation_result['invalid_mappings']}
警告数: {validation_result['warnings']}
错误数: {validation_result['errors']}

数据质量统计:
- 空单元格: {validation_result['statistics']['empty_cells']}
- 无效数据类型: {validation_result['statistics']['invalid_data_types']}
- 格式不一致: {validation_result['statistics']['format_inconsistencies']}
- 缺失值: {validation_result['statistics']['missing_values']}"""

        stats_label = ttk.Label(stats_frame, text=stats_text, justify=tk.LEFT)
        stats_label.pack(anchor=tk.W)

        # 问题列表框架
        issues_frame = ttk.LabelFrame(main_frame, text="发现的问题", padding=10)
        issues_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        # 创建问题列表
        columns = ("映射ID", "严重级别", "问题类型", "详细描述")
        issues_tree = ttk.Treeview(issues_frame, columns=columns, show="headings", height=15)

        for col in columns:
            issues_tree.heading(col, text=col)
            issues_tree.column(col, width=150)

        # 添加滚动条
        issues_scrollbar = ttk.Scrollbar(issues_frame, orient=tk.VERTICAL, command=issues_tree.yview)
        issues_tree.config(yscrollcommand=issues_scrollbar.set)

        issues_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        issues_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 填充问题数据
        for issue in validation_result['issues']:
            issues_tree.insert("", "end", values=(
                issue.get("mapping_id", ""),
                issue.get("severity", ""),
                issue.get("issue", ""),
                issue.get("details", "")
            ))

        # 按钮框架
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=tk.X)

        # 打开报告按钮
        if 'report_file' in validation_result and validation_result['report_file']:
            def open_report():
                try:
                    os.startfile(validation_result['report_file'])
                except Exception as e:
                    messagebox.showerror("错误", f"无法打开报告文件: {str(e)}")

            report_btn = ttk.Button(button_frame, text="打开详细报告", command=open_report)
            report_btn.pack(side=tk.LEFT, padx=(0, 10))

        # 关闭按钮
        close_btn = ttk.Button(button_frame, text="关闭", command=result_window.destroy)
        close_btn.pack(side=tk.RIGHT)

        # 记录日志
        self.log_message(f"数据质量验证完成: 总映射数 {validation_result['total_mappings']}, 发现 {len(validation_result['issues'])} 个问题")

    def show_validation_error(self, error_msg, progress_dialog):
        """显示验证错误"""
        progress_dialog.destroy()
        messagebox.showerror("验证失败", error_msg)
        self.log_message(error_msg)

    def update_worksheet_grid(self, file_type):
        """更新工作表网格显示"""
        if not hasattr(self, 'worksheet_viewers') or file_type not in self.worksheet_viewers:
            return

        viewer_data = self.worksheet_viewers[file_type]
        sheet_name = viewer_data['sheet_var'].get()

        if not sheet_name or not viewer_data['current_worksheet']:
            return

        # 清空现有网格
        scrollable_frame = viewer_data['scrollable_frame']
        for widget in scrollable_frame.winfo_children():
            widget.destroy()

        viewer_data['grid_buttons'].clear()

        try:
            worksheet = viewer_data['current_worksheet']

            # 获取显示参数
            start_row = int(viewer_data['start_row_var'].get() or 1)
            start_col_letter = viewer_data['start_col_var'].get().upper() or 'A'
            rows_to_show = int(viewer_data['rows_to_show_var'].get() or 30)
            cols_to_show = int(viewer_data['cols_to_show_var'].get() or 20)

            # 转换列字母为数字
            start_col = column_index_from_string(start_col_letter)

            # 计算结束位置 - 为目标文件类型特殊处理
            if file_type == "dest":
                # 对于目标文件，允许显示更多行，即使这些行在Excel中还没有数据
                # 确保至少显示到用户指定的行数，或者显示到第100行（如果用户要求更多）
                min_end_row = start_row + rows_to_show - 1
                max_end_row = max(min_end_row, 100)  # 至少显示到第100行
                end_row = max_end_row
            else:
                # 对于源文件，使用原来的逻辑
                end_row = min(start_row + rows_to_show - 1, worksheet.max_row)
            
            end_col = min(start_col + cols_to_show - 1, worksheet.max_column)

            # 创建行列标题
            # 列标题
            for col_idx in range(start_col, end_col + 1):
                col_letter = get_column_letter(col_idx)
                header_btn = tk.Button(
                    scrollable_frame,
                    text=col_letter,
                    width=12,
                    height=1,
                    relief=tk.RAISED,
                    bg='lightgray',
                    state=tk.DISABLED
                )
                header_btn.grid(row=0, column=col_idx-start_col+1, padx=1, pady=1, sticky="nsew")

            # 行标题和数据单元格
            for row_idx in range(start_row, end_row + 1):
                # 行标题
                row_header_btn = tk.Button(
                    scrollable_frame,
                    text=str(row_idx),
                    width=6,
                    height=2,
                    relief=tk.RAISED,
                    bg='lightgray',
                    state=tk.DISABLED
                )
                row_header_btn.grid(row=row_idx-start_row+1, column=0, padx=1, pady=1, sticky="nsew")

                # 数据单元格
                for col_idx in range(start_col, end_col + 1):
                    cell_address = f"{get_column_letter(col_idx)}{row_idx}"
                    
                    # 检查单元格是否在worksheet的实际范围内
                    if row_idx <= worksheet.max_row and col_idx <= worksheet.max_column:
                        cell = worksheet.cell(row=row_idx, column=col_idx)
                        cell_value = str(cell.value) if cell.value is not None else ""
                    else:
                        # 对于超出实际范围的单元格，显示为空
                        cell_value = ""

                    # 限制显示长度
                    if len(cell_value) > 10:
                        display_value = cell_value[:10] + "..."
                    else:
                        display_value = cell_value

                    # 为空白单元格设置不同的背景色
                    if file_type == "dest" and row_idx > worksheet.max_row:
                        # 目标文件中超出实际数据范围的行使用浅绿色背景，表示可写入区域
                        bg_color = 'lightgreen'
                    elif cell_value == "":
                        # 空单元格使用浅灰色背景
                        bg_color = 'lightgray'
                    else:
                        # 有数据的单元格使用白色背景
                        bg_color = 'white'

                    # 创建单元格按钮
                    cell_button = tk.Button(
                        scrollable_frame,
                        text=display_value,
                        width=12,
                        height=2,
                        relief=tk.RAISED,
                        bg=bg_color
                    )

                    # 设置命令
                    cell_button.configure(
                        command=lambda addr=cell_address, sheet=sheet_name, ftype=file_type, btn=cell_button:
                               self.select_cell_with_visual_feedback(addr, sheet, ftype, None, btn)
                    )

                    cell_button.grid(row=row_idx-start_row+1, column=col_idx-start_col+1,
                                   padx=1, pady=1, sticky="nsew")

                    # 存储按钮引用
                    viewer_data['grid_buttons'][cell_address] = cell_button

                    # 添加工具提示
                    if file_type == "dest" and row_idx > worksheet.max_row:
                        tooltip_text = f"{cell_address}: 可写入区域（新行）"
                    else:
                        tooltip_text = f"{cell_address}: {cell_value}"
                    self.create_tooltip(cell_button, tooltip_text)

            # 更新显示范围信息
            range_info = f"显示范围: {get_column_letter(start_col)}{start_row}:{get_column_letter(end_col)}{end_row}"
            if file_type == "dest" and end_row > worksheet.max_row:
                range_info += f" (包含 {end_row - worksheet.max_row} 个可写入行)"
            viewer_data['stats_var'].set(viewer_data['stats_var'].get() + f" | {range_info}")

        except Exception as e:
            error_label = ttk.Label(scrollable_frame, text=f"加载网格失败: {str(e)}")
            error_label.pack()

    def goto_cell(self, cell_address, file_type):
        """跳转到指定单元格"""
        if not cell_address or not hasattr(self, 'worksheet_viewers') or file_type not in self.worksheet_viewers:
            return

        try:
            viewer_data = self.worksheet_viewers[file_type]
            cell_address = cell_address.upper().strip()

            # 解析单元格地址
            row, col = coordinate_to_tuple(cell_address)

            # 更新起始位置
            viewer_data['start_row_var'].set(str(max(1, row - 10)))  # 居中显示
            viewer_data['start_col_var'].set(get_column_letter(max(1, col - 5)))

            # 刷新网格
            self.refresh_grid_view(file_type)

            # 选择该单元格 - 即使单元格在Excel中还没有数据
            self.select_cell(cell_address, viewer_data['sheet_var'].get(), file_type, None)
            
            # 如果有对应的按钮，也更新按钮的视觉反馈
            if cell_address in viewer_data.get('grid_buttons', {}):
                button = viewer_data['grid_buttons'][cell_address]
                self.select_cell_with_visual_feedback(cell_address, viewer_data['sheet_var'].get(), file_type, None, button)

        except Exception as e:
            messagebox.showerror("错误", f"跳转到单元格失败: {str(e)}")

    def goto_last_row(self, file_type):
        """跳转到最后一行数据"""
        if not hasattr(self, 'worksheet_viewers') or file_type not in self.worksheet_viewers:
            return

        try:
            viewer_data = self.worksheet_viewers[file_type]
            worksheet = viewer_data['current_worksheet']

            if not worksheet:
                return

            # 找到最后一行有数据的行
            last_row = 1
            for row in worksheet.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        last_row = max(last_row, cell.row)

            # 跳转到最后一行
            self.goto_cell(f"A{last_row}", file_type)

        except Exception as e:
            messagebox.showerror("错误", f"跳转到最后一行失败: {str(e)}")

    def refresh_grid_view(self, file_type):
        """刷新网格视图"""
        if not hasattr(self, 'worksheet_viewers') or file_type not in self.worksheet_viewers:
            return

        self.update_worksheet_grid(file_type)

    def toggle_append_mode(self, is_append, file_type):
        """切换追加模式"""
        if not hasattr(self, 'worksheet_viewers') or file_type not in self.worksheet_viewers:
            return

        viewer_data = self.worksheet_viewers[file_type]

        if is_append and file_type == "dest":
            # 追加模式：自动跳转到下一个可用行
            try:
                worksheet = viewer_data['current_worksheet']
                if worksheet:
                    # 找到最后一行有数据的行
                    last_row = 1
                    for row in worksheet.iter_rows():
                        for cell in row:
                            if cell.value is not None:
                                last_row = max(last_row, cell.row)

                    # 存储最后数据行
                    viewer_data['last_data_row'] = last_row

                    # 跳转到下一行
                    next_row = last_row + 1
                    
                    # 确保显示范围包含下一行
                    current_start_row = int(viewer_data['start_row_var'].get() or 1)
                    rows_to_show = int(viewer_data['rows_to_show_var'].get() or 30)
                    
                    # 如果下一行不在当前显示范围内，调整起始行
                    if next_row < current_start_row or next_row >= current_start_row + rows_to_show:
                        # 将下一行放在显示范围的中间位置
                        new_start_row = max(1, next_row - rows_to_show // 2)
                        viewer_data['start_row_var'].set(str(new_start_row))
                    
                    # 跳转到下一行
                    self.goto_cell(f"A{next_row}", file_type)

                    # 更新追加信息显示
                    if viewer_data['append_info_var']:
                        viewer_data['append_info_var'].set(f"追加位置: 第{next_row}行 (最后数据行: {last_row})")

                    self.log_message(f"已切换到追加模式，当前位置：第{next_row}行")

            except Exception as e:
                messagebox.showerror("错误", f"切换追加模式失败: {str(e)}")
        else:
            # 关闭追加模式
            if viewer_data.get('append_info_var'):
                viewer_data['append_info_var'].set("")

    def get_next_append_row(self, file_type):
        """获取下一个可追加的行号"""
        if not hasattr(self, 'worksheet_viewers') or file_type not in self.worksheet_viewers:
            return 1

        viewer_data = self.worksheet_viewers[file_type]
        worksheet = viewer_data.get('current_worksheet')

        if not worksheet:
            return 1

        # 找到最后一行有数据的行
        last_row = 1
        for row in worksheet.iter_rows():
            for cell in row:
                if cell.value is not None:
                    last_row = max(last_row, cell.row)

        return last_row + 1

    def start_processing(self):
        """开始处理数据"""
        if not self.excel_files:
            messagebox.showwarning(self.language_manager.get_text("messages.warning"), self.language_manager.get_text("dialog_messages.no_excel_files_found"))
            return

        if not os.path.exists(self.target_file_path):
            messagebox.showerror(self.language_manager.get_text("messages.error"), self.language_manager.get_text("dialog_messages.target_file_not_exist").format(self.target_file_path))
            return

        self.is_processing = True
        self.start_button.config(state=tk.DISABLED)
        self.stop_button.config(state=tk.NORMAL)

        # 清空结果列表
        for item in self.result_tree.get_children():
            self.result_tree.delete(item)

        # 在新线程中执行处理
        thread = Thread(target=self.process_files)
        thread.daemon = True
        thread.start()
    
    def stop_processing(self):
        """停止处理"""
        self.is_processing = False
        self.start_button.config(state=tk.NORMAL)
        self.stop_button.config(state=tk.DISABLED)
        self.progress_var.set(self.language_manager.get_text("dialog_messages.processing_stopped"))
        self.log_message(self.language_manager.get_text("messages.processing_stopped"))
    
    def process_files(self):
        """处理所有Excel文件"""
        try:
            total_files = len(self.excel_files)
            self.progress_bar.config(maximum=total_files)
            
            # 加载目标工作簿
            target_wb = load_workbook(self.target_file_path)
            current_rows = {"Sheet1": 2, "Sheet2": 2, "Sheet3": 2}  # 每个工作表的当前行号
            
            for i, file_info in enumerate(self.excel_files):
                if not self.is_processing:
                    break
                
                file_path = file_info['path']
                file_name = file_info['name']
                
                self.progress_var.set(self.language_manager.get_text("dialog_messages.processing_file").format(file_name, i+1, total_files))
                self.progress_bar.config(value=i)

                start_time = datetime.now()

                try:
                    # 处理单个文件
                    result = self.process_single_file(file_path, target_wb, current_rows)

                    end_time = datetime.now()
                    duration = (end_time - start_time).total_seconds()

                    status = self.language_manager.get_text("dialog_messages.success_status") if result['success'] else self.language_manager.get_text("dialog_messages.failed_status")

                    # 添加到结果列表
                    self.result_tree.insert("", "end", values=(
                        file_name,
                        status,
                        f"{duration:.2f}{self.language_manager.get_text('dialog_messages.seconds_unit')}",
                        result['message']
                    ))

                    self.log_message(f"{file_name}: {result['message']}")

                except Exception as e:
                    error_msg = self.language_manager.get_text("dialog_messages.processing_file_error").format(str(e))
                    self.result_tree.insert("", "end", values=(
                        file_name,
                        self.language_manager.get_text("dialog_messages.error_status"),
                        f"0{self.language_manager.get_text('dialog_messages.seconds_unit')}",
                        error_msg
                    ))
                    self.log_message(f"{file_name}: {error_msg}")
                
                # 更新界面
                self.root.update_idletasks()
            
            # 保存目标工作簿
            if self.is_processing:
                target_wb.save(self.target_file_path)
                self.log_message(self.language_manager.get_text("dialog_messages.target_file_saved").format(self.target_file_path))

            self.progress_bar.config(value=total_files)
            self.progress_var.set(self.language_manager.get_text("dialog_messages.processing_complete") if self.is_processing else self.language_manager.get_text("dialog_messages.processing_interrupted"))

        except Exception as e:
            error_msg = self.language_manager.get_text("dialog_messages.serious_error").format(str(e))
            self.log_message(error_msg)
            messagebox.showerror(self.language_manager.get_text("messages.error"), error_msg)
        
        finally:
            self.start_button.config(state=tk.NORMAL)
            self.stop_button.config(state=tk.DISABLED)
            self.is_processing = False
    
    def find_school_name_cell(self, sheet):
        """
        在A2、B2、C2中查找包含'学'字符的单元格
        如果多个单元格都包含'学'字符，则选择不包含'章'字符的单元格
        返回找到的单元格地址，如果都不包含则返回C2作为默认值
        """
        check_cells = ['A2', 'B2', 'C2']
        candidates = []  # 存储包含'学'字符的候选单元格
        
        # 第一轮筛选：查找包含'学'字符的单元格
        for cell_addr in check_cells:
            try:
                cell_value = sheet[cell_addr].value
                if cell_value and isinstance(cell_value, str) and '学' in cell_value:
                    candidates.append({
                        'address': cell_addr,
                        'value': cell_value,
                        'has_zhang': '章' in cell_value
                    })
                    self.log_message(f"发现候选单元格: {cell_addr} = '{cell_value}' (包含'章'字符: {'是' if '章' in cell_value else '否'})")
            except Exception as e:
                self.log_message(f"检查单元格 {cell_addr} 时出错: {str(e)}")
                continue
        
        if not candidates:
            # 如果都不包含'学'字符，返回C2作为默认值
            self.log_message("未找到包含'学'字符的单元格，使用默认值C2")
            return 'C2'
        elif len(candidates) == 1:
            # 只有一个候选，直接返回
            selected = candidates[0]
            self.log_message(f"唯一候选单元格: {selected['address']} = '{selected['value']}'")
            return selected['address']
        else:
            # 多个候选，优先选择不包含'章'字符的单元格
            no_zhang_candidates = [c for c in candidates if not c['has_zhang']]
            
            if no_zhang_candidates:
                # 选择第一个不包含'章'字符的单元格
                selected = no_zhang_candidates[0]
                self.log_message(f"选择不包含'章'字符的单元格: {selected['address']} = '{selected['value']}'")
                return selected['address']
            else:
                # 如果所有候选都包含'章'字符，选择第一个
                selected = candidates[0]
                self.log_message(f"所有候选都包含'章'字符，选择第一个: {selected['address']} = '{selected['value']}'")
                return selected['address']
    
    def format_cell_value(self, value, format_rule):
        """
        根据格式规则格式化单元格值
        """
        if value is None:
            return None
        
        try:
            # 如果是字符串类型，尝试转换为数字
            if isinstance(value, str):
                # 尝试转换为浮点数
                try:
                    value = float(value)
                except ValueError:
                    return value  # 无法转换则返回原值
            
            if not isinstance(value, (int, float)):
                return value
            
            format_type = format_rule.get("type")
            
            if format_type == "integer":
                return int(round(value))
            elif format_type == "decimal":
                places = format_rule.get("places", 2)
                return round(float(value), places)
            else:
                return value
                
        except Exception as e:
            self.log_message(f"格式化数值时出错: {str(e)}, 原值: {value}")
            return value
    def process_single_file(self, file_path, target_wb, current_rows):
        """处理单个Excel文件"""
        try:
            source_wb = load_workbook(file_path, read_only=True, data_only=True)
            copied_count = 0
            
            # 获取源工作簿中的工作表名称
            source_sheets = source_wb.sheetnames
            
            for sheet_config_name, config in self.mapping_config.items():
                # 查找匹配的工作表（支持部分匹配）
                matching_sheet = None
                for sheet_name in source_sheets:
                    if sheet_config_name in sheet_name or sheet_name in sheet_config_name:
                        matching_sheet = sheet_name
                        break
                
                if not matching_sheet:
                    continue
                
                try:
                    source_sheet = source_wb[matching_sheet]
                    target_sheet_name = config['target_sheet']
                    target_sheet = target_wb[target_sheet_name]
                    
                    # 获取当前目标行
                    current_row = current_rows[target_sheet_name]
                    
                    # 获取格式化规则
                    format_rules = config.get('format_rules', {})
                    
                    # 复制数据
                    source_cells = config['source_cells']
                    target_cells = config['target_cells']
                    
                    for src_cell, tgt_template in zip(source_cells, target_cells):
                        if tgt_template:  # 只处理有目标模板的单元格
                            try:
                                # 处理动态单元格选择
                                if src_cell == "DYNAMIC":
                                    actual_src_cell = self.find_school_name_cell(source_sheet)
                                    self.log_message(f"动态选择单元格: {actual_src_cell} (工作表: {matching_sheet})")
                                elif src_cell is None:
                                    continue  # 跳过None单元格
                                else:
                                    actual_src_cell = src_cell
                                
                                # 读取源单元格值
                                source_value = source_sheet[actual_src_cell].value
                                
                                # 应用格式化规则
                                if actual_src_cell in format_rules:
                                    source_value = self.format_cell_value(source_value, format_rules[actual_src_cell])
                                
                                # 格式化目标单元格地址
                                target_cell = tgt_template.format(current_row)
                                
                                # 写入目标单元格
                                target_sheet[target_cell] = source_value
                                copied_count += 1
                                
                                self.log_message(f"复制: {actual_src_cell}({source_value}) -> {target_cell}")
                                
                            except Exception as e:
                                self.log_message(f"复制单元格 {src_cell} -> {tgt_template.format(current_row) if tgt_template else 'N/A'} 失败: {str(e)}")
                    
                    # 更新当前行号
                    current_rows[target_sheet_name] += 1
                    
                except Exception as e:
                    self.log_message(f"处理工作表 {matching_sheet} 时出错: {str(e)}")
            
            source_wb.close()
            return {
                'success': True,
                'message': f'成功复制 {copied_count} 个单元格'
            }
            
        except Exception as e:
            return {
                'success': False,
                'message': f'文件处理失败: {str(e)}'
            }
    
    def log_message(self, message):
        """添加日志消息"""
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_entry = f"[{timestamp}] {message}\n"
        
        # 添加到日志显示区域
        self.log_text.insert(tk.END, log_entry)
        self.log_text.see(tk.END)
        
        # 记录到日志文件
        self.logger.info(message)
        
        # 更新界面
        self.root.update_idletasks()
    
    def clear_log(self):
        """清空日志显示"""
        self.log_text.delete(1.0, tk.END)
    
    def save_log(self):
        """保存日志到文件"""
        file_path = filedialog.asksaveasfilename(
            title=self.language_manager.get_text("dialog_titles.save_log_file"),
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")]
        )
        if file_path:
            try:
                with open(file_path, 'w', encoding='utf-8') as f:
                    f.write(self.log_text.get(1.0, tk.END))
                messagebox.showinfo(self.language_manager.get_text("messages.success"), self.language_manager.get_text("dialog_messages.log_saved_to").format(file_path))
            except Exception as e:
                messagebox.showerror(self.language_manager.get_text("messages.error"), self.language_manager.get_text("dialog_messages.save_log_failed").format(str(e)))

    # ==================== 批量处理核心引擎 ====================

    def batch_process_files(self, source_folder, dest_file, mappings):
        """
        批量处理Excel文件的核心引擎

        Args:
            source_folder: 源文件夹路径
            dest_file: 目标文件路径
            mappings: 映射关系字典

        Returns:
            dict: 处理结果统计
        """
        if not mappings:
            raise ValueError("没有可用的映射关系")

        # 获取源文件夹中的所有Excel文件
        excel_files = self.get_excel_files_from_folder(source_folder)
        if not excel_files:
            raise ValueError(f"源文件夹中没有找到Excel文件: {source_folder}")

        # 初始化处理结果
        results = {
            "total_files": len(excel_files),
            "processed_files": 0,
            "failed_files": 0,
            "total_mappings": 0,
            "successful_mappings": 0,
            "failed_mappings": 0,
            "errors": []
        }

        self.log_message(f"开始批量处理 {len(excel_files)} 个Excel文件")
        self.log_message(f"源文件夹: {source_folder}")
        self.log_message(f"目标文件: {dest_file}")
        self.log_message(f"映射关系数量: {len(mappings)}")

        # 打开目标文件
        try:
            dest_wb = openpyxl.load_workbook(dest_file)
        except FileNotFoundError:
            # 如果目标文件不存在，创建新文件
            dest_wb = openpyxl.Workbook()
            self.log_message(f"目标文件不存在，创建新文件: {dest_file}")
        except Exception as e:
            raise Exception(f"无法打开目标文件 {dest_file}: {str(e)}")

        # 获取目标文件中每个工作表的下一可用行
        next_rows = self.get_next_available_rows(dest_wb, mappings)

        # 按文件名排序处理
        excel_files.sort()

        # 处理每个源文件
        for file_index, source_file_path in enumerate(excel_files):
            # 检查是否需要停止处理
            if not self.batch_processing:
                self.log_message("批量处理已被用户停止")
                break

            self.batch_progress["current"] = file_index + 1
            self.batch_progress["total"] = len(excel_files)
            self.batch_progress["file"] = os.path.basename(source_file_path)

            # 在主线程中更新进度显示
            self.root.after(0, self.update_batch_progress)

            try:
                self.log_message(f"处理文件 {file_index + 1}/{len(excel_files)}: {os.path.basename(source_file_path)}")

                # 处理单个文件
                file_result = self.process_single_file(source_file_path, dest_wb, mappings, next_rows)

                # 更新统计
                results["processed_files"] += 1
                results["total_mappings"] += file_result["total_mappings"]
                results["successful_mappings"] += file_result["successful_mappings"]
                results["failed_mappings"] += file_result["failed_mappings"]

                if file_result["errors"]:
                    results["errors"].extend(file_result["errors"])

                # 更新下一可用行（为下一个文件准备）
                for sheet_name in next_rows:
                    next_rows[sheet_name] += 1

            except Exception as e:
                error_msg = f"处理文件失败 {os.path.basename(source_file_path)}: {str(e)}"
                self.log_message(error_msg)
                results["failed_files"] += 1
                results["errors"].append(error_msg)

        # 保存目标文件
        try:
            dest_wb.save(dest_file)
            self.log_message(f"目标文件已保存: {dest_file}")
        except Exception as e:
            error_msg = f"保存目标文件失败: {str(e)}"
            self.log_message(error_msg)
            results["errors"].append(error_msg)
        finally:
            dest_wb.close()

        # 输出处理结果
        self.log_message("=" * 50)
        self.log_message("批量处理完成")
        self.log_message(f"总文件数: {results['total_files']}")
        self.log_message(f"成功处理: {results['processed_files']}")
        self.log_message(f"处理失败: {results['failed_files']}")
        self.log_message(f"总映射数: {results['total_mappings']}")
        self.log_message(f"成功映射: {results['successful_mappings']}")
        self.log_message(f"失败映射: {results['failed_mappings']}")

        if results["errors"]:
            self.log_message(f"错误数量: {len(results['errors'])}")

        return results

    def get_excel_files_from_folder(self, folder_path):
        """获取文件夹中的所有Excel文件"""
        excel_files = []
        try:
            for file_name in os.listdir(folder_path):
                if file_name.lower().endswith(('.xlsx', '.xls')):
                    file_path = os.path.join(folder_path, file_name)
                    if os.path.isfile(file_path):
                        excel_files.append(file_path)
        except Exception as e:
            self.log_message(f"读取文件夹失败 {folder_path}: {str(e)}")

        return excel_files

    def get_next_available_rows(self, dest_wb, mappings):
        """获取目标文件中每个工作表的下一可用行"""
        next_rows = {}

        # 从映射关系中提取所有目标工作表
        target_sheets = set()
        for mapping in mappings.values():
            target_sheets.add(mapping['dest_sheet'])

        # 为每个目标工作表找到下一可用行
        for sheet_name in target_sheets:
            try:
                if sheet_name in dest_wb.sheetnames:
                    sheet = dest_wb[sheet_name]
                    # 找到最后一行有数据的行号
                    max_row = sheet.max_row
                    # 检查最后几行是否真的有数据
                    while max_row > 1:
                        has_data = False
                        for col in range(1, sheet.max_column + 1):
                            if sheet.cell(row=max_row, column=col).value is not None:
                                has_data = True
                                break
                        if has_data:
                            break
                        max_row -= 1

                    next_rows[sheet_name] = max_row + 1
                else:
                    # 如果工作表不存在，创建它
                    dest_wb.create_sheet(sheet_name)
                    next_rows[sheet_name] = 1
                    self.log_message(f"创建新工作表: {sheet_name}")

            except Exception as e:
                self.log_message(f"获取工作表 {sheet_name} 的下一可用行失败: {str(e)}")
                next_rows[sheet_name] = 1

        return next_rows

    def process_single_file(self, source_file_path, dest_wb, mappings, next_rows):
        """处理单个源文件"""
        result = {
            "total_mappings": len(mappings),
            "successful_mappings": 0,
            "failed_mappings": 0,
            "errors": []
        }

        try:
            # 打开源文件
            source_wb = openpyxl.load_workbook(source_file_path, data_only=True)

            # 处理每个映射关系
            for mapping_id, mapping in mappings.items():
                try:
                    # 读取源数据
                    source_sheet_name = mapping['source_sheet']
                    source_cell = mapping['source_cell']

                    if source_sheet_name not in source_wb.sheetnames:
                        raise Exception(f"源工作表不存在: {source_sheet_name}")

                    source_sheet = source_wb[source_sheet_name]
                    source_value = source_sheet[source_cell].value

                    # 计算目标位置（行递增逻辑）
                    dest_sheet_name = mapping['dest_sheet']
                    dest_cell = mapping['dest_cell']

                    # 解析目标单元格地址
                    dest_col, dest_row = self.parse_cell_address(dest_cell)

                    # 使用当前文件对应的行号（行递增逻辑）
                    actual_dest_row = next_rows[dest_sheet_name]
                    actual_dest_cell = f"{dest_col}{actual_dest_row}"

                    # 写入目标位置
                    dest_sheet = dest_wb[dest_sheet_name]
                    dest_sheet[actual_dest_cell] = source_value

                    self.log_message(f"  映射 {mapping_id}: {source_sheet_name}!{source_cell}({source_value}) -> {dest_sheet_name}!{actual_dest_cell}")
                    result["successful_mappings"] += 1

                except Exception as e:
                    error_msg = f"映射 {mapping_id} 失败: {str(e)}"
                    self.log_message(f"  {error_msg}")
                    result["failed_mappings"] += 1
                    result["errors"].append(error_msg)

            source_wb.close()

        except Exception as e:
            error_msg = f"打开源文件失败: {str(e)}"
            result["errors"].append(error_msg)
            result["failed_mappings"] = len(mappings)

        return result

    def parse_cell_address(self, cell_address):
        """解析单元格地址，返回列字母和行号"""
        import re
        match = re.match(r'^([A-Z]+)(\d+)$', cell_address.upper())
        if not match:
            raise ValueError(f"无效的单元格地址: {cell_address}")

        col_letter = match.group(1)
        row_number = int(match.group(2))

        return col_letter, row_number

    # ==================== 批量处理界面方法 ====================

    def browse_batch_source_folder(self):
        """浏览选择源文件夹"""
        folder_path = filedialog.askdirectory(title=self.language_manager.get_text("dialog_titles.select_source_folder"))
        if folder_path:
            self.batch_source_folder_var.set(folder_path)
            self.batch_source_folder = folder_path
            self.log_message(self.language_manager.get_text("dialog_messages.source_folder_selected").format(folder_path))

            # 自动检查文件夹中的Excel文件数量
            excel_files = self.get_excel_files_from_folder(folder_path)
            self.log_message(self.language_manager.get_text("dialog_messages.found_excel_files").format(len(excel_files)))

    def browse_batch_dest_file(self):
        """浏览选择目标文件"""
        file_path = filedialog.askopenfilename(
            title=self.language_manager.get_text("dialog_titles.select_target_file_batch"),
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if file_path:
            self.batch_dest_file_var.set(file_path)
            self.batch_dest_file = file_path
            self.log_message(self.language_manager.get_text("dialog_messages.target_file_selected").format(file_path))

    def refresh_batch_mapping_status(self):
        """刷新批量处理的映射状态"""
        if not hasattr(self, 'interactive_mappings') or not self.interactive_mappings:
            self.batch_mapping_status_var.set(self.language_manager.get_text("dialog_messages.mapping_status_not_loaded"))
            return

        mapping_count = len(self.interactive_mappings)
        # 检查映射关系的有效性
        valid_mappings = 0
        for mapping in self.interactive_mappings.values():
            if all(key in mapping for key in ['source_sheet', 'source_cell', 'dest_sheet', 'dest_cell']):
                valid_mappings += 1

        if valid_mappings == mapping_count:
            self.batch_mapping_status_var.set(self.language_manager.get_text("dialog_messages.mapping_status_loaded").format(mapping_count))
        else:
            self.batch_mapping_status_var.set(self.language_manager.get_text("dialog_messages.mapping_status_partial").format(mapping_count, valid_mappings))

    def preview_batch_processing(self):
        """预览批量处理"""
        if not self.validate_batch_config():
            return

        source_folder = self.batch_source_folder_var.get()
        excel_files = self.get_excel_files_from_folder(source_folder)

        preview_text = self.language_manager.get_text("dialog_messages.batch_preview_title") + "\n"
        preview_text += self.language_manager.get_text("dialog_messages.batch_preview_separator") + "\n"
        preview_text += self.language_manager.get_text("dialog_messages.batch_preview_source_folder").format(source_folder) + "\n"
        preview_text += self.language_manager.get_text("dialog_messages.batch_preview_target_file").format(self.batch_dest_file_var.get()) + "\n"
        preview_text += self.language_manager.get_text("dialog_messages.batch_preview_mapping_count").format(len(self.interactive_mappings)) + "\n"
        preview_text += self.language_manager.get_text("dialog_messages.batch_preview_file_count").format(len(excel_files)) + "\n\n"

        preview_text += self.language_manager.get_text("dialog_messages.batch_preview_file_list") + "\n"
        for i, file_path in enumerate(excel_files[:10], 1):  # 只显示前10个
            preview_text += f"{i}. {os.path.basename(file_path)}\n"

        if len(excel_files) > 10:
            preview_text += self.language_manager.get_text("dialog_messages.batch_preview_more_files").format(len(excel_files) - 10) + "\n"

        preview_text += "\n" + self.language_manager.get_text("dialog_messages.batch_preview_mapping_list") + "\n"
        for mapping_id, mapping in list(self.interactive_mappings.items())[:5]:  # 只显示前5个
            preview_text += f"{mapping_id}: {mapping['source_sheet']}!{mapping['source_cell']} -> {mapping['dest_sheet']}!{mapping['dest_cell']}\n"

        if len(self.interactive_mappings) > 5:
            preview_text += self.language_manager.get_text("dialog_messages.batch_preview_more_mappings").format(len(self.interactive_mappings) - 5) + "\n"

        # 显示预览窗口
        preview_window = tk.Toplevel(self.root)
        preview_window.title(self.language_manager.get_text("dialog_titles.batch_processing_preview"))
        preview_window.geometry("600x500")

        text_widget = tk.Text(preview_window, wrap=tk.WORD)
        text_widget.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        text_widget.insert(tk.END, preview_text)
        text_widget.config(state=tk.DISABLED)

        ttk.Button(preview_window, text=self.language_manager.get_text("dialog_labels.close"),
                  command=preview_window.destroy).pack(pady=10)

    def validate_batch_config(self):
        """验证批量处理配置"""
        if not self.batch_source_folder_var.get():
            messagebox.showerror(self.language_manager.get_text("messages.error"), self.language_manager.get_text("dialog_messages.error_select_source_folder"))
            return False

        if not self.batch_dest_file_var.get():
            messagebox.showerror(self.language_manager.get_text("messages.error"), self.language_manager.get_text("dialog_messages.error_select_target_file"))
            return False

        if not hasattr(self, 'interactive_mappings') or not self.interactive_mappings:
            messagebox.showerror(self.language_manager.get_text("messages.error"), self.language_manager.get_text("dialog_messages.error_no_mappings"))
            return False

        source_folder = self.batch_source_folder_var.get()
        if not os.path.exists(source_folder):
            messagebox.showerror(self.language_manager.get_text("messages.error"), self.language_manager.get_text("dialog_messages.error_source_folder_not_exist").format(source_folder))
            return False

        excel_files = self.get_excel_files_from_folder(source_folder)
        if not excel_files:
            messagebox.showerror(self.language_manager.get_text("messages.error"), self.language_manager.get_text("dialog_messages.error_no_excel_files_in_folder").format(source_folder))
            return False

        return True

    def start_batch_processing(self):
        """开始批量处理"""
        if not self.validate_batch_config():
            return

        if self.batch_processing:
            messagebox.showwarning(self.language_manager.get_text("messages.warning"), self.language_manager.get_text("dialog_messages.warning_batch_processing_running"))
            return

        # 确认开始处理
        source_folder = self.batch_source_folder_var.get()
        dest_file = self.batch_dest_file_var.get()
        excel_files = self.get_excel_files_from_folder(source_folder)

        confirm_msg = self.language_manager.get_text("dialog_messages.confirm_start_batch").format(
            source_folder, dest_file, len(excel_files), len(self.interactive_mappings)
        )

        if not messagebox.askyesno(self.language_manager.get_text("dialog_titles.confirm_batch_processing"), confirm_msg):
            return

        # 备份目标文件
        if self.batch_backup_var.get():
            try:
                import time
                import shutil
                backup_file = f"{dest_file}.backup_{int(time.time())}"
                shutil.copy2(dest_file, backup_file)
                self.log_message(self.language_manager.get_text("dialog_messages.backup_target_file").format(backup_file))
            except Exception as e:
                if not messagebox.askyesno(self.language_manager.get_text("dialog_titles.backup_failed"), self.language_manager.get_text("dialog_messages.backup_failed_continue").format(str(e))):
                    return

        # 开始处理
        self.batch_processing = True
        self.batch_progress["current"] = 0
        self.batch_progress["total"] = len(excel_files)
        self.batch_progress["file"] = ""

        # 重置进度显示
        self.batch_progress_bar['maximum'] = len(excel_files)
        self.batch_progress_bar['value'] = 0
        self.batch_current_file_var.set(self.language_manager.get_text("dialog_messages.preparing_start"))
        self.batch_stats_var.set(self.language_manager.get_text("dialog_messages.processing_status"))

        # 在后台线程中执行批量处理
        import threading
        processing_thread = threading.Thread(
            target=self.run_batch_processing,
            args=(source_folder, dest_file, self.interactive_mappings.copy())
        )
        processing_thread.daemon = True
        processing_thread.start()

        self.log_message(self.language_manager.get_text("dialog_messages.batch_processing_started"))

    def stop_batch_processing(self):
        """停止批量处理"""
        if not self.batch_processing:
            messagebox.showinfo(self.language_manager.get_text("messages.info"), self.language_manager.get_text("dialog_messages.no_batch_processing"))
            return

        if messagebox.askyesno(self.language_manager.get_text("messages.confirm"), self.language_manager.get_text("dialog_messages.confirm_stop_batch")):
            self.batch_processing = False
            self.log_message(self.language_manager.get_text("dialog_messages.user_stop_request"))

    def run_batch_processing(self, source_folder, dest_file, mappings):
        """在后台线程中运行批量处理"""
        try:
            # 调用批量处理核心引擎
            results = self.batch_process_files(source_folder, dest_file, mappings)

            # 在主线程中更新UI
            self.root.after(0, self.on_batch_processing_complete, results)

        except Exception as e:
            error_msg = self.language_manager.get_text("dialog_messages.batch_processing_failed_error").format(str(e))
            self.log_message(error_msg)
            self.root.after(0, self.on_batch_processing_error, error_msg)
        finally:
            self.batch_processing = False

    def on_batch_processing_complete(self, results):
        """批量处理完成的回调"""
        self.batch_processing = False

        # 更新进度显示
        self.batch_progress_bar['value'] = results['total_files']
        self.batch_current_file_var.set(self.language_manager.get_text("dialog_messages.processing_complete_status"))

        stats_text = self.language_manager.get_text("dialog_messages.complete_stats").format(
            results['processed_files'], results['total_files'],
            results['successful_mappings'], results['total_mappings']
        )
        self.batch_stats_var.set(stats_text)

        # 显示结果对话框
        result_msg = self.language_manager.get_text("dialog_messages.batch_complete_details").format(
            results['total_files'], results['processed_files'], results['failed_files'],
            results['total_mappings'], results['successful_mappings'], results['failed_mappings']
        )

        if results['errors']:
            result_msg += self.language_manager.get_text("dialog_messages.error_count_details").format(len(results['errors']))

        messagebox.showinfo(self.language_manager.get_text("dialog_titles.batch_processing_complete"), result_msg)

    def on_batch_processing_error(self, error_msg):
        """批量处理错误的回调"""
        self.batch_processing = False
        self.batch_current_file_var.set(self.language_manager.get_text("dialog_messages.processing_failed_status"))
        self.batch_stats_var.set(self.language_manager.get_text("dialog_messages.processing_failed_status"))
        messagebox.showerror(self.language_manager.get_text("dialog_titles.batch_processing_failed"), error_msg)

    def update_batch_progress(self):
        """更新批量处理进度显示"""
        if hasattr(self, 'batch_progress'):
            current = self.batch_progress["current"]
            total = self.batch_progress["total"]
            file_name = self.batch_progress["file"]

            # 更新进度条
            if hasattr(self, 'batch_progress_bar'):
                self.batch_progress_bar['value'] = current

            # 更新进度文本
            if total > 0:
                percentage = int((current / total) * 100)
                progress_text = f"{current}/{total} ({percentage}%)"
                if hasattr(self, 'batch_progress_var'):
                    self.batch_progress_var.set(progress_text)

            # 更新当前文件
            if hasattr(self, 'batch_current_file_var'):
                self.batch_current_file_var.set(file_name)

    def run(self):
        """运行应用程序"""
        self.log_message(self.language_manager.get_text("dialog_messages.excel_tool_started"))
        self.log_message(self.language_manager.get_text("dialog_messages.target_file_info").format(self.target_file_path))
        self.root.mainloop()

    # ==================== 文件访问和验证功能 ====================

    def is_file_in_use(self, file_path):
        """
        检测文件是否被其他程序占用

        Args:
            file_path: 文件路径

        Returns:
            bool: True 如果文件被占用，False 如果文件可用
        """
        if not os.path.exists(file_path):
            return False

        try:
            # 尝试以独占模式打开文件
            with open(file_path, 'r+b') as f:
                pass
            return False
        except (IOError, OSError):
            return True

    def check_file_accessibility(self, file_path, operation="read"):
        """
        检查文件的可访问性和权限

        Args:
            file_path: 文件路径
            operation: 操作类型 ("read", "write", "both")

        Returns:
            dict: 包含检查结果的字典
        """
        result = {
            "accessible": True,
            "exists": False,
            "readable": False,
            "writable": False,
            "in_use": False,
            "issues": []
        }

        try:
            # 检查文件是否存在
            if not os.path.exists(file_path):
                result["accessible"] = False
                result["issues"].append(f"文件不存在: {file_path}")
                return result

            result["exists"] = True

            # 检查读权限
            if os.access(file_path, os.R_OK):
                result["readable"] = True
            else:
                result["accessible"] = False
                result["issues"].append(f"文件不可读: {file_path}")

            # 检查写权限
            if os.access(file_path, os.W_OK):
                result["writable"] = True
            else:
                if operation in ["write", "both"]:
                    result["accessible"] = False
                    result["issues"].append(f"文件不可写: {file_path}")

            # 检查文件是否被占用
            if self.is_file_in_use(file_path):
                result["in_use"] = True
                if operation in ["write", "both"]:
                    result["accessible"] = False
                    result["issues"].append(f"文件正在被其他程序使用: {file_path}")

        except Exception as e:
            result["accessible"] = False
            result["issues"].append(f"检查文件时出错: {str(e)}")

        return result

    def validate_mapping_prerequisites(self, mappings):
        """
        验证映射操作的前提条件

        Args:
            mappings: 映射关系字典

        Returns:
            dict: 验证结果
        """
        validation_result = {
            "valid": True,
            "issues": [],
            "warnings": [],
            "file_checks": {}
        }

        if not mappings:
            validation_result["valid"] = False
            validation_result["issues"].append("没有可用的映射关系")
            return validation_result

        # 收集所有涉及的文件
        source_files = set()
        dest_files = set()

        for mapping in mappings.values():
            if 'source_file' in mapping:
                source_files.add(mapping['source_file'])
            if 'dest_file' in mapping:
                dest_files.add(mapping['dest_file'])

        # 检查源文件
        for source_file in source_files:
            check_result = self.check_file_accessibility(source_file, "read")
            validation_result["file_checks"][source_file] = check_result

            if not check_result["accessible"]:
                validation_result["valid"] = False
                validation_result["issues"].extend(check_result["issues"])

        # 检查目标文件
        for dest_file in dest_files:
            check_result = self.check_file_accessibility(dest_file, "write")
            validation_result["file_checks"][dest_file] = check_result

            if not check_result["accessible"]:
                validation_result["valid"] = False
                validation_result["issues"].extend(check_result["issues"])

        return validation_result

    def validate_data_quality(self, mappings, generate_report=True):
        """
        验证映射数据的质量

        Args:
            mappings: 映射关系字典
            generate_report: 是否生成详细报告

        Returns:
            dict: 验证结果和统计信息
        """
        validation_result = {
            "total_mappings": len(mappings),
            "valid_mappings": 0,
            "invalid_mappings": 0,
            "warnings": 0,
            "errors": 0,
            "issues": [],
            "statistics": {
                "empty_cells": 0,
                "invalid_data_types": 0,
                "format_inconsistencies": 0,
                "missing_values": 0
            },
            "detailed_issues": []
        }

        if generate_report:
            report_data = []

        for mapping_id, mapping in mappings.items():
            try:
                # 检查源文件和单元格
                source_file = mapping.get('source_file')
                source_sheet = mapping.get('source_sheet')
                source_cell = mapping.get('source_cell')

                if not all([source_file, source_sheet, source_cell]):
                    validation_result["invalid_mappings"] += 1
                    validation_result["errors"] += 1
                    issue = {
                        "mapping_id": mapping_id,
                        "severity": "错误",
                        "issue": "映射配置不完整",
                        "details": f"缺少必要的映射信息"
                    }
                    validation_result["issues"].append(issue)
                    if generate_report:
                        report_data.append(issue)
                    continue

                # 打开源文件检查数据
                try:
                    source_wb = load_workbook(source_file, data_only=True)
                    if source_sheet not in source_wb.sheetnames:
                        validation_result["invalid_mappings"] += 1
                        validation_result["errors"] += 1
                        issue = {
                            "mapping_id": mapping_id,
                            "file_path": source_file,
                            "sheet": source_sheet,
                            "cell": source_cell,
                            "severity": "错误",
                            "issue": "工作表不存在",
                            "details": f"源工作表 '{source_sheet}' 在文件中不存在"
                        }
                        validation_result["issues"].append(issue)
                        if generate_report:
                            report_data.append(issue)
                        continue

                    source_ws = source_wb[source_sheet]

                    try:
                        cell_value = source_ws[source_cell].value

                        # 检查空单元格
                        if cell_value is None or cell_value == "":
                            validation_result["statistics"]["empty_cells"] += 1
                            validation_result["warnings"] += 1
                            issue = {
                                "mapping_id": mapping_id,
                                "file_path": source_file,
                                "sheet": source_sheet,
                                "cell": source_cell,
                                "severity": "警告",
                                "issue": "空单元格",
                                "details": "源单元格为空或包含空字符串",
                                "current_value": str(cell_value)
                            }
                            validation_result["issues"].append(issue)
                            if generate_report:
                                report_data.append(issue)

                        # 检查数据类型一致性
                        elif isinstance(cell_value, str) and cell_value.strip() == "":
                            validation_result["statistics"]["format_inconsistencies"] += 1
                            validation_result["warnings"] += 1
                            issue = {
                                "mapping_id": mapping_id,
                                "file_path": source_file,
                                "sheet": source_sheet,
                                "cell": source_cell,
                                "severity": "警告",
                                "issue": "格式不一致",
                                "details": "单元格包含仅空白字符的字符串",
                                "current_value": repr(cell_value)
                            }
                            validation_result["issues"].append(issue)
                            if generate_report:
                                report_data.append(issue)

                        else:
                            validation_result["valid_mappings"] += 1

                    except Exception as e:
                        validation_result["invalid_mappings"] += 1
                        validation_result["errors"] += 1
                        issue = {
                            "mapping_id": mapping_id,
                            "file_path": source_file,
                            "sheet": source_sheet,
                            "cell": source_cell,
                            "severity": "错误",
                            "issue": "单元格访问失败",
                            "details": f"无法访问单元格: {str(e)}"
                        }
                        validation_result["issues"].append(issue)
                        if generate_report:
                            report_data.append(issue)

                    source_wb.close()

                except Exception as e:
                    validation_result["invalid_mappings"] += 1
                    validation_result["errors"] += 1
                    issue = {
                        "mapping_id": mapping_id,
                        "file_path": source_file,
                        "severity": "错误",
                        "issue": "文件访问失败",
                        "details": f"无法打开源文件: {str(e)}"
                    }
                    validation_result["issues"].append(issue)
                    if generate_report:
                        report_data.append(issue)

            except Exception as e:
                validation_result["invalid_mappings"] += 1
                validation_result["errors"] += 1
                issue = {
                    "mapping_id": mapping_id,
                    "severity": "错误",
                    "issue": "映射验证失败",
                    "details": f"验证映射时出错: {str(e)}"
                }
                validation_result["issues"].append(issue)
                if generate_report:
                    report_data.append(issue)

        # 生成报告文件
        if generate_report and report_data:
            try:
                report_file = self.generate_validation_report(report_data, validation_result["statistics"])
                validation_result["report_file"] = report_file
            except Exception as e:
                self.log_message(f"生成验证报告失败: {str(e)}")

        return validation_result

    def generate_validation_report(self, issues, statistics):
        """
        生成数据验证报告

        Args:
            issues: 问题列表
            statistics: 统计信息

        Returns:
            str: 报告文件路径
        """
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        report_file = f"data_validation_report_{timestamp}.xlsx"

        try:
            # 创建新的工作簿
            report_wb = openpyxl.Workbook()

            # 问题详情工作表
            issues_ws = report_wb.active
            issues_ws.title = "数据质量问题"

            # 设置标题行
            headers = ["映射ID", "文件路径", "工作表", "单元格", "严重级别", "问题类型", "详细描述", "当前值"]
            for col, header in enumerate(headers, 1):
                issues_ws.cell(row=1, column=col, value=header)

            # 填充问题数据
            for row, issue in enumerate(issues, 2):
                issues_ws.cell(row=row, column=1, value=issue.get("mapping_id", ""))
                issues_ws.cell(row=row, column=2, value=issue.get("file_path", ""))
                issues_ws.cell(row=row, column=3, value=issue.get("sheet", ""))
                issues_ws.cell(row=row, column=4, value=issue.get("cell", ""))
                issues_ws.cell(row=row, column=5, value=issue.get("severity", ""))
                issues_ws.cell(row=row, column=6, value=issue.get("issue", ""))
                issues_ws.cell(row=row, column=7, value=issue.get("details", ""))
                issues_ws.cell(row=row, column=8, value=issue.get("current_value", ""))

            # 统计汇总工作表
            summary_ws = report_wb.create_sheet("统计汇总")

            summary_data = [
                ["统计项目", "数量"],
                ["空单元格", statistics.get("empty_cells", 0)],
                ["无效数据类型", statistics.get("invalid_data_types", 0)],
                ["格式不一致", statistics.get("format_inconsistencies", 0)],
                ["缺失值", statistics.get("missing_values", 0)],
                ["", ""],
                ["报告生成时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
                ["总问题数", len(issues)]
            ]

            for row, (item, value) in enumerate(summary_data, 1):
                summary_ws.cell(row=row, column=1, value=item)
                summary_ws.cell(row=row, column=2, value=value)

            # 保存报告
            report_wb.save(report_file)
            report_wb.close()

            self.log_message(f"数据验证报告已生成: {report_file}")
            return report_file

        except Exception as e:
            self.log_message(f"生成验证报告失败: {str(e)}")
            return None

if __name__ == "__main__":
    try:
        app = ExcelDataCopyTool()
        app.run()
    except Exception as e:
        print(get_text("dialog_messages.program_start_failed").format(str(e)))
        traceback.print_exc()
        input(get_text("dialog_messages.press_any_key"))
