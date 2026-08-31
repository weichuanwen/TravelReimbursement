#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
差旅报销处理系统 v6
- 文件扫描、OCR识别、票据分类
- 先全部重命名，再逐一确认（用户可修改）
- 文件重命名、Excel报表、PDF合并
"""

# ========== Tcl/Tk 环境自动配置 ==========
# 解决 venv 和 PyInstaller 打包后找不到 Tcl/Tk 运行时的问题
def _setup_tcl_tk():
    """自动查找并设置 Tcl/Tk 环境变量"""
    import os as _os
    import sys as _sys
    
    # 获取 Python 安装根目录
    python_dir = _os.path.dirname(_sys.executable)
    if _os.path.basename(python_dir) == 'Scripts':  # venv 环境
        # 使用 sys.base_prefix 找到原始 Python 安装目录
        python_dir = getattr(_sys, 'base_prefix', python_dir)
    
    # 尝试多个可能的路径
    candidates = [
        _os.path.join(python_dir, 'tcl', 'tcl8.6'),
        _os.path.join(python_dir, 'Library', 'lib', 'tcl8'),
        _os.path.join(python_dir, 'lib', 'tcl8'),
    ]
    
    for tcl_path in candidates:
        tk_path = _os.path.join(_os.path.dirname(tcl_path), 'tk8.6')
        if _os.path.isdir(tcl_path) and _os.path.isdir(tk_path):
            if not _os.environ.get('TCL_LIBRARY'):
                _os.environ['TCL_LIBRARY'] = tcl_path
            if not _os.environ.get('TK_LIBRARY'):
                _os.environ['TK_LIBRARY'] = tk_path
            break

_setup_tcl_tk()
# ==========================================

import os
import sys
import json
import base64
import datetime
import re
import tempfile
import shutil
import hashlib
import io
import threading
from pathlib import Path
from PIL import Image, ImageTk
from typing import Optional, Dict, List, Tuple


def _strip_json_comments(text: str) -> str:
    """移除 JSON 文本中的 // 行注释和 /* */ 块注释，同时保留字符串字面量内容。
    目的：兼容用户手工编辑时加入的非标准 JSON 注释。
    """
    result = []
    i = 0
    n = len(text)
    in_str = False
    str_ch = ''
    while i < n:
        ch = text[i]
        if in_str:
            result.append(ch)
            if ch == '\\' and i + 1 < n:
                result.append(text[i + 1])
                i += 2
                continue
            if ch == str_ch:
                in_str = False
            i += 1
            continue
        if ch in ('"', "'"):
            in_str = True
            str_ch = ch
            result.append(ch)
            i += 1
            continue
        if ch == '/' and i + 1 < n:
            nxt = text[i + 1]
            if nxt == '/':
                i += 2
                while i < n and text[i] not in ('\r', '\n'):
                    i += 1
                continue
            if nxt == '*':
                i += 2
                while i + 1 < n and not (text[i] == '*' and text[i + 1] == '/'):
                    i += 1
                i += 2
                continue
        result.append(ch)
        i += 1
    return ''.join(result)


def json_load_commented(file_obj, encoding='utf-8'):
    """支持注释的 JSON 文件读取（兼容 // 和 /* */）。用法等同 json.load(fp)。"""
    raw = file_obj.read()
    if isinstance(raw, bytes):
        raw = raw.decode(encoding)
    cleaned = _strip_json_comments(raw)
    return json.loads(cleaned)

def askyesno_with_font(parent, title, message):
    """自定义确认对话框，支持字号控制（字号+2）"""
    dialog = tk.Toplevel(parent)
    dialog.title(title)
    dialog.transient(parent)
    dialog.grab_set()
    dialog.configure(bg='#f0f2f5')
    
    # 设置对话框大小（增加高度）
    dialog.geometry("400x250")
    
    # 居中显示
    dialog.update_idletasks()
    x = parent.winfo_x() + (parent.winfo_width() - dialog.winfo_width()) // 2
    y = parent.winfo_y() + (parent.winfo_height() - dialog.winfo_height()) // 2
    dialog.geometry(f"+{x}+{y}")
    
    # 消息标签（字号+2，从10改为12）
    message_label = tk.Label(dialog, text=message, font=('Microsoft YaHei UI', 12),
                            bg='#f0f2f5', fg='#333333', justify=tk.LEFT, wraplength=360)
    message_label.pack(pady=30, padx=20)
    
    # 按钮框架
    btn_frame = tk.Frame(dialog, bg='#f0f2f5')
    btn_frame.pack(pady=(0, 20))
    
    # 结果变量
    result = [False]
    
    def on_yes():
        result[0] = True
        dialog.destroy()
    
    def on_no():
        dialog.destroy()
    
    # 按钮样式
    btn_style = {'font': ('Microsoft YaHei UI', 10), 'width': 8, 'cursor': 'hand2'}
    
    yes_btn = tk.Button(btn_frame, text="是", command=on_yes, bg='#1677ff', fg='#ffffff',
                       bd=0, relief='flat', padx=20, pady=6, **btn_style)
    yes_btn.pack(side=tk.LEFT, padx=(0, 10))
    
    no_btn = tk.Button(btn_frame, text="否", command=on_no, bg='#d9d9d9', fg='#333333',
                      bd=0, relief='flat', padx=20, pady=6, **btn_style)
    no_btn.pack(side=tk.LEFT)
    
    # 等待对话框关闭
    parent.wait_window(dialog)
    return result[0]


# ===================== 记忆库管理窗口 =====================

class AddKeywordDialog:
    """添加关键词到记忆库的弹窗"""
    
    def __init__(self, parent, ocr_text: str = "", suggested_keyword: str = "", 
                 suggested_category: str = "零星采购", suggested_bill_type: str = ""):
        self.result = None
        self.parent = parent
        
        self.top = tk.Toplevel(parent)
        self.top.title("添加到记忆库")
        self.top.transient(parent)
        self.top.grab_set()
        self.top.configure(bg='#f0f2f5')
        self.top.geometry("450x380")
        
        # 居中显示
        self.top.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() - self.top.winfo_width()) // 2
        y = parent.winfo_y() + (parent.winfo_height() - self.top.winfo_height()) // 2
        self.top.geometry(f"+{x}+{y}")
        
        # 关键词输入
        kw_frame = tk.LabelFrame(self.top, text="关键词（可编辑）", 
                                 font=('Microsoft YaHei UI', 10), bg='#f0f2f5')
        kw_frame.pack(fill='x', padx=15, pady=(20, 10))
        
        self.keyword_entry = ttk.Entry(kw_frame, font=('Microsoft YaHei UI', 11))
        self.keyword_entry.pack(fill='x', padx=10, pady=8)
        self.keyword_entry.insert(0, suggested_keyword)
        
        # 分类选择
        cat_frame = tk.LabelFrame(self.top, text="分类目标", 
                                  font=('Microsoft YaHei UI', 10), bg='#f0f2f5')
        cat_frame.pack(fill='x', padx=15, pady=10)
        
        self.category_var = tk.StringVar(value=suggested_category)
        self.category_combo = ttk.Combobox(cat_frame, textvariable=self.category_var,
                                           values=COST_CATEGORIES, state='readonly',
                                           font=('Microsoft YaHei UI', 11))
        self.category_combo.pack(fill='x', padx=10, pady=8)
        
        # 票据类型选择
        bill_frame = tk.LabelFrame(self.top, text="票据类型", 
                                   font=('Microsoft YaHei UI', 10), bg='#f0f2f5')
        bill_frame.pack(fill='x', padx=15, pady=10)
        
        self.bill_type_var = tk.StringVar(value=suggested_bill_type)
        self.bill_type_combo = ttk.Combobox(bill_frame, textvariable=self.bill_type_var,
                                            values=self.get_bill_types(suggested_category), 
                                            state='readonly',
                                            font=('Microsoft YaHei UI', 11))
        self.bill_type_combo.pack(fill='x', padx=10, pady=8)
        
        # 绑定分类变化事件，更新票据类型列表
        self.category_var.trace('w', self.on_category_change)
        
        # 按钮（居中显示）
        btn_frame = tk.Frame(self.top, bg='#f0f2f5')
        btn_frame.pack(fill='x', padx=15, pady=(10, 15))
        
        # 按钮容器，用于居中
        btn_inner = tk.Frame(btn_frame, bg='#f0f2f5')
        btn_inner.pack(side=tk.TOP, anchor='center')
        
        btn_style = {'font': ('Microsoft YaHei UI', 10), 'width': 12, 'cursor': 'hand2'}
        
        cancel_btn = tk.Button(btn_inner, text="取消", command=self.cancel,
                              bg='#d9d9d9', fg='#333333', bd=0, relief='flat',
                              padx=15, pady=6, **btn_style)
        cancel_btn.pack(side=tk.LEFT, padx=(0, 10))
        
        add_btn = tk.Button(btn_inner, text="添加到记忆库", command=self.add,
                           bg='#1677ff', fg='#ffffff', bd=0, relief='flat',
                           padx=15, pady=6, **btn_style)
        add_btn.pack(side=tk.LEFT)
    
    def get_bill_types(self, category):
        """根据分类获取对应的票据类型列表"""
        bill_types = CATEGORY_TO_TICKET_TYPES.get(category, [])
        # 添加空选项（允许不指定票据类型）
        return [""] + bill_types
    
    def on_category_change(self, *args):
        """当分类变化时更新票据类型列表"""
        category = self.category_var.get()
        self.bill_type_var.set("")
        self.bill_type_combo['values'] = self.get_bill_types(category)
    
    def cancel(self):
        self.result = None
        self.top.destroy()
    
    def add(self):
        keyword = self.keyword_entry.get().strip()
        category = self.category_var.get()
        bill_type = self.bill_type_var.get()
        
        if not keyword:
            messagebox.showerror("错误", "请输入关键词", parent=self.top)
            return
        
        # 检查关键词+分类+票据类型组合是否已存在
        exists, existing_cat, existing_bill_type, _ = check_keyword_exists(keyword, category, bill_type)
        if exists:
            msg = f"关键词+分类+票据类型组合已存在\n\n"
            msg += f"关键词：{keyword}\n"
            msg += f"分类：{category}\n"
            msg += f"票据类型：{bill_type if bill_type else '(空)'}"
            messagebox.showinfo("提示", msg, parent=self.top)
            return
        
        # 添加到记忆库
        success = add_keyword_to_memory(keyword, category, bill_type)
        if success:
            self.result = {"keyword": keyword, "category": category, "bill_type": bill_type}
            self.top.destroy()
        else:
            messagebox.showerror("错误", "添加失败，请重试", parent=self.top)


class MemoryManagerWindow:
    """记忆库管理窗口"""
    
    def __init__(self, parent):
        self.parent = parent
        
        self.top = tk.Toplevel(parent)
        self.top.title("管理记忆库")
        self.top.configure(bg='#f0f2f5')
        self.top.geometry("650x600")
        
        # 居中显示
        self.top.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() - self.top.winfo_width()) // 2
        y = parent.winfo_y() + (parent.winfo_height() - self.top.winfo_height()) // 2
        self.top.geometry(f"+{x}+{y}")
        
        self.create_widgets()
        self.load_keywords()
    
    def create_widgets(self):
        # 路径显示
        path_frame = tk.Frame(self.top, bg='#f0f2f5')
        path_frame.pack(fill='x', padx=15, pady=(15, 10))
        
        path_label = tk.Label(path_frame, text="记忆库路径：", font=('Microsoft YaHei UI', 10),
                            bg='#f0f2f5', fg='#333333')
        path_label.pack(side=tk.LEFT)
        
        self.path_var = tk.StringVar(value=get_memory_db_path())
        path_entry = ttk.Entry(path_frame, textvariable=self.path_var, 
                               font=('Microsoft YaHei UI', 10), state='readonly', width=40)
        path_entry.pack(side=tk.LEFT, padx=(5, 10))
        
        change_btn = tk.Button(path_frame, text="修改路径", command=self.change_path,
                              bg='#1677ff', fg='#ffffff', bd=0, relief='flat',
                              font=('Microsoft YaHei UI', 9), padx=10, pady=4, cursor='hand2')
        change_btn.pack(side=tk.LEFT)
        
        # 关键词列表
        list_frame = tk.LabelFrame(self.top, text="关键词列表", 
                                   font=('Microsoft YaHei UI', 10), bg='#f0f2f5')
        list_frame.pack(fill='both', expand=True, padx=15, pady=10)
        
        # 搜索框区域（居中显示，包含一键训练按钮）
        search_frame = tk.Frame(list_frame, bg='#f0f2f5')
        search_frame.pack(fill='x', padx=5, pady=(10, 8))
        
        # 容器，用于居中搜索框和一键训练按钮
        search_inner = tk.Frame(search_frame, bg='#f0f2f5')
        search_inner.pack(side=tk.TOP, anchor='center')
        
        self.search_var = tk.StringVar()
        self.search_var.trace('w', self.on_search)
        
        search_label = tk.Label(search_inner, text="搜索：", font=('Microsoft YaHei UI', 9),
                               bg='#f0f2f5', fg='#333333')
        search_label.pack(side=tk.LEFT)
        
        search_entry = ttk.Entry(search_inner, textvariable=self.search_var,
                                 font=('Microsoft YaHei UI', 9), width=30)
        search_entry.pack(side=tk.LEFT, padx=(5, 3))
        
        clear_search_btn = tk.Button(search_inner, text="✕", command=self.clear_search,
                                     font=('Microsoft YaHei UI', 8), padx=4, pady=1,
                                     bg='#f5f5f5', fg='#666', bd=1, cursor='hand2')
        clear_search_btn.pack(side=tk.LEFT, padx=(0, 15))
        
        # 一键训练按钮（搜索框右侧）
        train_btn = tk.Button(search_inner, text="一键训练", command=self.one_click_train,
                             bg='#722ed1', fg='#ffffff', bd=0, relief='flat',
                             font=('Microsoft YaHei UI', 10), padx=15, pady=3, cursor='hand2')
        train_btn.pack(side=tk.LEFT)
        
        # Treeview 容器
        tree_frame = tk.Frame(list_frame, bg='#ffffff')
        tree_frame.pack(fill='both', expand=True, padx=5, pady=(0, 5))
        
        # Treeview
        columns = ('keyword', 'category', 'bill_type')
        self.tree = ttk.Treeview(tree_frame, columns=columns, show='headings', height=15)  # 减少高度
        self.tree.heading('keyword', text='关键词')
        self.tree.heading('category', text='分类')
        self.tree.heading('bill_type', text='票据类型')
        self.tree.column('keyword', width=220)
        self.tree.column('category', width=140)
        self.tree.column('bill_type', width=140)
        
        # 滚动条
        scrollbar = ttk.Scrollbar(tree_frame, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        # 布局：滚动条在右侧，Treeview填充剩余空间
        scrollbar.pack(side=tk.RIGHT, fill='y')
        self.tree.pack(side=tk.LEFT, fill='both', expand=True)
        
        # 操作按钮（每行）
        self.tree.bind('<Double-1>', self.edit_selected)
        
        # 底部按钮（居中显示）
        btn_frame = tk.Frame(self.top, bg='#f0f2f5')
        btn_frame.pack(fill='x', padx=15, pady=(10, 15))
        
        # 按钮容器，用于居中
        btn_inner = tk.Frame(btn_frame, bg='#f0f2f5')
        btn_inner.pack(side=tk.TOP, anchor='center')
        
        btn_style = {'font': ('Microsoft YaHei UI', 10), 'cursor': 'hand2'}
        
        export_btn = tk.Button(btn_inner, text="导出记忆库", command=self.export_db,
                              bg='#52c41a', fg='#ffffff', bd=0, relief='flat',
                              padx=12, pady=5, **btn_style)
        export_btn.pack(side=tk.LEFT, padx=(0, 5))
        
        import_btn = tk.Button(btn_inner, text="导入记忆库", command=self.import_db,
                              bg='#13c2c2', fg='#ffffff', bd=0, relief='flat',
                              padx=12, pady=5, **btn_style)
        import_btn.pack(side=tk.LEFT, padx=5)
        
        add_btn = tk.Button(btn_inner, text="+ 添加新关键词", command=self.add_new,
                           bg='#1677ff', fg='#ffffff', bd=0, relief='flat',
                           padx=12, pady=5, **btn_style)
        add_btn.pack(side=tk.LEFT, padx=5)
        
        edit_btn = tk.Button(btn_inner, text="编辑选中", command=self.edit_selected,
                            bg='#fa8c16', fg='#ffffff', bd=0, relief='flat',
                            padx=12, pady=5, **btn_style)
        edit_btn.pack(side=tk.LEFT, padx=5)
        
        delete_btn = tk.Button(btn_inner, text="删除选中", command=self.delete_selected,
                              bg='#ff4d4f', fg='#ffffff', bd=0, relief='flat',
                              padx=12, pady=5, **btn_style)
        delete_btn.pack(side=tk.LEFT, padx=5)
    
    def load_keywords(self, filter_text=""):
        """加载关键词到列表（支持过滤）
        同一关键词的多条记录分别显示
        """
        self.tree.delete(*self.tree.get_children())
        db = load_memory_db()
        keywords = db.get("keywords", {})
        
        for keyword, value in keywords.items():
            # 支持列表格式（新）和单条格式（旧）
            entries = value if isinstance(value, list) else [value]
            
            for entry in entries:
                if isinstance(entry, dict):
                    category = entry.get("category", "")
                    bill_type = entry.get("bill_type", "")
                else:
                    category = entry
                    bill_type = ""
                
                # 过滤逻辑
                if filter_text:
                    filter_text_lower = filter_text.lower()
                    if (filter_text_lower not in keyword.lower() and 
                        filter_text_lower not in category.lower() and 
                        filter_text_lower not in bill_type.lower()):
                        continue
                
                self.tree.insert('', 'end', values=(keyword, category, bill_type))
    
    def on_search(self, *args):
        """搜索关键词"""
        search_text = self.search_var.get()
        self.load_keywords(search_text)
    
    def clear_search(self):
        """清空搜索框"""
        self.search_var.set("")
    
    def change_path(self):
        """修改记忆库路径"""
        from tkinter import filedialog
        new_dir = filedialog.askdirectory(title="选择记忆库存储目录",
                                          initialdir=os.path.dirname(get_memory_db_path()))
        if new_dir:
            new_path = os.path.join(new_dir, MEMORY_DB_FILE)
            # 更新配置
            config = load_config()
            config["memory_db_path"] = new_path
            save_config(config)
            self.path_var.set(new_path)
            # 如果新路径不存在文件，创建默认记忆库
            if not os.path.exists(new_path):
                save_memory_db(DEFAULT_MEMORY_DB)
            self.load_keywords()
    
    def add_new(self):
        """添加新关键词"""
        dialog = AddKeywordDialog(self.top, ocr_text="", suggested_keyword="", suggested_category="零星采购")
        self.top.wait_window(dialog.top)
        if dialog.result:
            self.load_keywords()
    
    def edit_selected(self, event=None):
        """编辑选中的关键词"""
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择一个关键词", parent=self.top)
            return
        
        item = selected[0]
        values = self.tree.item(item, 'values')
        keyword = values[0]
        category = values[1] if len(values) > 1 else ""
        bill_type = values[2] if len(values) > 2 else ""
        
        # 弹出编辑对话框
        dialog = AddKeywordDialog(self.top, ocr_text="", suggested_keyword=keyword, 
                                  suggested_category=category, suggested_bill_type=bill_type)
        self.top.wait_window(dialog.top)
        
        if dialog.result:
            # 删除旧的记录，添加新的
            exists, _, _, index = check_keyword_exists(keyword, category, bill_type)
            if exists and index is not None:
                delete_keyword_from_memory(keyword, index)
            add_keyword_to_memory(dialog.result["keyword"], dialog.result["category"], 
                                  dialog.result.get("bill_type", ""))
            self.load_keywords()
    
    def delete_selected(self):
        """删除选中的关键词（支持多选）
        同一关键词的多条记录分别删除
        """
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择关键词", parent=self.top)
            return
        
        # 如果选择多个，确认批量删除
        if len(selected) > 1:
            if not askyesno_with_font(self.top, "确认批量删除", 
                                     f"确定要删除选中的 {len(selected)} 个关键词吗？"):
                return
        else:
            # 单个删除也需要确认
            item = selected[0]
            values = self.tree.item(item, 'values')
            keyword = values[0]
            category = values[1] if len(values) > 1 else ""
            bill_type = values[2] if len(values) > 2 else ""
            msg = f"确定要删除以下关键词吗？\n\n"
            msg += f"关键词：{keyword}\n"
            msg += f"分类：{category}\n"
            msg += f"票据类型：{bill_type if bill_type else '(空)'}"
            if not askyesno_with_font(self.top, "确认删除", msg):
                return
        
        deleted_count = 0
        for item in selected:
            values = self.tree.item(item, 'values')
            keyword = values[0]
            category = values[1] if len(values) > 1 else ""
            bill_type = values[2] if len(values) > 2 else ""
            
            # 查找该记录在列表中的索引
            exists, _, _, index = check_keyword_exists(keyword, category, bill_type)
            print(f"[DEBUG] 删除: keyword='{keyword}', category='{category}', bill_type='{bill_type}', exists={exists}, index={index}", flush=True)
            if exists and index is not None:
                result = delete_keyword_from_memory(keyword, index)
                print(f"[DEBUG] delete_keyword_from_memory 返回: {result}", flush=True)
                if result:
                    deleted_count += 1
        
        print(f"[DEBUG] 删除了 {deleted_count} 条记录", flush=True)
        # 删除后刷新列表
        self.load_keywords()
    
    def one_click_train(self):
        """一键训练模式：选择文件夹后递归扫描所有票据文件，页面左侧预览 PDF/图片，右侧进行标注训练。"""
        from tkinter import filedialog, messagebox

        folder = filedialog.askdirectory(title="选择要训练的票据文件夹")
        if not folder:
            return

        files = []
        for root, dirs, filenames in os.walk(folder):
            dirs[:] = [d for d in dirs if d != EXCLUDED_DIR]
            for f in filenames:
                ext = os.path.splitext(f)[1].lower()
                if ext in SUPPORTED_EXTENSIONS:
                    files.append(os.path.join(root, f))

        if not files:
            messagebox.showwarning(
                "没有找到文件",
                f"所选文件夹及其子文件夹中没有找到可训练的票据文件\n（支持 {', '.join(sorted(SUPPORTED_EXTENSIONS))}）",
                parent=self.top,
            )
            return

        # ========== 训练窗口 ==========
        train_window = tk.Toplevel(self.top)
        train_window.title(f"一键训练 - {os.path.basename(folder)} ({len(files)} 个文件)")
        train_window.configure(bg='#f0f2f5')
        train_window.geometry("1120x760")
        train_window.minsize(960, 680)
        # 窗口打开后默认最大化
        train_window.update_idletasks()
        try:
            train_window.state('zoomed')
        except Exception:
            try:
                train_window.attributes('-zoomed', True)
            except Exception:
                x = self.top.winfo_x() + (self.top.winfo_width() - train_window.winfo_width()) // 2
                y = self.top.winfo_y() + (self.top.winfo_height() - train_window.winfo_height()) // 2
                train_window.geometry(f"+{max(x, 20)}+{max(y, 20)}")

        # 顶部：进度条
        top_bar = tk.Frame(train_window, bg='#f0f2f5')
        top_bar.pack(side='top', fill='x', padx=12, pady=(10, 4))
        progress_label = tk.Label(
            top_bar,
            text=f"正在处理第 0/{len(files)} 个文件...",
            font=('Microsoft YaHei UI', 10), bg='#f0f2f5',
        )
        progress_label.pack(side='left')
        stats_label = tk.Label(
            top_bar, text="已添加：0 个关键词",
            font=('Microsoft YaHei UI', 10), bg='#f0f2f5', fg='#52c41a',
        )
        stats_label.pack(side='right')

        # 主体：左右分栏
        body = tk.PanedWindow(
            train_window, orient='horizontal', sashrelief='flat',
            bg='#f0f2f5', sashwidth=6, showhandle=False,
        )
        body.pack(side='top', fill='both', expand=True, padx=12, pady=6)

        # ========== 左侧：PDF/图片预览区 ==========
        preview_frame = tk.LabelFrame(body, text="文件预览（支持鼠标滚轮缩放）",
                                      font=('Microsoft YaHei UI', 10), bg='#f0f2f5')
        body.add(preview_frame, width=620)

        preview_toolbar = tk.Frame(preview_frame, bg='#f0f2f5')
        preview_toolbar.pack(side='top', fill='x', padx=6, pady=(6, 2))
        file_name_label = tk.Label(
            preview_toolbar, text="", font=('Microsoft YaHei UI', 10),
            bg='#f0f2f5', anchor='w',
        )
        file_name_label.pack(side='left', fill='x', expand=True)

        # Canvas + 滚动条
        canvas_wrap = tk.Frame(preview_frame, bg='#f0f2f5')
        canvas_wrap.pack(side='top', fill='both', expand=True, padx=6, pady=(2, 8))
        xscroll = tk.Scrollbar(canvas_wrap, orient='horizontal')
        yscroll = tk.Scrollbar(canvas_wrap, orient='vertical')
        preview_canvas = tk.Canvas(
            canvas_wrap, bg='#ffffff', highlightthickness=1, highlightbackground='#d9d9d9',
            xscrollcommand=xscroll.set, yscrollcommand=yscroll.set,
        )
        xscroll.config(command=preview_canvas.xview)
        yscroll.config(command=preview_canvas.yview)
        xscroll.pack(side='bottom', fill='x')
        yscroll.pack(side='right', fill='y')
        preview_canvas.pack(side='left', fill='both', expand=True)

        preview_img_ref = [None]     # 防止 GC
        preview_pil_ref = [None]     # 原始 PIL Image，用于快速缩放
        zoom_level = [1.0]           # 当前缩放倍率

        def _reset_zoom():
            zoom_level[0] = 1.0
            _render_preview()

        def on_wheel(event):
            if event.num == 4 or event.delta > 0:
                zoom_level[0] = min(5.0, zoom_level[0] + 0.1)
            elif event.num == 5 or event.delta < 0:
                zoom_level[0] = max(0.2, zoom_level[0] - 0.1)
            _render_preview()

        preview_canvas.bind('<MouseWheel>', on_wheel)
        preview_canvas.bind('<Button-4>', on_wheel)
        preview_canvas.bind('<Button-5>', on_wheel)

        def _load_pil(file_path):
            """把 PDF(首页) 或图片文件加载为 PIL Image。"""
            ext = os.path.splitext(file_path)[1].lower()
            if ext == '.pdf':
                try:
                    import fitz as _fitz
                    doc = _fitz.open(file_path)
                    try:
                        if doc.page_count <= 0:
                            return None
                        page = doc.load_page(0)
                        pix = page.get_pixmap(matrix=_fitz.Matrix(2, 2), alpha=False)
                        mode = "RGB" if pix.n < 4 else "RGBA"
                        img = Image.frombytes(mode, (pix.width, pix.height), pix.samples)
                        return img
                    finally:
                        doc.close()
                except Exception:
                    return None
            else:
                try:
                    return Image.open(file_path)
                except Exception:
                    return None

        def _render_preview():
            """根据当前 zoom_level 把 preview_pil_ref[0] 渲染到 canvas。"""
            preview_canvas.delete("all")
            pil_img = preview_pil_ref[0]
            if pil_img is None:
                preview_canvas.create_text(
                    10, 10, anchor="nw",
                    text="（此文件无法预览，请查看右侧识别内容）",
                    fill="#999999", font=('Microsoft YaHei UI', 10),
                )
                return
            w, h = pil_img.size
            new_size = (max(1, int(w * zoom_level[0])), max(1, int(h * zoom_level[0])))
            resized = pil_img.resize(new_size, Image.LANCZOS)
            tkimg = ImageTk.PhotoImage(resized)
            preview_img_ref[0] = tkimg
            preview_canvas.create_image(0, 0, anchor="nw", image=tkimg)
            preview_canvas.configure(scrollregion=(0, 0, new_size[0], new_size[1]))

        # ========== 右侧：标注控制面板 ==========
        ctrl_frame = tk.Frame(body, bg='#f0f2f5')
        body.add(ctrl_frame, width=460)

        # OCR 预览
        ocr_frame = tk.LabelFrame(ctrl_frame, text="识别内容预览", font=('Microsoft YaHei UI', 10), bg='#f0f2f5')
        ocr_frame.pack(fill='both', expand=True, padx=6, pady=(4, 6))
        ocr_text = tk.Text(ocr_frame, height=10, font=('Microsoft YaHei UI', 10), wrap='word')
        ocr_text.pack(fill='both', expand=True, padx=6, pady=6)
        ocr_text.config(state='disabled')

        # 分类选择
        cat_frame = tk.LabelFrame(ctrl_frame, text="选择分类", font=('Microsoft YaHei UI', 10), bg='#f0f2f5')
        cat_frame.pack(fill='x', padx=6, pady=6)
        selected_cat = tk.StringVar(value="零星采购")
        cat_combo = ttk.Combobox(
            cat_frame, textvariable=selected_cat, values=COST_CATEGORIES,
            width=20, font=('Microsoft YaHei UI', 10), state='readonly',
        )
        cat_combo.pack(padx=10, pady=6)

        # 票据类型选择
        bill_frame = tk.LabelFrame(ctrl_frame, text="选择票据类型", font=('Microsoft YaHei UI', 10), bg='#f0f2f5')
        bill_frame.pack(fill='x', padx=6, pady=6)
        selected_bill = tk.StringVar(value="")

        def get_bill_types_for_category(category):
            bill_types = CATEGORY_TO_TICKET_TYPES.get(category, [])
            return [""] + bill_types

        bill_combo = ttk.Combobox(
            bill_frame, textvariable=selected_bill,
            values=get_bill_types_for_category(selected_cat.get()),
            width=20, font=('Microsoft YaHei UI', 10), state='readonly',
        )
        bill_combo.pack(padx=10, pady=6)

        def on_cat_change(*args):
            selected_bill.set("")
            bill_combo['values'] = get_bill_types_for_category(selected_cat.get())

        selected_cat.trace('w', on_cat_change)

        # 关键词输入
        keyword_frame = tk.LabelFrame(ctrl_frame, text="提取关键词（可用、分隔多个，可修改）",
                                      font=('Microsoft YaHei UI', 10), bg='#f0f2f5')
        keyword_frame.pack(fill='x', padx=6, pady=6)
        keyword_var = tk.StringVar()
        keyword_entry = ttk.Entry(
            keyword_frame, textvariable=keyword_var,
            font=('Microsoft YaHei UI', 10),
        )
        keyword_entry.pack(fill='x', padx=10, pady=6)

        # 操作按钮：居中分布，3 个按钮尺寸完全一致
        btn_wrap = tk.Frame(ctrl_frame, bg='#f0f2f5')
        btn_wrap.pack(fill='x', padx=6, pady=(10, 8))
        btn_frame = tk.Frame(btn_wrap, bg='#f0f2f5')
        btn_frame.pack(anchor='center')
        # 使用 grid 三列等宽保证按钮大小一致
        for _c in range(3):
            btn_frame.grid_columnconfigure(_c, weight=1, uniform='actbtn')

        current_index = [0]
        added_count = [0]

        def _apply_smart_suggestion(category, bill_type):
            """根据当前分类/票据类型自动联动（训练场景下更顺手）。"""
            if not category or not bill_type:
                return
            if not bill_type:
                bill_combo['values'] = get_bill_types_for_category(category)
            if category in CATEGORY_TO_TICKET_TYPES:
                allowed = CATEGORY_TO_TICKET_TYPES[category]
                if bill_type and bill_type not in allowed:
                    selected_bill.set("")

        def process_file(index):
            if index >= len(files):
                try:
                    train_window.destroy()
                except Exception:
                    pass
                self.load_keywords()
                return

            current_index[0] = index
            file_path = files[index]
            progress_label.config(text=f"正在处理第 {index+1}/{len(files)} 个文件...")
            file_name_label.config(text=os.path.basename(file_path))
            zoom_level[0] = 1.0

            # 加载预览图
            pil = _load_pil(file_path)
            preview_pil_ref[0] = pil
            _render_preview()

            # OCR 内容
            try:
                text = extract_text_from_file(file_path) or ""
            except Exception as e:
                text = f"解析失败: {str(e)}"

            ocr_text.config(state='normal')
            ocr_text.delete('1.0', tk.END)
            show_text = (text[:2000] + "\n\n...（内容过长，已截断显示前 2000 字符）") if len(text) > 2000 else text
            ocr_text.insert('1.0', show_text)
            ocr_text.config(state='disabled')

            # 自动分类/票据类型建议 + 关键词提取
            kw_match = match_memory_keyword(text) if text else (None, None, None)
            matched_kw, matched_cat, matched_bt = kw_match
            suggest_bt = None
            suggest_cat = matched_cat
            if text:
                tt, _ = identify_ticket_type(text)
                if tt and tt in COST_CATEGORY_MAP:
                    suggest_bt = tt
                    if not suggest_cat:
                        suggest_cat = COST_CATEGORY_MAP[tt]
            if suggest_cat and suggest_cat in COST_CATEGORIES:
                selected_cat.set(suggest_cat)
                bill_combo['values'] = get_bill_types_for_category(suggest_cat)
                if suggest_bt and suggest_bt in get_bill_types_for_category(suggest_cat):
                    selected_bill.set(suggest_bt)
                elif matched_bt and matched_bt in get_bill_types_for_category(suggest_cat):
                    selected_bill.set(matched_bt)
                else:
                    selected_bill.set("")
            else:
                selected_cat.set("零星采购")
                bill_combo['values'] = get_bill_types_for_category("零星采购")
                selected_bill.set("")
            _apply_smart_suggestion(selected_cat.get(), selected_bill.get())

            suggested_raw = extract_keywords_from_text(text) if text else []
            if matched_kw and matched_kw not in suggested_raw:
                suggested_raw.insert(0, matched_kw)

            # ========== A5：过滤记忆库已有词 + 票据类型判断特征词 ==========
            _db_raw = load_memory_db()
            _existing_kw = set((_db_raw.get("keywords") or {}).keys())
            _judge_words = set()  # TICKET_TYPE_KEYWORDS 中的 key/value（票据判断用词，不可作为记忆候选重复写入）
            for _tk, _vals in (TICKET_TYPE_KEYWORDS or {}).items():
                if isinstance(_tk, str):
                    _judge_words.add(_tk)
                for _v in _vals or []:
                    if isinstance(_v, str):
                        _judge_words.add(_v)

            _judge_words_lower = {w.lower() for w in _judge_words if isinstance(w, str)}
            _existing_lower = {w.lower() for w in _existing_kw if isinstance(w, str)}

            def _kw_key(w: str) -> str:
                """关键词比较时忽略 ★ 前缀并统一小写。"""
                s = (w or "").lstrip("★").strip().lower()
                return s

            filtered = []
            _seen_keys = set()
            for cand in suggested_raw:
                k = _kw_key(cand)
                if not k or len(k) < 2:
                    continue
                if k in _seen_keys:
                    continue
                if k in _existing_lower:   # 记忆库里已经有这个词了，不重复建议
                    continue
                if k in _judge_words_lower:  # 是票据判断特征词，不建议当记忆词重复建账
                    continue
                _seen_keys.add(k)
                filtered.append(cand)

            # B2：候选从 6 个减为 4 个；输入框里保留 ★ 前缀方便用户一眼看到结构化提取的强候选
            final_display = []
            for s in filtered:
                final_display.append(s)
                if len(final_display) >= 4:
                    break
            keyword_var.set("、".join([s for s in final_display if s]))

        def save_and_next():
            category = selected_cat.get()
            bill_type = selected_bill.get()
            raw_kw = [k.strip() for k in keyword_var.get().replace("，", "、").split("、") if k.strip()]
            keywords = []
            seen = set()
            for k in raw_kw:
                clean = k.lstrip("★").strip()
                if not clean or len(clean) < 2:
                    continue
                k_lower = clean.lower()
                if k_lower in seen:
                    continue
                seen.add(k_lower)
                keywords.append(clean)
            if keywords:
                for kw in keywords:
                    add_keyword_to_memory(kw, category, bill_type)
                added_count[0] += len(keywords)
                stats_label.config(text=f"已添加：{added_count[0]} 个关键词")
            process_file(current_index[0] + 1)

        def skip_file():
            process_file(current_index[0] + 1)

        def finish_early():
            try:
                train_window.destroy()
            except Exception:
                pass
            self.load_keywords()

        def make_btn(parent, col, txt, cmd, color):
            tk.Button(
                parent, text=txt, command=cmd, bg=color, fg='#ffffff',
                bd=0, relief='flat', font=('Microsoft YaHei UI', 10),
                width=20, pady=7, cursor='hand2',
            ).grid(row=0, column=col, padx=8, pady=4, sticky='ew')

        make_btn(btn_frame, 0, "保存并下一个 (Enter)", save_and_next, '#52c41a')
        make_btn(btn_frame, 1, "跳过 (→)", skip_file, '#1677ff')
        make_btn(btn_frame, 2, "完成", finish_early, '#ff4d4f')

        # 快捷键
        def on_enter(event=None):
            save_and_next()
        def on_right(event=None):
            skip_file()
        def on_esc(event=None):
            finish_early()
        train_window.bind('<Return>', on_enter)
        train_window.bind('<KP_Enter>', on_enter)
        train_window.bind('<Right>', on_right)
        train_window.bind('<Escape>', on_esc)
        keyword_entry.bind('<Return>', on_enter)
        cat_combo.bind('<Return>', on_enter)
        bill_combo.bind('<Return>', on_enter)

        # 预览工具栏按钮（缩放控制）
        def _zoom_in():
            zoom_level[0] = min(5.0, zoom_level[0] + 0.1)
            _render_preview()

        def _zoom_out():
            zoom_level[0] = max(0.2, zoom_level[0] - 0.1)
            _render_preview()

        tk.Button(preview_toolbar, text="100%", width=6, bd=0, relief='flat',
                  bg='#e6e8eb', fg='#333', cursor='hand2',
                  font=('Microsoft YaHei UI', 9),
                  command=_reset_zoom).pack(side='right', padx=2)
        tk.Button(preview_toolbar, text="放大 +", width=6, bd=0, relief='flat',
                  bg='#e6e8eb', fg='#333', cursor='hand2',
                  font=('Microsoft YaHei UI', 9),
                  command=_zoom_in).pack(side='right', padx=2)
        tk.Button(preview_toolbar, text="缩小 -", width=6, bd=0, relief='flat',
                  bg='#e6e8eb', fg='#333', cursor='hand2',
                  font=('Microsoft YaHei UI', 9),
                  command=_zoom_out).pack(side='right', padx=2)

        # 开始处理第一个文件
        process_file(0)
    
    def export_db(self):
        """导出记忆库"""
        from tkinter import filedialog, messagebox
        export_path = filedialog.asksaveasfilename(
            title="导出记忆库",
            defaultextension=".json",
            filetypes=[("JSON文件", "*.json")],
            initialfile="custom_keywords_export.json"
        )
        if export_path:
            try:
                ok = export_memory_db(export_path)
            except Exception as e:
                messagebox.showerror("导出失败", f"导出记忆库时发生错误：\n{e}", parent=self.top)
                return
            if ok:
                messagebox.showinfo("导出成功", f"记忆库已成功导出到：\n{export_path}", parent=self.top)
            else:
                messagebox.showerror("导出失败", "导出记忆库失败，请检查目标路径是否可写。", parent=self.top)

    def import_db(self):
        """导入记忆库"""
        from tkinter import filedialog, messagebox
        import_path = filedialog.askopenfilename(
            title="导入记忆库",
            filetypes=[("JSON文件", "*.json")]
        )
        if not import_path:
            return
        # 先快速校验文件是否是合法 JSON（含注释兼容），不合法提前给出明确原因
        try:
            with open(import_path, 'r', encoding='utf-8') as f:
                preview_raw = f.read()
            # 用和程序相同的逻辑去注释再解析
            preview_clean = _strip_json_comments(preview_raw)
            preview_data = json.loads(preview_clean)
            if not isinstance(preview_data, dict) or "keywords" not in preview_data:
                messagebox.showerror(
                    "导入失败",
                    "选中的文件格式不正确：\nJSON 根对象必须包含 \"keywords\" 字段。",
                    parent=self.top,
                )
                return
        except json.JSONDecodeError as je:
            messagebox.showerror(
                "导入失败",
                f"文件不是合法的 JSON（含注释兼容解析失败）：\n第 {je.lineno} 行，第 {je.colno} 列：{je.msg}",
                parent=self.top,
            )
            return
        except Exception as e:
            messagebox.showerror("导入失败", f"读取导入文件时发生错误：\n{e}", parent=self.top)
            return

        # 选择合并模式
        merge_mode = self.ask_merge_mode()
        if not merge_mode:
            return
        try:
            success, added, overwritten = import_memory_db(import_path, merge_mode)
        except Exception as e:
            messagebox.showerror("导入失败", f"导入记忆库时发生错误：\n{e}", parent=self.top)
            return
        if success:
            self.load_keywords()
            mode_txt = {"skip": "跳过已有相同条目", "overwrite": "覆盖同关键词下全部条目",
                        "merge": "保留并合并不重复条目"}.get(merge_mode, merge_mode)
            messagebox.showinfo(
                "导入成功",
                f"记忆库导入成功！\n\n合并模式：{mode_txt}\n新增条目：{added} 条\n覆盖关键词：{overwritten} 个",
                parent=self.top,
            )
        else:
            messagebox.showerror("导入失败", "导入记忆库失败，请确认文件格式正确后重试。", parent=self.top)
    
    def ask_merge_mode(self) -> Optional[str]:
        """询问导入合并模式"""
        dialog = tk.Toplevel(self.top)
        dialog.title("导入模式")
        dialog.transient(self.top)
        dialog.grab_set()
        dialog.configure(bg='#f0f2f5')
        dialog.geometry("350x180")
        
        # 居中
        dialog.update_idletasks()
        x = self.top.winfo_x() + (self.top.winfo_width() - dialog.winfo_width()) // 2
        y = self.top.winfo_y() + (self.top.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{x}+{y}")
        
        result = [None]
        
        tk.Label(dialog, text="遇到重复关键词时如何处理？", 
                font=('Microsoft YaHei UI', 11), bg='#f0f2f5').pack(pady=(20, 15))
        
        btn_frame = tk.Frame(dialog, bg='#f0f2f5')
        btn_frame.pack(pady=10)
        
        btn_style = {'font': ('Microsoft YaHei UI', 10), 'width': 10, 'cursor': 'hand2'}
        
        def on_skip():
            result[0] = "skip"
            dialog.destroy()
        
        def on_overwrite():
            result[0] = "overwrite"
            dialog.destroy()
        
        def on_cancel():
            dialog.destroy()
        
        skip_btn = tk.Button(btn_frame, text="跳过已有", command=on_skip,
                            bg='#1677ff', fg='#ffffff', bd=0, relief='flat',
                            padx=10, pady=5, **btn_style)
        skip_btn.pack(side=tk.LEFT, padx=5)
        
        overwrite_btn = tk.Button(btn_frame, text="覆盖已有", command=on_overwrite,
                                 bg='#fa8c16', fg='#ffffff', bd=0, relief='flat',
                                 padx=10, pady=5, **btn_style)
        overwrite_btn.pack(side=tk.LEFT, padx=5)
        
        cancel_btn = tk.Button(btn_frame, text="取消", command=on_cancel,
                              bg='#d9d9d9', fg='#333333', bd=0, relief='flat',
                              padx=10, pady=5, **btn_style)
        cancel_btn.pack(side=tk.LEFT, padx=5)
        
        self.top.wait_window(dialog)
        return result[0]


def parse_chinese_number(text: str) -> Optional[float]:
    """解析中文大写金额，如 柒拾叁圆贰角壹分 → 73.21，壹佰柒拾捌圆整 → 178.00"""
    text = text.strip()
    if not text:
        return None

    CN_CHARS = '零一二三四五六七八九十百千万亿壹贰叁肆伍陆柒捌玖拾佰仟圆元角分整'
    # 策略1：优先找"大写"标记后的金额（发票专用）
    # 如"价税合计（大写）柒拾叁圆贰角壹分"
    markers = ['大写）', '大写)', '大写']
    for marker in markers:
        idx = text.find(marker)
        if idx >= 0:
            after = text[idx + len(marker):]
            match = re.search(r'([{}]+)'.format(CN_CHARS), after)
            if match and ('圆' in match.group(1) or '元' in match.group(1)):
                matched_text = match.group(1)
                return _parse_chinese_amount(matched_text)

    # 策略2：找所有含"圆/元"的中文数字串，取最长的（真正的金额串通常最长）
    all_matches = re.findall(r'([{}]+)'.format(CN_CHARS), text)
    amount_matches = [m for m in all_matches if '圆' in m or '元' in m]
    if amount_matches:
        # 多个匹配时取最长的
        matched_text = max(amount_matches, key=len)
        return _parse_chinese_amount(matched_text)

    # 策略3：找含"金额："或"人民币："前缀的
    prefix_patterns = [
        r'金额[：:]\s*([{}]+.]+)'.format(CN_CHARS),
        r'人民币[：:]\s*([{}]+.]+)'.format(CN_CHARS),
    ]
    for pattern in prefix_patterns:
        match = re.search(pattern, text)
        if match:
            matched_text = match.group(1)
            matched_text = re.sub(r'[^\u4e00-\u9fa5.]', '', matched_text)
            return _parse_chinese_amount(matched_text)

    return None


def _parse_chinese_amount(matched_text: str) -> Optional[float]:
    """解析已提取的中文大写金额字符串，返回数值"""
    if not matched_text:
        return None
    matched_text = re.sub(r'[^\u4e00-\u9fa5.]', '', matched_text)

    # 中文数字字符分类
    CN_DIGITS = {'零': 0, '一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9,
                 '壹': 1, '贰': 2, '叁': 3, '肆': 4, '伍': 5, '陆': 6, '柒': 7, '捌': 8, '玖': 9}
    CN_SMALL_UNIT = {'十': 10, '拾': 10, '百': 100, '佰': 100, '千': 1000, '仟': 1000}
    CN_BIG_UNIT = {'万': 10000, '亿': 100000000}

    try:
        result = 0       # 累计结果
        section = 0      # 当前段（万/亿分隔的局部值）
        pending = None   # 等待乘以单位的数字

        for char in matched_text:
            if char == '整':
                # 忽略"整"字，圆/元已经处理了整数部分
                continue
            elif char in ('元', '圆'):
                if pending is not None:
                    section += pending
                    pending = None
                result += section
                section = 0
            elif char == '角':
                if pending is not None:
                    result += pending * 0.1
                    pending = None
            elif char == '分':
                if pending is not None:
                    result += pending * 0.01
                    pending = None
            elif char in CN_DIGITS:
                pending = CN_DIGITS[char]
            elif char in CN_SMALL_UNIT:
                unit_val = CN_SMALL_UNIT[char]
                if pending is not None:
                    section += pending * unit_val
                else:
                    section += unit_val  # 无前置数字，默认为1，如"拾伍"=15
                pending = None
            elif char in CN_BIG_UNIT:
                unit_val = CN_BIG_UNIT[char]
                if pending is not None:
                    section += pending
                    pending = None
                result = (result + section) * unit_val
                section = 0

        # 处理末尾残留
        result += section + (pending if pending is not None else 0)
        return round(result, 2)
    except Exception:
        return None

try:
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox, scrolledtext
except ImportError:
    print("需要 tkinter 库，请确保 Python 环境支持 GUI")
    sys.exit(1)

try:
    import fitz
except ImportError:
    print("需要 pymupdf 库: pip install pymupdf")
    sys.exit(1)

try:
    from PIL import Image, ImageTk
except ImportError:
    print("需要 Pillow 库: pip install Pillow")
    sys.exit(1)

# 注册 HEIC/HEIF 解码器（iPhone 默认拍照格式）
try:
    from pillow_heif import register_heif_opener
    register_heif_opener()
except ImportError:
    pass  # pillow-heif 未安装时跳过，HEIC 文件将无法识别

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("需要 openpyxl 库: pip install openpyxl")
    sys.exit(1)



BAIDU_TOKEN_URL = "https://aip.baidubce.com/oauth/2.0/token"
BAIDU_OCR_URL = "https://aip.baidubce.com/rest/2.0/ocr/v1/accurate_basic"

# ========== 所有用户级可修改文件都统一存放到这个目录（方便迁移/备份/清理） ==========
DATA_DIR = "C:\\TravelReimbursement"           # 用户可修改数据根目录（记忆库、配置、帮助文档）
_OLD_CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".travel_reimbursement_config.json")
CONFIG_FILE = "config.json"                     # 配置文件名（百度Key / 补贴 / 强制OCR开关 / 记忆库自定义路径）
CONFIG_PATH = os.path.join(DATA_DIR, CONFIG_FILE)
HELP_FILE = "help.html"                         # 使用说明（每次点「使用说明」强制覆盖写盘）
OCR_GUIDE_FILE = "ocr_guide.html"               # OCR申请指南（每次点「申请方法」强制覆盖写盘）

# 记忆库配置（记忆库本身也在 DATA_DIR 下，可通过设置自定义路径）
MEMORY_DB_DIR = DATA_DIR                         # 默认记忆库存储目录
MEMORY_DB_FILE = "custom_keywords.json"         # 记忆库文件名
MEMORY_DB_PATH = os.path.join(MEMORY_DB_DIR, MEMORY_DB_FILE)


def ensure_data_dir() -> str:
    """确保 DATA_DIR 目录存在，返回目录路径。所有写盘操作前都应调用一次。"""
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
    except Exception:
        pass
    return DATA_DIR

# 默认记忆库内容（打包时内嵌，包含系统默认关键词）
# 格式：关键词 -> [{"category": "分类", "bill_type": "票据类型"}, ...]
# bill_type 为空表示由程序自动推断票据类型
DEFAULT_MEMORY_DB = {
    "keywords": {
        # ========== 交通费 ==========
        # 飞机票
        "航班号": [{"category": "交通费", "bill_type": "飞机票"}],
        "登机": [{"category": "交通费", "bill_type": "飞机票"}],
        "航空公司": [{"category": "交通费", "bill_type": "飞机票"}],
        "航空": [{"category": "交通费", "bill_type": "飞机票"}],
        "机票": [{"category": "交通费", "bill_type": "飞机票"}],
        "航空运输电子客票": [{"category": "交通费", "bill_type": "飞机票"}],
        "民航": [{"category": "交通费", "bill_type": "飞机票"}],
        "客票": [{"category": "交通费", "bill_type": "飞机票"}],
        "电子客票": [{"category": "交通费", "bill_type": "飞机票"}],
        "登机牌": [{"category": "交通费", "bill_type": "飞机票"}],
        "航司": [{"category": "交通费", "bill_type": "飞机票"}],
        "飞行": [{"category": "交通费", "bill_type": "飞机票"}],
        "乘机": [{"category": "交通费", "bill_type": "飞机票"}],
        "航段": [{"category": "交通费", "bill_type": "飞机票"}],
        "行程单": [{"category": "交通费", "bill_type": "飞机票"}],
        # 火车票
        "中国铁路": [{"category": "交通费", "bill_type": "火车票"}],
        "车次": [{"category": "交通费", "bill_type": "火车票"}],
        "次列车": [{"category": "交通费", "bill_type": "火车票"}],
        "二等座": [{"category": "交通费", "bill_type": "火车票"}],
        "一等座": [{"category": "交通费", "bill_type": "火车票"}],
        "硬座": [{"category": "交通费", "bill_type": "火车票"}],
        "软卧": [{"category": "交通费", "bill_type": "火车票"}],
        "硬卧": [{"category": "交通费", "bill_type": "火车票"}],
        "电子客票号": [{"category": "交通费", "bill_type": "火车票"}],
        "铁路电子客票": [{"category": "交通费", "bill_type": "火车票"}],
        "普速": [{"category": "交通费", "bill_type": "火车票"}],
        "快速": [{"category": "交通费", "bill_type": "火车票"}],
        "特快": [{"category": "交通费", "bill_type": "火车票"}],
        "直达": [{"category": "交通费", "bill_type": "火车票"}],
        "K字头": [{"category": "交通费", "bill_type": "火车票"}],
        "T字头": [{"category": "交通费", "bill_type": "火车票"}],
        "Z字头": [{"category": "交通费", "bill_type": "火车票"}],
        "软座": [{"category": "交通费", "bill_type": "火车票"}],
        "无座": [{"category": "交通费", "bill_type": "火车票"}],
        "站票": [{"category": "交通费", "bill_type": "火车票"}],
        "火车票": [{"category": "交通费", "bill_type": "火车票"}],
        "铁路": [{"category": "交通费", "bill_type": "火车票"}],
        # 高铁/动车 → 火车票
        "高铁": [{"category": "交通费", "bill_type": "火车票"}],
        "G次": [{"category": "交通费", "bill_type": "火车票"}],
        "动车": [{"category": "交通费", "bill_type": "火车票"}],
        "城际": [{"category": "交通费", "bill_type": "火车票"}],
        "C字头": [{"category": "交通费", "bill_type": "火车票"}],
        "D字头": [{"category": "交通费", "bill_type": "火车票"}],
        "复兴号": [{"category": "交通费", "bill_type": "火车票"}],
        "和谐号": [{"category": "交通费", "bill_type": "火车票"}],
        # 汽车票
        "汽车客运": [{"category": "交通费", "bill_type": "汽车票"}],
        "客运": [{"category": "交通费", "bill_type": "汽车票"}],
        "班次": [{"category": "交通费", "bill_type": "汽车票"}],
        "检票口": [{"category": "交通费", "bill_type": "汽车票"}],
        "大巴": [{"category": "交通费", "bill_type": "汽车票"}],
        "客车": [{"category": "交通费", "bill_type": "汽车票"}],
        "长途汽车": [{"category": "交通费", "bill_type": "汽车票"}],
        "班车": [{"category": "交通费", "bill_type": "汽车票"}],
        "旅游巴士": [{"category": "交通费", "bill_type": "汽车票"}],
        "客运站": [{"category": "交通费", "bill_type": "汽车票"}],
        "汽运": [{"category": "交通费", "bill_type": "汽车票"}],
        # 出租车票
        "出租": [{"category": "交通费", "bill_type": "出租车票"}],
        "打车": [{"category": "交通费", "bill_type": "出租车票"}],
        "的士": [{"category": "交通费", "bill_type": "出租车票"}],
        "TAXI": [{"category": "交通费", "bill_type": "出租车票"}],
        "taxi": [{"category": "交通费", "bill_type": "出租车票"}],
        "滴滴": [{"category": "交通费", "bill_type": "出租车票"}],
        "网约车": [{"category": "交通费", "bill_type": "出租车票"}],
        "专车": [{"category": "交通费", "bill_type": "出租车票"}],
        "快车": [{"category": "交通费", "bill_type": "出租车票"}],
        "优步": [{"category": "交通费", "bill_type": "出租车票"}],
        "首汽": [{"category": "交通费", "bill_type": "出租车票"}],
        "神州": [{"category": "交通费", "bill_type": "出租车票"}],
        # 公交地铁票
        "公交": [{"category": "交通费", "bill_type": "公交地铁票"}],
        "地铁": [{"category": "交通费", "bill_type": "公交地铁票"}],
        "轨道交通": [{"category": "交通费", "bill_type": "公交地铁票"}],
        "BRT": [{"category": "交通费", "bill_type": "公交地铁票"}],
        "巴士": [{"category": "交通费", "bill_type": "公交地铁票"}],
        "公共汽车": [{"category": "交通费", "bill_type": "公交地铁票"}],
        "轻轨": [{"category": "交通费", "bill_type": "公交地铁票"}],
        "公交卡": [{"category": "交通费", "bill_type": "公交地铁票"}],
        "乘车码": [{"category": "交通费", "bill_type": "公交地铁票"}],
        "交通卡": [{"category": "交通费", "bill_type": "公交地铁票"}],
        "一卡通": [{"category": "交通费", "bill_type": "公交地铁票"}],

        # ========== 住宿费 ==========
        # 住宿票
        "酒店": [{"category": "住宿费", "bill_type": "住宿票"}],
        "住宿": [{"category": "住宿费", "bill_type": "住宿票"}],
        "宾馆": [{"category": "住宿费", "bill_type": "住宿票"}],
        "旅馆": [{"category": "住宿费", "bill_type": "住宿票"}],
        "入住": [{"category": "住宿费", "bill_type": "住宿票"}],
        "退房": [{"category": "住宿费", "bill_type": "住宿票"}],
        "住宿费": [{"category": "住宿费", "bill_type": "住宿票"}],
        "民宿": [{"category": "住宿费", "bill_type": "住宿票"}],
        "客栈": [{"category": "住宿费", "bill_type": "住宿票"}],
        "公寓": [{"category": "住宿费", "bill_type": "住宿票"}],
        "度假村": [{"category": "住宿费", "bill_type": "住宿票"}],
        "快捷酒店": [{"category": "住宿费", "bill_type": "住宿票"}],
        "连锁酒店": [{"category": "住宿费", "bill_type": "住宿票"}],
        "招待所": [{"category": "住宿费", "bill_type": "住宿票"}],

        # ========== 经营费 ==========
        # 餐饮票
        "餐饮": [{"category": "经营费", "bill_type": "餐饮票"}],
        "餐厅": [{"category": "经营费", "bill_type": "餐饮票"}],
        "饭店": [{"category": "经营费", "bill_type": "餐饮票"}],
        "酒楼": [{"category": "经营费", "bill_type": "餐饮票"}],
        "小吃": [{"category": "经营费", "bill_type": "餐饮票"}],
        "餐费": [{"category": "经营费", "bill_type": "餐饮票"}],
        "快餐": [{"category": "经营费", "bill_type": "餐饮票"}],
        "简餐": [{"category": "经营费", "bill_type": "餐饮票"}],
        "外卖": [{"category": "经营费", "bill_type": "餐饮票"}],
        "用餐": [{"category": "经营费", "bill_type": "餐饮票"}],
        "就餐": [{"category": "经营费", "bill_type": "餐饮票"}],
        "午宴": [{"category": "经营费", "bill_type": "餐饮票"}],
        "晚宴": [{"category": "经营费", "bill_type": "餐饮票"}],
        "自助餐": [{"category": "经营费", "bill_type": "餐饮票"}],
        "食堂": [{"category": "经营费", "bill_type": "餐饮票"}],
        # 香烟
        "烟草": [{"category": "经营费", "bill_type": "香烟"}],
        "香烟": [{"category": "经营费", "bill_type": "香烟"}],
        "卷烟": [{"category": "经营费", "bill_type": "香烟"}],
        "烟酒": [{"category": "经营费", "bill_type": "香烟"}],
        "雪茄": [{"category": "经营费", "bill_type": "香烟"}],
        "烟叶": [{"category": "经营费", "bill_type": "香烟"}],
        # 酒水
        "酒业": [{"category": "经营费", "bill_type": "酒水"}],
        "白酒": [{"category": "经营费", "bill_type": "酒水"}],
        "红酒": [{"category": "经营费", "bill_type": "酒水"}],
        "啤酒": [{"category": "经营费", "bill_type": "酒水"}],
        "茅台": [{"category": "经营费", "bill_type": "酒水"}],
        "五粮液": [{"category": "经营费", "bill_type": "酒水"}],
        "洋酒": [{"category": "经营费", "bill_type": "酒水"}],
        "葡萄酒": [{"category": "经营费", "bill_type": "酒水"}],
        "白兰地": [{"category": "经营费", "bill_type": "酒水"}],
        "威士忌": [{"category": "经营费", "bill_type": "酒水"}],
        "黄酒": [{"category": "经营费", "bill_type": "酒水"}],
        "米酒": [{"category": "经营费", "bill_type": "酒水"}],
        "果酒": [{"category": "经营费", "bill_type": "酒水"}],
        "鸡尾酒": [{"category": "经营费", "bill_type": "酒水"}],
        "香槟": [{"category": "经营费", "bill_type": "酒水"}],
        # 茶叶
        "茶叶": [{"category": "经营费", "bill_type": "茶叶"}],
        "茶业": [{"category": "经营费", "bill_type": "茶叶"}],
        "茗茶": [{"category": "经营费", "bill_type": "茶叶"}],
        "绿茶": [{"category": "经营费", "bill_type": "茶叶"}],
        "红茶": [{"category": "经营费", "bill_type": "茶叶"}],
        "普洱": [{"category": "经营费", "bill_type": "茶叶"}],
        "乌龙茶": [{"category": "经营费", "bill_type": "茶叶"}],
        "白茶": [{"category": "经营费", "bill_type": "茶叶"}],
        "花茶": [{"category": "经营费", "bill_type": "茶叶"}],
        "茶饮": [{"category": "经营费", "bill_type": "茶叶"}],
        "茶品": [{"category": "经营费", "bill_type": "茶叶"}],
    }
}

SUPPORTED_EXTENSIONS = {'.pdf', '.png', '.jpg', '.jpeg', '.bmp', '.tiff', '.tif', '.webp', '.heic', '.heif'}
EXCLUDED_DIR = "报销整理结果"

TICKET_TYPE_KEYWORDS = {
    "飞机票": ["航班号", "登机", "航空公司", "航空", "机票", "航空运输电子客票", "民航", "客票", "电子客票", "登机牌", "航司", "飞行", "乘机", "航段", "行程单"],
    "火车票": ["中国铁路", "车次", "次列车", "二等座", "一等座", "硬座", "软卧", "硬卧", "电子客票号", "铁路电子客票", "普速", "快速", "特快", "直达", "K字头", "T字头", "Z字头", "软座", "无座", "站票", "火车票", "铁路", "高铁", "G次", "动车", "城际", "C字头", "D字头", "复兴号", "和谐号"],
    "汽车票": ["汽车客运", "客运", "班次", "检票口", "大巴", "客车", "长途汽车", "班车", "旅游巴士", "客运站", "汽运"],
    "出租车票": ["出租", "打车", "的士", "TAXI", "taxi", "滴滴", "网约车", "专车", "快车", "优步", "首汽", "神州"],
    "公交地铁票": ["公交", "地铁", "轨道交通", "BRT", "巴士", "公共汽车", "轻轨", "公交卡", "乘车码", "交通卡", "一卡通"],
    "住宿票": ["酒店", "住宿", "宾馆", "旅馆", "入住", "退房", "住宿费", "民宿", "客栈", "公寓", "度假村", "快捷酒店", "连锁酒店", "招待所"],
    "餐饮票": ["餐饮", "餐厅", "饭店", "酒楼", "小吃", "餐费", "快餐", "简餐", "外卖", "用餐", "就餐", "午宴", "晚宴", "自助餐", "食堂"],
    "香烟": ["烟草", "香烟", "卷烟", "烟酒", "雪茄", "烟叶"],
    "酒水": ["酒业", "白酒", "红酒", "啤酒", "茅台", "五粮液", "洋酒", "葡萄酒", "白兰地", "威士忌", "黄酒", "米酒", "果酒", "鸡尾酒", "香槟"],
    "茶叶": ["茶叶", "茶业", "茗茶", "绿茶", "红茶", "普洱", "乌龙茶", "白茶", "花茶", "茶饮", "茶品"],
}

COST_CATEGORY_MAP = {
    "飞机票": "交通费",
    "火车票": "交通费",
    "汽车票": "交通费",
    "出租车票": "交通费",
    "公交地铁票": "交通费",
    "住宿票": "住宿费",
    "餐饮票": "经营费",
    "香烟": "经营费",
    "酒水": "经营费",
    "茶叶": "经营费",
}

# 费用类别 → 可选票据类别映射
COST_TICKET_TYPES = {
    "交通费": ["火车票", "汽车票", "飞机票", "出租车票", "公交地铁票", "其他"],
    "住宿费": ["住宿票"],
    "经营费": ["餐饮票", "香烟", "酒水", "茶叶", "其他"],
    "办公费": [],       # 票据类别为空，灰色不可编辑
    "零星采购": [],     # 票据类别为空，灰色不可编辑
    "其他费": [],       # 票据类别为空，灰色不可编辑
}

COST_CATEGORIES = ["零星采购", "办公费", "交通费", "住宿费", "经营费", "其他费"]

# 票据类型排序顺序（用于Excel和PDF合并的排序）
TICKET_TYPE_ORDER = {
    "火车票": 0, "汽车票": 1, "飞机票": 2,
    "出租车票": 3, "公交地铁票": 4,
    "住宿票": 5, "餐饮票": 6, "香烟": 7, "酒水": 8,
    "茶叶": 9, "办公费": 10, "零星采购": 11, "其他费": 12, "其他": 13,
}

# 费用类别 → 票据类型映射（用于PDF合并分组）
CATEGORY_TO_TICKET_TYPES = {
    "交通费": ["火车票", "汽车票", "飞机票", "出租车票", "公交地铁票", "其他"],
    "住宿费": ["住宿票"],
    "经营费": ["餐饮票", "香烟", "酒水", "茶叶", "其他"],
    "办公费": [],
    "零星采购": [],
    "其他费": [],
}

# 独立Sheet的费用类别（明细+汇总各一个Sheet）
SEPARATE_SHEET_CATEGORIES = ["经营费", "办公费", "零星采购", "其他费"]

BAD_TOKENS = {"下载次数", "名称", "备注", "开票人", "购买方", "销售方", "统一社会信用代码"}


def load_config() -> Dict:
    """加载配置；新用户目录下不存在但旧用户目录下存在时，自动做一次无缝迁移"""
    # 1) 新路径优先：直接从 DATA_DIR/config.json 读
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
                return json_load_commented(f)
        except Exception:
            pass

    # 2) 新路径不存在 → 检查旧的 C:\Users\<name>\.travel_reimbursement_config.json
    if os.path.exists(_OLD_CONFIG_PATH):
        try:
            with open(_OLD_CONFIG_PATH, 'r', encoding='utf-8') as f:
                old_cfg = json_load_commented(f)
            # 迁移：把旧配置写到新位置（不删除旧的，留作备份）
            try:
                ensure_data_dir()
                with open(CONFIG_PATH, 'w', encoding='utf-8') as f:
                    json.dump(old_cfg, f, ensure_ascii=False, indent=2)
            except Exception:
                pass
            return old_cfg
        except Exception:
            pass

    # 3) 都不存在 → 返回默认值（首次启动）
    return {
        "api_key": "T6sO4nrQIzu32hRAR7HElq4w",
        "secret_key": "HdobteG7IRMZW0Sd9f89PLSl7X0B3qeA",
        "daily_subsidy": 60,
        "force_ocr": True,
        "vehicle_usage_mode": False
    }


def save_config(config: Dict):
    """保存配置到 DATA_DIR/config.json，写盘前确保目录存在"""
    ensure_data_dir()
    with open(CONFIG_PATH, 'w', encoding='utf-8') as f:
        json.dump(config, f, ensure_ascii=False, indent=2)


# ===================== 记忆库管理函数 =====================

def get_memory_db_path() -> str:
    """获取记忆库路径（从配置读取或使用默认）"""
    config = load_config()
    custom_path = config.get("memory_db_path", "")
    if custom_path and os.path.isdir(os.path.dirname(custom_path)):
        return custom_path
    return MEMORY_DB_PATH


def init_memory_db() -> Dict:
    """初始化记忆库：首次运行时创建目录和文件"""
    db_path = get_memory_db_path()
    db_dir = os.path.dirname(db_path)
    
    # 创建目录（如果不存在）
    if not os.path.exists(db_dir):
        try:
            os.makedirs(db_dir)
        except Exception as e:
            # 如果C盘创建失败，回退到用户目录
            fallback_dir = os.path.join(os.path.expanduser("~"), "TravelReimbursement")
            os.makedirs(fallback_dir, exist_ok=True)
            db_path = os.path.join(fallback_dir, MEMORY_DB_FILE)
            # 更新配置
            config = load_config()
            config["memory_db_path"] = db_path
            save_config(config)
    
    # 创建文件（如果不存在）
    if not os.path.exists(db_path):
        try:
            with open(db_path, 'w', encoding='utf-8') as f:
                json.dump(DEFAULT_MEMORY_DB, f, ensure_ascii=False, indent=2)
        except Exception as e:
            pass
    
    return load_memory_db()


def load_raw_memory_db() -> Dict:
    """加载原始用户自定义记忆库（不合并默认关键词，用于保存/导入/导出操作）"""
    db_path = get_memory_db_path()
    custom_db = {"keywords": {}}
    if os.path.exists(db_path):
        try:
            with open(db_path, 'r', encoding='utf-8') as f:
                loaded = json_load_commented(f)
                custom_db = {"keywords": loaded.get("keywords", {})}
        except:
            pass
    return custom_db


def load_memory_db() -> Dict:
    """加载记忆库，合并用户自定义和默认关键词的票据类型信息"""
    db_path = get_memory_db_path()
    
    # 从文件加载用户自定义记忆库
    custom_db = {}
    if os.path.exists(db_path):
        try:
            with open(db_path, 'r', encoding='utf-8') as f:
                custom_db = json_load_commented(f)
        except:
            pass
    
    # 合并默认记忆库和用户自定义记忆库
    result = DEFAULT_MEMORY_DB.copy()
    result["keywords"] = DEFAULT_MEMORY_DB["keywords"].copy()
    
    # 合并用户自定义关键词
    custom_keywords = custom_db.get("keywords", {})
    for keyword, entries in custom_keywords.items():
        # 将单个条目转换为列表
        if not isinstance(entries, list):
            entries = [entries]
        
        for entry in entries:
            # 处理旧格式（字符串）和新格式（字典）
            if isinstance(entry, str):
                category = entry
                bill_type = ""
            else:
                category = entry.get("category", "")
                bill_type = entry.get("bill_type", "")
            
            # 如果用户没有指定票据类型，但默认库中有，使用默认值
            if not bill_type and keyword in DEFAULT_MEMORY_DB["keywords"]:
                default_entries = DEFAULT_MEMORY_DB["keywords"][keyword]
                if isinstance(default_entries, list):
                    default_entries = default_entries[0]
                if isinstance(default_entries, dict) and "bill_type" in default_entries:
                    bill_type = default_entries["bill_type"]
            
            # 添加到结果中
            if keyword not in result["keywords"]:
                result["keywords"][keyword] = []
            
            existing_entries = result["keywords"][keyword]
            if not isinstance(existing_entries, list):
                existing_entries = [existing_entries]
            
            # 检查是否已存在相同的组合
            exists = False
            for e in existing_entries:
                e_category = e if isinstance(e, str) else e.get("category", "")
                e_bill_type = "" if isinstance(e, str) else e.get("bill_type", "")
                if e_category == category and e_bill_type == bill_type:
                    exists = True
                    break
            
            if not exists:
                if bill_type:
                    entry_dict = {"category": category, "bill_type": bill_type}
                else:
                    entry_dict = {"category": category, "bill_type": ""}
                
                if isinstance(result["keywords"][keyword], list):
                    result["keywords"][keyword].append(entry_dict)
                else:
                    result["keywords"][keyword] = [result["keywords"][keyword], entry_dict]
    
    return result


def save_memory_db(db: Dict) -> bool:
    """保存记忆库"""
    db_path = get_memory_db_path()
    try:
        # 确保目录存在
        os.makedirs(os.path.dirname(db_path), exist_ok=True)
        with open(db_path, 'w', encoding='utf-8') as f:
            json.dump(db, f, ensure_ascii=False, indent=2)
        return True
    except Exception as e:
        print(f"保存记忆库失败: {e}")
        return False


def add_keyword_to_memory(keyword: str, cost_category: str, bill_type: str = "") -> bool:
    """添加关键词到记忆库（检查关键词+分类+票据类型组合是否已存在）"""
    db = load_memory_db()
    keywords = db.get("keywords", {})
    
    # 检查关键词是否存在
    if keyword in keywords:
        # 关键词存在，检查分类+票据类型组合是否已存在
        entries = keywords[keyword] if isinstance(keywords[keyword], list) else [keywords[keyword]]
        for entry in entries:
            if entry.get("category") == cost_category and entry.get("bill_type") == bill_type:
                return False  # 关键词+分类+票据类型组合已存在，不添加
    
    # 添加新记录
    new_entry = {"category": cost_category, "bill_type": bill_type}
    if keyword in keywords:
        # 关键词已存在，添加到列表
        if isinstance(keywords[keyword], list):
            keywords[keyword].append(new_entry)
        else:
            keywords[keyword] = [keywords[keyword], new_entry]
    else:
        keywords[keyword] = [new_entry]
    
    db["keywords"] = keywords
    return save_memory_db(db)  # 返回保存结果


def update_keyword_in_memory(keyword: str, new_category: str, new_bill_type: str = "", index: int = 0) -> bool:
    """更新记忆库中的关键词分类和票据类型（指定索引）"""
    db = load_memory_db()
    keywords = db.get("keywords", {})
    
    if keyword not in keywords:
        return False  # 不存在
    
    entries = keywords[keyword] if isinstance(keywords[keyword], list) else [keywords[keyword]]
    if index < 0 or index >= len(entries):
        return False  # 索引无效
    
    entries[index] = {"category": new_category, "bill_type": new_bill_type}
    keywords[keyword] = entries if len(entries) > 1 else entries[0]
    db["keywords"] = keywords
    save_memory_db(db)
    return True


def delete_keyword_from_memory(keyword: str, index: int = -1) -> bool:
    """从记忆库删除关键词（指定索引，-1表示删除全部，0+表示删除指定索引的记录）
    兼容旧格式（字符串）和新格式（字典）
    """
    db = load_memory_db()
    keywords = db.get("keywords", {})
    
    if keyword not in keywords:
        return False  # 不存在
    
    if index == -1:
        # 删除全部
        del keywords[keyword]
    else:
        # 删除指定索引的记录
        entries = keywords[keyword] if isinstance(keywords[keyword], list) else [keywords[keyword]]
        if index < 0 or index >= len(entries):
            return False  # 索引无效
        
        entries.pop(index)
        if entries:
            # 如果只剩一条记录且是旧格式，保持旧格式
            if len(entries) == 1 and isinstance(entries[0], str):
                keywords[keyword] = entries[0]
            else:
                keywords[keyword] = entries if len(entries) > 1 else entries[0]
        else:
            del keywords[keyword]
    
    db["keywords"] = keywords
    return save_memory_db(db)  # 返回保存结果


def check_keyword_exists(keyword: str, category: str = None, bill_type: str = None) -> Tuple[bool, Optional[str], Optional[str], Optional[int]]:
    """检查关键词是否存在，返回 (是否存在, 对应分类, 对应票据类型, 对应索引)
    如果指定了category和bill_type，则检查该组合是否存在
    兼容旧格式（字符串）和新格式（字典）
    """
    db = load_memory_db()
    keywords = db.get("keywords", {})
    
    if keyword in keywords:
        entries = keywords[keyword] if isinstance(keywords[keyword], list) else [keywords[keyword]]
        # 如果指定了category和bill_type，检查该组合是否存在
        if category is not None and bill_type is not None:
            for i, entry in enumerate(entries):
                # 处理旧格式（字符串）和新格式（字典）
                if isinstance(entry, str):
                    # 旧格式：只有分类
                    entry_category = entry
                    entry_bill_type = ""
                else:
                    entry_category = entry.get("category", "")
                    entry_bill_type = entry.get("bill_type", "")
                
                if entry_category == category and entry_bill_type == bill_type:
                    return True, category, bill_type, i
            return False, None, None, None
        else:
            # 返回第一条记录
            entry = entries[0]
            if isinstance(entry, str):
                return True, entry, "", 0
            return True, entry.get("category", ""), entry.get("bill_type", ""), 0
    return False, None, None, None


def match_memory_keyword(text: str) -> Tuple[Optional[str], Optional[str], Optional[str]]:
    """从OCR文本中匹配记忆库关键词，返回 (匹配的关键词, 分类, 票据类型)
    优先匹配票据类型非空的记录
    """
    db = load_memory_db()
    keywords = db.get("keywords", {})
    
    # 先尝试匹配票据类型非空的记录
    for keyword, value in keywords.items():
        if keyword in text:
            entries = value if isinstance(value, list) else [value]
            for entry in entries:
                category = entry.get("category", "")
                bill_type = entry.get("bill_type", "")
                if bill_type:  # 优先返回票据类型非空的记录
                    return keyword, category, bill_type
    
    # 如果没有找到票据类型非空的记录，尝试匹配任意记录
    for keyword, value in keywords.items():
        if keyword in text:
            entries = value if isinstance(value, list) else [value]
            entry = entries[0]
            return keyword, entry.get("category", ""), entry.get("bill_type", "")
    
    return None, None, None


def export_memory_db(export_path: str) -> bool:
    """导出记忆库到指定路径（仅导出用户自定义关键词，不包含系统默认）"""
    db = load_raw_memory_db()
    try:
        with open(export_path, 'w', encoding='utf-8') as f:
            json.dump(db, f, ensure_ascii=False, indent=2)
        return True
    except:
        return False


def _normalize_entries(value) -> List[Dict]:
    """将关键词对应的值统一规范化为 [{"category": "...", "bill_type": "..."}, ...] 列表"""
    if not isinstance(value, list):
        value = [value]
    result = []
    for entry in value:
        if isinstance(entry, str):
            result.append({"category": entry, "bill_type": ""})
        elif isinstance(entry, dict):
            result.append({
                "category": entry.get("category", ""),
                "bill_type": entry.get("bill_type", "")
            })
    return result


def _entries_equal(a: Dict, b: Dict) -> bool:
    """比较两个条目是否相同（分类+票据类型组合）"""
    return a["category"] == b["category"] and a["bill_type"] == b["bill_type"]


def import_memory_db(import_path: str, merge_mode: str = "skip") -> Tuple[bool, int, int]:
    """导入记忆库
    merge_mode: "skip" 跳过已有相同条目, "overwrite" 覆盖同关键词下全部条目, "merge" 保留不重复的
    返回: (是否成功, 新增数量, 覆盖数量)
    """
    try:
        with open(import_path, 'r', encoding='utf-8') as f:
            import_db = json_load_commented(f)
    except:
        return False, 0, 0

    if not isinstance(import_db, dict) or "keywords" not in import_db:
        return False, 0, 0

    current_db = load_raw_memory_db()
    current_keywords = current_db.get("keywords", {})
    import_keywords = import_db.get("keywords", {})

    added = 0
    overwritten = 0

    for keyword, import_value in import_keywords.items():
        import_entries = _normalize_entries(import_value)
        if not import_entries:
            continue

        current_entries = _normalize_entries(current_keywords.get(keyword, []))

        if keyword in current_keywords and current_entries:
            if merge_mode == "overwrite":
                # 覆盖模式：用导入条目替换当前关键词下所有条目
                new_entries = import_entries
                overwritten += 1
            else:
                # skip / merge 模式：保留当前条目，追加不重复的导入条目
                new_entries = list(current_entries)
                for imp in import_entries:
                    dup = any(_entries_equal(imp, cur) for cur in new_entries)
                    if not dup:
                        new_entries.append(imp)
                        added += 1
        else:
            # 关键词不存在，全部作为新增
            new_entries = import_entries
            added += len(import_entries)

        if len(new_entries) == 1:
            current_keywords[keyword] = new_entries[0]
        else:
            current_keywords[keyword] = new_entries

    current_db["keywords"] = current_keywords
    ok = save_memory_db(current_db)
    return (ok, added, overwritten)


def get_baidu_access_token(api_key: str, secret_key: str, log_callback=None) -> Optional[str]:
    try:
        import requests as _requests
        import certifi
        resp = _requests.post(
            BAIDU_TOKEN_URL,
            data={
                "grant_type": "client_credentials",
                "client_id": api_key,
                "client_secret": secret_key,
            },
            timeout=15,
            verify=certifi.where(),
        )
        if resp.status_code == 200:
            result = resp.json()
            token = result.get("access_token")
            if token:
                return token
            error_info = result.get("error_description", result.get("error", str(result)))
            if log_callback:
                log_callback(f"[OCR] 获取token失败: {error_info}")
        else:
            if log_callback:
                log_callback(f"[OCR] Token请求HTTP {resp.status_code}: {resp.text[:200]}")
    except Exception as e:
        if log_callback:
            log_callback(f"[OCR] Token请求异常: {e}")
    return None


def baidu_ocr(image_bytes: bytes, api_key: str, secret_key: str, log_callback=None) -> str:
    try:
        import requests as _requests
        import certifi
        token = get_baidu_access_token(api_key, secret_key, log_callback=log_callback)
        if not token:
            return ""
        img_b64 = base64.b64encode(image_bytes).decode("utf-8")
        url = f"{BAIDU_OCR_URL}?access_token={token}"
        resp = _requests.post(
            url,
            data={
                "image": img_b64,
                "language_type": "CHN_ENG",
                "detect_direction": "true",
                "paragraph": "true",
            },
            timeout=30,
            verify=certifi.where(),
        )
        if resp.status_code == 200:
            result = resp.json()
            if "error_code" in result:
                if log_callback:
                    log_callback(f"[OCR] API返回错误: {result.get('error_msg', result)}")
                return ""
            if "words_result" in result and result["words_result"]:
                return "\n".join(item["words"] for item in result["words_result"])
            if log_callback:
                log_callback(f"[OCR] 无words_result: {json.dumps(result, ensure_ascii=False)[:300]}")
        else:
            if log_callback:
                log_callback(f"[OCR] HTTP {resp.status_code}: {resp.text[:200]}")
    except Exception as e:
        if log_callback:
            log_callback(f"[OCR] 请求异常: {e}")
    return ""


def extract_pdf_text(pdf_path: str) -> Tuple[str, int]:
    """读取 PDF 内嵌文本。返回 (文本内容, 字符数)"""
    try:
        doc = fitz.open(pdf_path)
        text = ""
        for page in doc:
            t = page.get_text()
            if t:
                text += t
                if not t.endswith("\n"):
                    text += "\n"
        doc.close()
        return text, len(text)
    except Exception:
        return "", 0


# =============== 图像预处理 / OCR 重试 / 后处理辅助函数 ===============

def _pil_to_png_bytes(img) -> Optional[bytes]:
    """PIL Image → PNG bytes（中文路径安全、内存内操作）"""
    if img is None:
        return None
    try:
        if img.mode not in ("RGB", "L"):
            img = img.convert("RGB")
        buf = io.BytesIO()
        img.save(buf, format="PNG", optimize=False)
        return buf.getvalue()
    except Exception:
        return None


def _preprocess_for_ocr(img_pil, mode: str = "auto"):
    """
    仅用 PIL + NumPy 做 OCR 前的图像增强（不依赖 OpenCV，避免中文路径/缺失库问题）。
    mode 可选：
      - "raw"：原图直接返回
      - "contrast_enhanced"（默认推荐）：灰度化 → 对比度 1.6x → 锐化 1.2x
      - "binary_adaptive"：对比度 + 自动 Otsu 类阈值二值化（适合浅色底 + 深色字的发票）
      - "denoised"：中度降噪（用 PIL 的 MinFilter 去除椒盐小噪点）+ 二值化
    """
    if img_pil is None:
        return None
    try:
        import numpy as _np
    except Exception:
        _np = None

    try:
        if mode == "raw":
            return img_pil.copy()

        # ====== 统一先转 RGB 再进各分支 ======
        base = img_pil.convert("RGB") if img_pil.mode != "RGB" else img_pil.copy()

        if mode == "contrast_enhanced":
            from PIL import ImageEnhance, ImageFilter
            gray = base.convert("L")
            gray = ImageEnhance.Contrast(gray).enhance(1.6)
            gray = ImageEnhance.Sharpness(gray).enhance(1.2)
            gray = ImageEnhance.Brightness(gray).enhance(1.05)
            return gray.convert("RGB")

        if mode == "denoised":
            from PIL import ImageEnhance, ImageFilter
            gray = base.convert("L")
            gray = gray.filter(ImageFilter.MedianFilter(size=3))
            gray = ImageEnhance.Contrast(gray).enhance(1.8)
            if _np is not None:
                arr = _np.asarray(gray).copy()
                # 简单 Otsu 类阈值（np 版）
                lo, hi = int(arr.min()), int(arr.max())
                if hi - lo > 30:
                    thr = lo + int(0.55 * (hi - lo))
                    arr = _np.where(arr > thr, 255, 0).astype(_np.uint8)
                    gray = Image.fromarray(arr, mode="L")
            return gray.convert("RGB")

        if mode == "binary_adaptive":
            from PIL import ImageEnhance, ImageFilter
            gray = base.convert("L")
            gray = ImageEnhance.Contrast(gray).enhance(1.9)
            gray = ImageEnhance.Sharpness(gray).enhance(1.2)
            if _np is not None:
                arr = _np.asarray(gray).copy()
                lo, hi = int(arr.min()), int(arr.max())
                if hi - lo > 20:
                    thr = lo + int(0.5 * (hi - lo))
                    arr = _np.where(arr > thr, 255, 0).astype(_np.uint8)
                    gray = Image.fromarray(arr, mode="L")
            return gray.convert("RGB")

        # 默认走增强分支
        from PIL import ImageEnhance
        g = base.convert("L")
        g = ImageEnhance.Contrast(g).enhance(1.5)
        return g.convert("RGB")
    except Exception:
        # 任何预处理异常都兜底返回原图副本
        try:
            return img_pil.copy()
        except Exception:
            return img_pil


# 发票/火车票/机票场景常见的字形纠错映射（OCR 容易混的字符）
# key 是"错的词/字"，value 是"正确的"，长的排在前面优先匹配
_OCR_CHAR_FIXES_LONG_FIRST = [
    # 发票常见整词错误
    ("发祟", "发票"), ("发祟票", "发票"), ("发祟专用发票", "增值税专用发票"),
    ("佥额", "金额"), ("含税金佥", "含税金额"), ("价税佥计", "价税合计"),
    ("价税含计", "价税合计"), ("不含税佥额", "不含税金额"), ("税率佥额", "税率金额"),
    ("含税佥额", "含税金额"),
    ("纳税人识另IJ号", "纳税人识别号"), ("纳税人识另号", "纳税人识别号"),
    ("纳税人识别号", "纳税人识别号"), ("统一社会信用代码", "统一社会信用代码"),
    ("开户仃", "开户行"), ("幵户行", "开户行"), ("开户彳亍", "开户行"),
    ("规恪型号", "规格型号"), ("规格型亏", "规格型号"),
    ("收熬人", "收款人"), ("复该人", "复核人"), ("复孩人", "复核人"),
    ("升票人", "开票人"), ("开票入", "开票人"), ("开累人", "开票人"),
    ("备汪", "备注"), ("备主", "备注"), ("备往", "备注"),
    ("销侍方", "销售方"), ("销皆方", "销售方"), ("销害方", "销售方"),
    ("购头方", "购买方"), ("购买方", "购买方"),
    ("应税劳务", "应税劳务"), ("应税劳夯", "应税劳务"),
    ("货切或应税劳务名称", "货物或应税劳务名称"),
    # 机票 / 火车票
    ("登机口号", "登机口"), ("登机匚", "登机口"),
    ("车欠", "次"), ("年次", "车次"),
    ("等座", "等座"),  # 无修正必要
    ("复兴亏", "复兴号"), ("和谐亏", "和谐号"),
    # 金额数字常见字符混淆（仅在非纯中文词中生效），放在全局 REPLACE 里
]

# 单字符混淆（仅在"数字+金额上下文"或"字母数字"串里用，这里先做保守替换）
_OCR_SINGLE_CHAR_SAFE = str.maketrans({
    # 常见同形字 → 更可能在发票里出现的正确字符（保守：只替换几乎 100% 错的）
    "〇": "0", "Ｏ": "O", "ｏ": "o", "Ｉ": "I", "ｌ": "l",
    "｜": "|", "，": ",", "。": ".", "：": ":", "（": "(", "）": ")",
    "【": "[", "】": "]", "％": "%", "￥": "¥", "＄": "$",
})


def _ocr_postprocess(text: str) -> str:
    """
    百度 OCR 常见错误后处理。只做"保守型、高可信"替换，避免把合法词改错。
    """
    if not text:
        return ""
    s = text
    # 全角→半角的一些常用
    s = s.translate(_OCR_SINGLE_CHAR_SAFE)
    # 长词优先替换（按 tuple 顺序，前面排的更长更先）
    for wrong, right in _OCR_CHAR_FIXES_LONG_FIRST:
        if wrong and wrong in s:
            s = s.replace(wrong, right)
    return s


def _pdf_render_pages(pdf_path: str, max_pages: int = 10,
                      scales=(2.0,)) -> List:
    """
    把 PDF 多页渲染为 PIL.Image 列表（每页一张图，每页按最大 scale 渲染一张）。
    - 最多渲染 max_pages 页（车票/发票通常 1-2 页，避免超大 PDF 把内存打爆）
    - scales 中取最大值作为 DPI 倍率（后续重试通过预处理改变，不再重复 render）
    """
    import fitz as _fitz_local
    pages = []
    try:
        doc = _fitz_local.open(pdf_path)
        try:
            total = min(max(int(doc.page_count), 0), max_pages)
            if total <= 0:
                return pages
            scale = max(float(s) for s in scales) if scales else 2.0
            scale = min(max(scale, 1.2), 4.5)
            mat = _fitz_local.Matrix(scale, scale)
            for i in range(total):
                try:
                    p = doc.load_page(i)
                    pix = p.get_pixmap(matrix=mat, alpha=False)
                    mode = "RGB" if pix.n < 4 else "RGBA"
                    img = Image.frombytes(mode, (pix.width, pix.height), pix.samples)
                    if img.mode != "RGB":
                        img = img.convert("RGB")
                    pages.append(img)
                except Exception:
                    continue
        finally:
            doc.close()
    except Exception:
        pass
    return pages


def _baidu_ocr_with_retry(
    img_pil_or_bytes,
    config: Dict = None,
    log_callback=None,
    mode_order=("raw", "contrast_enhanced", "binary_adaptive", "denoised"),
) -> str:
    """
    百度 OCR 重试封装：
    1) 优先按多种预处理模式重试（原图 → 增强对比 → 二值化 → 降噪）
    2) 识别到"字符数过少（< 10 个汉字）"或"全是乱码空白"时自动切下一个模式
    3) 取"累计最长的非空识别结果"作为最终结果返回
    4) 自动调用 _ocr_postprocess 做字形纠错
    """
    config = config or load_config() or {}
    api_key = (config or {}).get("api_key", "")
    secret_key = (config or {}).get("secret_key", "")

    # 1) 拿到 PIL Image
    pil = None
    if isinstance(img_pil_or_bytes, (bytes, bytearray)):
        try:
            pil = Image.open(io.BytesIO(bytes(img_pil_or_bytes)))
            if pil.mode != "RGB":
                pil = pil.convert("RGB")
        except Exception as e:
            if log_callback:
                log_callback(f"[OCR] bytes→PIL失败: {e}")
            return ""
    else:
        try:
            pil = img_pil_or_bytes
            if pil is not None and pil.mode != "RGB":
                pil = pil.convert("RGB")
        except Exception:
            pil = None
    if pil is None:
        return ""

    best_text = ""
    best_len = 0
    for mode in mode_order:
        try:
            processed = _preprocess_for_ocr(pil, mode=mode)
            bts = _pil_to_png_bytes(processed)
            if not bts:
                continue
            if log_callback:
                log_callback(f"[OCR] 尝试预处理模式={mode} ...")
            result_str = baidu_ocr(bts, api_key, secret_key, log_callback=log_callback) or ""
            if result_str:
                result_str = _ocr_postprocess(result_str)
            text_len = len(re.sub(r'\s+', '', result_str or ""))
            if log_callback:
                log_callback(f"[OCR] 模式={mode} 识别非空字符数≈{text_len}")
            if text_len > best_len:
                best_len = text_len
                best_text = result_str
            # 启发式：如果拿到 >= 30 个汉字，认为已经比较满意，可以提早结束（节省时间）
            if text_len >= 80:
                break
        except Exception as e:
            if log_callback:
                log_callback(f"[OCR] 模式={mode} 异常: {e}")
            continue
    return best_text or ""


def extract_text_from_file(file_path: str, config: Dict = None,
                           log_callback=None, force_ocr: bool = False) -> str:
    """
    从文件中提取文本（支持 PDF 和所有常见图片）。

    管线：
      PDF：先读内嵌文本 → 内嵌文本够多/force_ocr=False 就直接返回；否则把**所有页**渲染为高 DPI 图，
            每页调用 _baidu_ocr_with_retry（多预处理模式重试），把多页识别结果拼接返回。
      图片：直接 _baidu_ocr_with_retry。

    返回：拼接后的字符串（为空意味着完全提取失败）。
    """
    if not file_path or not os.path.isfile(file_path):
        return ""
    ext = os.path.splitext(file_path)[1].lower()
    effective_config = config if isinstance(config, dict) else (load_config() or {})

    def _noop(_s):
        return None
    log_cb = log_callback if callable(log_callback) else _noop

    if ext == '.pdf':
        # Step 1: 内嵌文本优先（不消耗百度 OCR 额度）
        embed_text, embed_len = extract_pdf_text(file_path)
        if not force_ocr and embed_text and embed_len >= 40:
            log_cb(f"[OCR] PDF内嵌文本命中，字符数≈{embed_len}，跳过OCR")
            return _ocr_postprocess(embed_text) if embed_text else embed_text

        # Step 2: 多页高 DPI 渲染 + 逐页 OCR + 多预处理模式重试
        try:
            log_cb(f"[OCR] 开始多页PDF识别：{os.path.basename(file_path)} (force_ocr={force_ocr})")
            pages_pil = _pdf_render_pages(file_path, max_pages=10, scales=(2.5,))
            if not pages_pil:
                # 渲染失败，回退到旧接口（单页 bytes）再试一次
                img_bytes = pdf_page_to_image(file_path)
                if img_bytes:
                    return _baidu_ocr_with_retry(img_bytes, effective_config, log_cb) or ""
                # 再兜底：如果有内嵌文本就返回
                return _ocr_postprocess(embed_text) if embed_text else ""

            result_parts = []
            for idx, p_pil in enumerate(pages_pil):
                log_cb(f"[OCR] 处理第 {idx+1}/{len(pages_pil)} 页...")
                txt = _baidu_ocr_with_retry(p_pil, effective_config, log_cb) or ""
                if txt:
                    result_parts.append(f"===== 第 {idx+1} 页 =====\n{txt}")
            merged = "\n".join([p for p in result_parts if p])
            # 兜底：如果多页 OCR 结果很少，但内嵌文本有货，就内嵌文本也拼进去
            if embed_text and (not merged or len(re.sub(r'\s+', '', merged)) < 20):
                if merged:
                    merged = merged + "\n===== 内嵌文本备份 =====\n" + embed_text
                else:
                    merged = embed_text
            return _ocr_postprocess(merged) if merged else merged
        except Exception as e:
            log_cb(f"[OCR] PDF OCR流程异常: {e}")
            return _ocr_postprocess(embed_text) if embed_text else ""

    # ====== 图片文件 ======
    try:
        pil = Image.open(file_path)
        if pil.mode not in ("RGB", "L"):
            pil = pil.convert("RGB")
        return _baidu_ocr_with_retry(pil, effective_config, log_cb) or ""
    except Exception as e:
        log_cb(f"[OCR] 图片提取失败: {e}")
        return ""


def extract_keywords_from_text(text: str) -> list:
    """从 OCR / PDF 文本中提取高质量的候选记忆关键词（用于一键训练等场景）。

    提取优先级（从高到低）：
    1) 结构化字段（销售方名称 / 货物或应税劳务名称 / 项目名称 / 商户名称 等）—— 最靠谱
    2) 中文为主的混合型品牌 / 商家词（允许 ° · - / 数字字母穿插）
    3) 全文连续中文片段（带停用词、长度、已知记忆词、票据判断词的综合过滤）

    返回 list[str]，每个元素是候选关键词（可能带前缀 ★，表示结构化字段提取的高置信词）
    """
    from collections import OrderedDict
    if not text or not isinstance(text, str):
        return []

    # ============================== 停用词表（约 340 个） ==============================
    # 公司组织形式 / 公司后缀 / 行业通用后缀
    STOP_ORG = {
        '有限公司', '股份有限公司', '有限责任公司', '股份公司', '集团有限公司',
        '集团', '股份', '有限', '责任', '公司', '企业', '实业', '控股',
        '科技', '技术', '信息', '网络', '软件', '服务', '管理', '发展',
        '投资', '贸易', '咨询', '商务', '文化', '传媒', '广告', '设计',
        '工程', '建设', '建筑', '装饰', '材料', '设备', '机械', '电子',
        '电器', '通信', '计算机', '数据', '智能', '自动化', '解决方案',
        '平台', '项目', '中心', '工作室', '厂', '店', '铺', '部', '行',
        '社', '所', '院', '校', '局', '会', '馆', '站', '场', '厅',
        '分公司', '子公司', '办事处', '代表处', '支行', '分行', '营业部',
        '连锁店', '加盟店', '分号', '经营部', '经销部', '批发部', '零售部',
    }
    # 发票 / 凭证通用结构词（每张票必现）
    STOP_INVOICE = {
        '发票', '票据', '凭证', '收据', '报销单', '报销', '单据', '账单', '清单',
        '电子发票', '增值税', '普通发票', '专用发票', '电子专用发票', '电子普通发票',
        '增值税普通发票', '增值税专用发票', '增值税电子普通发票', '增值税电子专用发票',
        '区块链', '区块链发票', '数电', '数电票', '全电', '全电票', '电子客票',
        '发票代码', '发票号码', '发票编号', '校验码', '机器编号', '开票日期',
        '纳税人识别号', '统一社会信用代码', '组织机构代码', '税务登记号',
        '购买方', '销售方', '购方', '销方', '购买方名称', '销售方名称',
        '购买方纳税人识别号', '销售方纳税人识别号',
        '地址', '电话', '地址电话', '开户行', '账号', '开户行及账号',
        '货物', '应税', '劳务', '服务', '名称',
        '货物或应税劳务', '货物或应税', '应税劳务',
        '货物或应税劳务名称', '货物或应税劳务服务名称',
        '货物或应税劳务、服务名称', '货物或应税劳务.服务名称',
        '项目名称', '商品名称', '商品编码', '税收分类编码', '规格型号',
        '服务名称', '劳务名称', '服务项目',
        '单位', '数量', '单价', '金额', '不含税金额', '税额', '税率', '征收率',
        '价税合计', '价税', '合计', '总计', '小计', '累计', '共计',
        '大写', '小写', '人民币', '元', '圆', '角', '分', '整',
        '壹', '贰', '叁', '肆', '伍', '陆', '柒', '捌', '玖', '拾', '佰', '仟', '万', '亿',
        '联次', '记账联', '发票联', '抵扣联', '存根联', '收据联',
        '开票人', '复核人', '收款人', '开票', '复核', '收款',
        '销售方章', '发票专用章', '财务专用章', '公章', '盖章', '签章', '盖',
        '备注', '备注栏', '是否', '代开', '打印', '打印日期',
        '代码', '号码', '编号', '序列号', '流水号', '单号',
        '凭证号', '记账凭证号', '附件', '附件张数', '原始凭证',
    }
    # 支付 / 结算 / 合同 / 商务通用词
    STOP_PAY = {
        '支付', '收款', '付款', '转账', '结算', '对账', '到账', '扣款',
        '合同', '协议', '订单', '采购', '销售', '产品', '货物', '商品',
        '服务', '业务', '交易', '手续费', '服务费', '管理费', '工本费',
        '押金', '保证金', '质保金', '定金', '订金', '尾款', '首付款',
        '租金', '物业费', '水电费', '水费', '电费', '燃气费', '暖气费',
        '通讯费', '邮费', '快递费', '运费', '物流费', '包装费', '装卸费',
        '保险费', '差旅费', '会议费', '培训费', '招待费', '福利费',
        '办公费', '租赁费', '广告宣传费', '咨询费', '审计费', '律师费',
        '不含税', '税前', '税后', '含税', '报销', '垫付', '代收', '代付',
        '月结', '现结', '预付', '应付', '应收', '分期', '全额', '差额',
    }
    # 交通 / 旅行 / 住宿结构字段词（不是商家名，不可当关键词）
    STOP_TRANSIT = {
        '日期', '时间', '出发', '到达', '出发站', '到达站', '出发地', '目的地',
        '始发', '终到', '途经', '中转站', '换乘', '车次', '航班号', '车厢', '座位号',
        '检票口', '候车室', '登机口', '航站楼', '行李', '托运', '安检',
        '等级', '座位等级', '铺位', '硬座', '硬卧', '软卧', '软座', '无座', '站票',
        '商务座', '特等座', '一等座', '二等座', '一等卧', '二等卧',
        '经济舱', '公务舱', '头等舱', '超级经济舱',
        '旅客', '乘客', '乘机人', '投保人', '被保险人',
        '成人', '儿童', '婴儿', '票号', '电子客票号', '订单号',
        '手续费', '机场建设费', '燃油附加费', '民航发展基金', '保险',
        '住宿', '入住', '离店', '间夜', '房型', '房号', '床型',
        '早餐', '宽带', 'WIFI', '押金', '房费', '杂费',
    }
    # 2 字极短的通用词（很容易误匹配）
    STOP_SHORT = {
        '我们', '你们', '他们', '个人', '单位', '以上', '以下', '合计',
        '内容', '名称', '电话', '地址', '传真', '邮编', '邮箱', '网址',
        '备注', '说明', '情况', '原因', '结果', '过程', '方式', '方法',
        '标准', '规定', '要求', '条件', '数量', '质量', '价格', '费用',
        '部分', '全部', '整体', '地方', '国家', '中国', '省市', '区县',
        '街道', '乡镇', '村镇', '地区', '区域', '小区', '大厦', '广场',
        '酒店', '饭店', '宾馆', '旅馆', '民宿', '公寓',
        '附件', '原件', '复印件', '扫描件', '拍照', '截图',
        '间夜', '夜',
    }

    STOP_WORDS = STOP_ORG | STOP_INVOICE | STOP_PAY | STOP_TRANSIT | STOP_SHORT

    # ============================== 辅助工具 ==============================
    def _clean(w: str) -> str:
        return (w or "").replace("\u3000", " ").strip()

    def _bad_candidate(w: str) -> bool:
        """判断一个候选词是否不合格（True 表示要剔除）。"""
        w = _clean(w)
        if len(w) < 2 or len(w) > 14:
            return True
        if w in STOP_WORDS:
            return True
        # 单字重复 2-3 次的无意义词（如"一一"）
        if len(set(w)) == 1 and len(w) <= 3:
            return True
        # 纯数字 / 纯标点
        if not re.search(r'[\u4e00-\u9fa5A-Za-z]', w):
            return True
        # 候选必须至少含 1 个汉字（拒绝纯数字、纯字母的短词）
        if not re.search(r'[\u4e00-\u9fa5]', w):
            return True
        # 前缀是数字+单位/数量，但核心内容在停用词表里（如"2间夜""3人房"等）
        m_num = re.match(r'^[\d]+(?:\.\d+)?(.*)$', w)
        if m_num:
            tail = m_num.group(1)
            if tail and (tail in STOP_WORDS or len(tail) < 2):
                return True
        # 内容是纯日期格式片段（如 年05月12日、20260512 等）
        if re.match(r'^[\d年月日\.—-]+$', w) and not re.search(r'[\u4e00-\u9fa5]{2,}', w):
            return True
        # 大写数字/金额词：壹贰叁肆伍陆柒捌玖拾佰仟万亿元角分整占比过高 → 是金额，不是品牌
        cap_digit_chars = set('壹贰叁肆伍陆柒捌玖拾佰仟万亿圆角分整')
        if len(w) >= 2:
            cap_ratio = sum(1 for ch in w if ch in cap_digit_chars) / len(w)
            if cap_ratio >= 0.5:
                return True
            # 末尾是"元整/角整/元角分"组合 → 直接判定是金额
            if re.search(r'(元整|角整|元角分|圆整)$', w):
                return True
        return False

    def _strip_org_suffixes(w: str) -> str:
        """循环剥掉公司组织后缀（最多剥 5 层，避免剥一层就停导致残留'有限公司天一广'）。"""
        prev = None
        curr = (w or "").strip()
        sorted_suffixes = sorted(STOP_ORG, key=len, reverse=True)
        for _ in range(5):
            if curr == prev:
                break
            prev = curr
            for suffix in sorted_suffixes:
                if curr.endswith(suffix) and len(curr) - len(suffix) >= 2:
                    curr = curr[:-len(suffix)].strip(' _-·/\\、,，.。:：')
                    break
            # 再兜底剥掉结尾挂单的"公司""有限"（即使不在 STOP_ORG 精确匹配里）
            for tail in ('公司', '有限', '股份'):
                if curr.endswith(tail) and len(curr) - len(tail) >= 2:
                    curr = curr[:-len(tail)].strip(' _-·/\\、,，.。:：')
        return curr.strip()

    def _deep_clean_org_name(piece: str) -> str:
        """针对"品牌+有限公司+地名+分公司"这类长公司名做深度清理：
        1) 先把中间出现的 STOP_ORG 词（如"有限公司""股份"）当作分隔符，保留前面的品牌段
        2) 再把后面"分公司/广场"等后缀按结尾剥离
        3) 最后如果尾部还有地名段（"天一广场"等），只在与品牌段合并后仍 <=14 字时保留
        """
        s = (piece or "").strip()
        if not s:
            return ""
        # 找出所有 STOP_ORG 子串在 s 中的出现位置，取最早的一个（通常"公司"组织形式在品牌后面）
        sorted_long = sorted(STOP_ORG, key=len, reverse=True)
        first_hit_pos = None
        first_hit_len = 0
        for kw in sorted_long:
            if len(kw) < 2:
                continue
            p = s.find(kw)
            if p >= 2:  # 至少留 2 字品牌段
                if first_hit_pos is None or p < first_hit_pos:
                    first_hit_pos = p
                    first_hit_len = len(kw)
        # 如果中间有组织词，取 [0:first_hit_pos] 作为品牌核心
        if first_hit_pos is not None:
            brand_core = s[:first_hit_pos].strip(' _-·/\\、,，.。:：')
            # 组织词后面还有内容？尝试提取尾部的非组织地名（如"天一广场"），拼接后整体清理后缀
            after_org = s[first_hit_pos + first_hit_len:].strip(' _-·/\\、,，.。:：')
            merged = brand_core
            tail_place = None
            if after_org:
                # 对 after_org 再剥一层组织词，剩下的可能是地名/分店标识
                cleaned_after = _strip_org_suffixes(after_org)
                if cleaned_after and 2 <= len(cleaned_after) <= 8:
                    tail_place = cleaned_after
            if tail_place and len(brand_core) + len(tail_place) <= 12:
                merged = f"{brand_core}{tail_place}"
            return _strip_org_suffixes(merged)
        # 没有中间组织词：走普通结尾剥离
        return _strip_org_suffixes(s)

    def _dedup_preserve_order(seq):
        return list(OrderedDict.fromkeys(seq))

    # ============================== 阶段 1：从结构化字段提取 ==============================
    structured_candidates = []  # list[tuple(关键词, 是否结构化高置信)]

    # 常见结构化标签 => 抓"冒号/空白后直到换行或空白分隔的下一个字段标签或结尾"为止
    STRUCTURED_LABELS = [
        # 销售方 / 商家（最优先）
        ('销售方名称', 'seller_top'),
        ('销方名称', 'seller_top'),
        ('销售方', 'seller'),
        ('销方', 'seller'),
        ('商户名称', 'seller_top'),
        ('商户', 'seller'),
        ('商家名称', 'seller_top'),
        ('收款方', 'seller'),
        ('收款人全称', 'seller_top'),
        ('开票单位', 'seller'),
        # 商品 / 服务 / 项目（次优先）
        ('货物或应税劳务、服务名称', 'goods_top'),
        ('货物或应税劳务名称', 'goods_top'),
        ('项目名称', 'goods_top'),
        ('商品名称', 'goods_top'),
        ('品名', 'goods_top'),
        ('货物名称', 'goods_top'),
        ('服务名称', 'goods_top'),
        ('劳务名称', 'goods_top'),
        ('项目', 'goods'),
        ('商品', 'goods'),
        # 备注（很多人把实际消费内容写在备注，适度尝试）
        ('备注', 'note'),
    ]

    # 结构化标签按"标签长度从长→短"预排序，并分组记录同类别是否已成功处理过
    # 这样避免"销售方名称"和"销售方"都匹配到同一字段的相邻行，后者因内容截断产生坏候选
    _SORTED_LABELS = sorted(STRUCTURED_LABELS, key=lambda t: (-len(t[0]), t[0]))
    def _try_next_lines_for_content(label_text: str, original_piece, raw_lines_list):
        """当结构化label（如'货物或应税劳务、服务名称'）匹配到的是表头结构字段（无效），
        尝试向后扫描最多3行，找到真正的商品/服务内容行，提取非结构字段的有效片段。
        返回找到的有效piece，或 None 表示没找到。"""
        if original_piece and _is_invalid_struct_header_piece(original_piece):
            # 找到 label_text 在哪一行，从下一行开始扫
            start_idx = -1
            for i, ln in enumerate(raw_lines_list):
                if label_text in ln:
                    start_idx = i
                    break
            if start_idx >= 0:
                # 扫后面最多 3 行，提取第一个包含非停用词的 2-14 字有效内容
                for j in range(start_idx + 1, min(start_idx + 4, len(raw_lines_list))):
                    nxt = raw_lines_list[j]
                    # 常见发票商品行有 *xxx*yyy 结构（如 *住宿服务*住宿费），优先提取 *...* 后面的内容
                    star_m = re.search(r'\*[^*]{1,30}\*\s*([^|｜\s]{1,80})', nxt)
                    if star_m:
                        cand = star_m.group(1).strip()
                        if not _is_invalid_struct_header_piece(cand):
                            return cand
                    # 没 * 就从整行提取第一个有效品牌词片段
                    for part in re.findall(r'[\u4e00-\u9fa5A-Za-z0-9°·\-/]{2,14}', nxt):
                        if not _bad_candidate(part):
                            return nxt  # 返回整行，外面的切割/过滤逻辑会处理
        return None

    def _is_invalid_struct_header_piece(piece_str: str) -> bool:
        """判断 piece 是否像表头/无效内容（只含结构字段词，没有有效品牌词）。"""
        if not piece_str or len(piece_str) < 2:
            return True
        piece_pre = re.sub(r'[^A-Za-z0-9\u4e00-\u9fa5°·\-/]+', ' ', piece_str).strip()
        parts = re.findall(r'[\u4e00-\u9fa5A-Za-z0-9°·\-/]{2,14}', piece_pre)
        if not parts:
            return True
        # 所有子串都是不合格的 → 是表头
        good_parts = [x for x in parts if not _bad_candidate(x)]
        return len(good_parts) == 0

    raw_lines = [ln.strip() for ln in text.replace("\r", "\n").split("\n") if ln.strip()]
    _processed_cat = set()  # 同字段前缀类别已处理成功：seller / goods / note
    _label_piece_range = {}  # 记录每个成功label在原文中的位置，后续label如果子串位置重叠也跳过

    norm_text_for_struct = text.replace(" ", "").replace("\u3000", "")
    for label, level in _SORTED_LABELS:
        cat_prefix = level[:-len('_top')] if level.endswith('_top') else level
        if cat_prefix in _processed_cat:
            continue
        patterns = [
            label + r'[\s:：]*([^\n\r]{1,80})',
        ]
        matched_ok = False
        for p in patterns:
            m = re.search(p, text)
            if not m:
                continue
            raw_piece = m.group(1).strip()
            # 先判断原始 piece 是否是表头结构字段 → 如是，先 try 下 1-3 行找真正内容
            if _is_invalid_struct_header_piece(raw_piece):
                fallback = _try_next_lines_for_content(label, raw_piece, raw_lines)
                if fallback:
                    raw_piece = fallback
            # 再做分隔符切割、首尾清理
            cut = re.split(r'[\s|｜；;（）()【】\[\]]|金额|税率|税额|数量|单价|规格型号|单位|备注|备注栏|合计', raw_piece, maxsplit=1)
            piece = cut[0].strip()
            piece = re.sub(r'^[:：_\-·•.。,，、/\\]+|[:：_\-·•.。,，、/\\]+$', '', piece).strip()
            # 如果切割后变空（fallback 整行含有大量分隔符导致被切空），就用 raw_piece 的前 60 个字符做二次处理
            if not piece:
                tmp = re.sub(r'^[*|｜\-_\s:：]+', '', raw_piece[:80]).strip()
                m_star = re.search(r'\*[^*]{1,30}\*\s*([^|｜\s*:：]{1,60})', tmp)
                if m_star:
                    piece = m_star.group(1).strip()
                else:
                    m_alt = re.match(r'[^|｜\s]{1,60}', tmp)
                    if m_alt:
                        piece = m_alt.group(0).strip()
            if not piece:
                continue
            piece_pre = re.sub(r'[^A-Za-z0-9\u4e00-\u9fa5°·\-/]+', ' ', piece).strip()
            _pre_parts = [x for x in re.findall(r'[\u4e00-\u9fa5A-Za-z0-9°·\-/]{2,14}', piece_pre) if not _bad_candidate(x)]
            if len(piece_pre) >= 2 and len(_pre_parts) == 0 and not _bad_candidate(piece):
                continue
            if len(piece) < 2:
                continue
            _sc_len_before = len(structured_candidates)

            piece_clean = re.sub(r'[^A-Za-z0-9\u4e00-\u9fa5°·\-/]+', ' ', piece).strip()
            overall_trimmed = _deep_clean_org_name(piece_clean)
            added_from_overall = False
            if 2 <= len(overall_trimmed) <= 14 and not _bad_candidate(overall_trimmed):
                structured_candidates.append((overall_trimmed, level.endswith('_top')))
                added_from_overall = True
            if not added_from_overall and len(piece_clean) > 14:
                m_core = re.match(r'([\u4e00-\u9fa5][\u4e00-\u9fa5A-Za-z0-9°·\-/]{1,22})', piece_clean)
                if m_core:
                    core = _deep_clean_org_name(m_core.group(1))
                    if 2 <= len(core) <= 14 and not _bad_candidate(core):
                        structured_candidates.append((core, level.endswith('_top')))
                        added_from_overall = True
            # 兜底细粒度切片：补充商品/项目名等（避免重复）
            already_keys = {_clean(w).lower() for w, _ in structured_candidates}
            brand_like = re.findall(r'[\u4e00-\u9fa5A-Za-z0-9°·\-/]{2,14}', piece)
            for cand in brand_like:
                if _bad_candidate(cand):
                    continue
                trimmed = _strip_org_suffixes(cand)
                for w in (trimmed, cand):
                    if not (2 <= len(w) <= 14) or _bad_candidate(w):
                        continue
                    k = _clean(w).lower()
                    if k in already_keys:
                        continue
                    already_keys.add(k)
                    is_top = (w == trimmed and level.endswith('_top'))
                    structured_candidates.append((w, is_top))
            # 只有当真的有新增候选，才算匹配成功；否则继续尝试同类别的其他标签（比如"项目"没命中再试"商品"等）
            if len(structured_candidates) > _sc_len_before:
                matched_ok = True
            break
        if matched_ok:
            _processed_cat.add(cat_prefix)

    # ============================== 阶段 2：全文混合品牌词扫描 ==============================
    # 中文品牌混合正则：以汉字开头，中间允许数字/字母/°·-，结尾汉字或数字，2-14字
    BRAND_PATTERN = re.compile(r'[\u4e00-\u9fa5][\u4e00-\u9fa5A-Za-z0-9°·\-/]{0,12}[\u4e00-\u9fa5A-Za-z0-9]?')
    full_brands = []
    flat = text.replace("\r", " ").replace("\n", " ")
    for m in BRAND_PATTERN.finditer(flat):
        w = m.group(0)
        # 结尾清理掉挂单的标点/非汉字非字母尾巴
        w = re.sub(r'[^A-Za-z0-9\u4e00-\u9fa5°·]+$', '', w)
        if _bad_candidate(w):
            continue
        # 循环剥掉多层公司组织后缀
        w = _strip_org_suffixes(w)
        if 2 <= len(w) <= 14 and not _bad_candidate(w):
            full_brands.append(w)

    # 纯中文长连续片段（2-12字）兜底
    PURE_CN = re.compile(r'[\u4e00-\u9fa5]{2,12}')
    pure_cn = []
    for m in PURE_CN.finditer(flat):
        w = m.group(0)
        if _bad_candidate(w):
            continue
        pure_cn.append(w)

    # ============================== 阶段 3：合并 + 按置信度排序 ==============================
    # 分层：
    #  L1 = 结构化 top 级别（销售方名称/项目名称/商品名直接命中的）—— 前面加 ★
    #  L2 = 结构化非 top（备注/商品/销售方弱标签）
    #  L3 = 全文品牌词（按出现早→晚）
    #  L4 = 纯中文片段兜底
    final = []

    l1 = []
    l2 = []
    seen_words = set()
    for word, is_top in structured_candidates:
        w = _clean(word)
        if not w or w in seen_words:
            continue
        seen_words.add(w)
        if is_top:
            l1.append(w)
        else:
            l2.append(w)

    # 为 L1 候选加上 ★ 前缀（保留原词，也给用户去标）
    for w in l1:
        final.append("★" + w)
    for w in l2:
        final.append(w)

    for w in full_brands:
        ww = _clean(w)
        if not ww or ww in seen_words:
            continue
        seen_words.add(ww)
        final.append(ww)

    for w in pure_cn:
        ww = _clean(w)
        if not ww or ww in seen_words:
            continue
        seen_words.add(ww)
        final.append(ww)

    # 最终保序去重 + 截断返回
    final = _dedup_preserve_order(final)
    return final[:10]


def match_memory_keyword(text: str) -> Tuple[Optional[str], Optional[str], Optional[str]]:
    """从OCR文本中匹配记忆库关键词，返回 (匹配的关键词, 分类, 票据类型)。

    相对旧实现的优化：
    1) 收集"所有命中"的关键词，不再依赖 dict 插入顺序；
    2) 命中优先按「最长匹配」（避免「滴滴」抢走「滴滴出行」）；
    3) 长度相同时，按在文本中"首次出现位置最早"优先；
    4) 仍保留旧策略：优先选择带 bill_type 的条目作为最终返回。
    """
    if not text:
        return None, None, None
    db = load_memory_db()
    keywords = db.get("keywords", {})

    hits = []  # list[tuple(keyword, first_pos, entry)]
    for keyword, value in keywords.items():
        entries = value if isinstance(value, list) else [value]
        entries_norm = []
        for e in entries:
            if isinstance(e, str):
                entries_norm.append({"category": e, "bill_type": ""})
            elif isinstance(e, dict):
                entries_norm.append({
                    "category": e.get("category", ""),
                    "bill_type": e.get("bill_type", ""),
                })
        if not entries_norm:
            continue
        idx = text.find(keyword)
        if idx >= 0:
            # 先找带 bill_type 的 entry，没有就退而求其次用第一个
            chosen = None
            for e in entries_norm:
                if e.get("bill_type"):
                    chosen = e
                    break
            if chosen is None:
                chosen = entries_norm[0]
            hits.append((keyword, idx, chosen))

    if not hits:
        return None, None, None

    # 排序：先按 keyword 长度倒序（越长越优先），长度相同按首次出现位置正序
    hits.sort(key=lambda t: (-len(t[0]), t[1]))

    # 策略微调：先把"有 bill_type"的命中挑一个最优的；如果都没有，再用上面的排序挑第一
    with_bt = [h for h in hits if h[2].get("bill_type")]
    if with_bt:
        with_bt.sort(key=lambda t: (-len(t[0]), t[1]))
        best = with_bt[0]
        return best[0], best[2].get("category"), best[2].get("bill_type")

    best = hits[0]
    return best[0], best[2].get("category"), best[2].get("bill_type")


def pdf_page_to_image(pdf_path: str, page_num: int = 0) -> Optional[bytes]:
    try:
        doc = fitz.open(pdf_path)
        page = doc[page_num]
        mat = fitz.Matrix(2, 2)
        pix = page.get_pixmap(matrix=mat)
        img_data = pix.tobytes("png")
        doc.close()
        return img_data
    except:
        return None


def image_to_bytes(img_path: str) -> Optional[bytes]:
    try:
        img = Image.open(img_path)
        if img.mode != 'RGB':
            img = img.convert('RGB')
        with tempfile.NamedTemporaryFile(suffix='.png', delete=False) as tmp:
            img.save(tmp.name, 'PNG')
            tmp.seek(0)
            return tmp.read()
    except:
        return None


def parse_flexible_date(text):
    """解析多种日期格式，返回 datetime.date 对象
    
    支持的输入格式：
    - 标准格式: 2026-01-01, 2026-1-1, 2026.01.01, 2026.1.1
    - 斜杠格式: 2026/01/01, 2026/1/1, 2023/5/6
    - 连续数字: 20260101, 20230506
    - 中文格式: 2026年1月1日, 2023年05月06日
    - 各种分隔符混用: 2023//5//6, 2023-5--6, 2023/05-06
    - 两位年份: 23-05-06 → 2023-05-06
    - 日/月/年顺序: 6/5/2023 → 2023-06-05
    - 各种分隔符: - . / 空格 :
    
    无效日期检测: 2月30日, 4月31日, 平年2月29日, 月份0/13, 日期0/32等
    """
    import re
    
    if not text or not text.strip():
        raise ValueError("空日期")
    text = text.strip()
    
    # 优先处理中文格式: 2026年1月1日 或 2026年01月01日
    m = re.match(r'^(\d{4})年(\d{1,2})月(\d{1,2})日?$', text)
    if m:
        year, month, day = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return _validate_date(year, month, day, text)
    
    # 预处理：统一分隔符，清理多余字符
    # 将所有分隔符替换为单个空格，方便后续分割
    cleaned = re.sub(r'[\.\-/:： ]+', ' ', text).strip()
    
    # 分割为数字部分
    parts = cleaned.split()
    
    # 处理连续数字情况（如 20230506）
    if len(parts) == 1 and len(parts[0]) == 8 and parts[0].isdigit():
        year = int(parts[0][:4])
        month = int(parts[0][4:6])
        day = int(parts[0][6:8])
        return _validate_date(year, month, day, text)
    
    # 处理特殊情况：原始文本只有一个连续数字块
    if len(parts) == 1:
        # 尝试匹配 4-2-2 或 2-2-4 格式
        m = re.match(r'^(\d{4})[\.\-/: ]*(\d{1,2})[\.\-/: ]*(\d{1,2})$', text)
        if m:
            year = int(m.group(1))
            month = int(m.group(2))
            day = int(m.group(3))
            return _validate_date(year, month, day, text)
        raise ValueError(f"无法识别日期格式: {text}")
    
    if len(parts) == 3:
        nums = []
        for p in parts:
            try:
                nums.append(int(p))
            except ValueError:
                raise ValueError(f"无法识别日期: {text}")
        
        # 判断日期顺序
        if len(parts[0]) == 4:  # YYYY MM DD
            year, month, day = nums[0], nums[1], nums[2]
            return _validate_date(year, month, day, text)
        elif len(parts[2]) == 4:  # DD MM YYYY 或 MM DD YYYY
            year = nums[2]
            # 判断是 日/月/年 还是 月/日/年
            if nums[0] > 12:  # 一定是 日/月/年
                month, day = nums[1], nums[0]
            elif nums[1] > 12:  # 一定是 月/日/年
                month, day = nums[0], nums[1]
            else:  # 两个都 <=12，按月/日/年处理
                month, day = nums[0], nums[1]
            return _validate_date(year, month, day, text)
        elif len(parts[0]) == 2:  # YY MM DD
            year = _expand_year(nums[0])
            month, day = nums[1], nums[2]
            return _validate_date(year, month, day, text)
        else:
            raise ValueError(f"无法识别日期格式: {text}")
    
    raise ValueError(f"无法识别日期: {text}")


def _expand_year(two_digit_year):
    """将两位年份扩展为四位年份
    
    规则: 70-99 → 1970-1999, 00-69 → 2000-2069
    """
    if 70 <= two_digit_year <= 99:
        return 1900 + two_digit_year
    else:  # 0-69
        return 2000 + two_digit_year


def _validate_date(year, month, day, original_text):
    """验证日期有效性并返回 date 对象
    
    检测:
    - 年份 <= 0 或 > 2100
    - 月份 < 1 或 > 12
    - 日期 < 1 或 > 该月最大天数
    """
    if year <= 0 or year > 2100:
        raise ValueError(f"无效年份: {year}")
    if month < 1 or month > 12:
        raise ValueError(f"无效月份: {month}")
    
    # 检查该月最大天数
    max_day = _get_max_day(year, month)
    if day < 1 or day > max_day:
        month_names = ['', '1月', '2月', '3月', '4月', '5月', '6月',
                      '7月', '8月', '9月', '10月', '11月', '12月']
        raise ValueError(f"{year}年{month}月最多{max_day}天，输入的日期{day}无效")
    
    return datetime.date(year, month, day)


def _get_max_day(year, month):
    """获取指定月份的最大天数"""
    if month in (1, 3, 5, 7, 8, 10, 12):
        return 31
    elif month in (4, 6, 9, 11):
        return 30
    elif month == 2:
        # 判断是否为闰年
        if (year % 4 == 0 and year % 100 != 0) or (year % 400 == 0):
            return 29
        else:
            return 28
    return 30


def format_date_auto(entry_widget):
    """对 Entry 中的日期文本自动格式化为 YYYY-MM-DD

    在 FocusOut/Return 时调用，识别多种格式并自动转换。
    返回 True 表示成功格式化。
    """
    try:
        text = entry_widget.get().strip()
        if not text:
            return False
        d = parse_flexible_date(text)
        formatted = d.strftime('%Y-%m-%d')
        if text != formatted:
            entry_widget.delete(0, tk.END)
            entry_widget.insert(0, formatted)
        return True
    except (ValueError, tk.TclError, AttributeError, RuntimeError):
        return False


def show_calendar_popup(parent_toplevel, entry_widget, companion_entry=None, on_date_selected=None):
    """增强版日历弹窗（1.2倍放大，年月可点击，自动填充联动）

    Args:
        parent_toplevel: 父 Toplevel 窗口
        entry_widget: 当前要填入日期的 Entry
        companion_entry: 可选，同行另一日期 Entry（开始日期选中时自动填充结束日期+1天）
        on_date_selected: 可选，日期选中后的回调函数，用于刷新天数等
    """
    import calendar as cal_module

    # 读取当前日期定位
    current_text = entry_widget.get().strip()
    try:
        init_date = parse_flexible_date(current_text)
        year, month = init_date.year, init_date.month
    except (ValueError, TypeError, AttributeError):
        # 尝试从 companion_entry 推算
        if companion_entry:
            try:
                comp_text = companion_entry.get().strip()
                comp_date = parse_flexible_date(comp_text)
                year, month = comp_date.year, comp_date.month
            except (ValueError, TypeError, AttributeError):
                now = datetime.datetime.now()
                year, month = now.year, now.month
        else:
            now = datetime.datetime.now()
            year, month = now.year, now.month

    cal_top = tk.Toplevel(parent_toplevel)
    cal_top.title("选择日期")
    cal_top.transient(parent_toplevel)
    cal_top.grab_set()
    cal_top.resizable(True, True)
    cal_top.configure(bg='#ffffff')

    cal_state = {'year': year, 'month': month, 'mode': 'calendar'}

    # === 顶部导航 ===
    nav_frame = tk.Frame(cal_top, bg='#ffffff')
    nav_frame.pack(fill=tk.X, padx=12, pady=(12, 6))

    btn_style = {'bg': '#f0f0f0', 'fg': '#333333', 'bd': 0, 'relief': 'flat',
                 'font': ('Arial', 14), 'cursor': 'hand2', 'padx': 10, 'pady': 3}

    def prev_month():
        cal_state['month'] -= 1
        if cal_state['month'] < 1:
            cal_state['month'] = 12
            cal_state['year'] -= 1
        refresh_view()

    def next_month():
        cal_state['month'] += 1
        if cal_state['month'] > 12:
            cal_state['month'] = 1
            cal_state['year'] += 1
        refresh_view()

    def prev_year():
        cal_state['year'] -= 1
        refresh_view()

    def next_year():
        cal_state['year'] += 1
        refresh_view()

    btn_prev_year = tk.Button(nav_frame, text="◀◀", command=prev_year, **btn_style)
    btn_prev_year.pack(side=tk.LEFT)
    btn_prev_month = tk.Button(nav_frame, text="◀", command=prev_month, **btn_style)
    btn_prev_month.pack(side=tk.LEFT, padx=(4, 0))

    month_label = tk.Label(nav_frame, text="", font=('Microsoft YaHei UI', 14, 'bold'),
                           bg='#ffffff', fg='#1677ff', cursor='hand2')
    month_label.pack(side=tk.LEFT, expand=True)
    month_label.bind('<Button-1>', lambda e: _toggle_year_month_picker())

    btn_next_year = tk.Button(nav_frame, text="▶▶", command=next_year, **btn_style)
    btn_next_year.pack(side=tk.RIGHT)
    btn_next_month = tk.Button(nav_frame, text="▶", command=next_month, **btn_style)
    btn_next_month.pack(side=tk.RIGHT, padx=(4, 0))

    # === 内容区域容器 ===
    content_frame = tk.Frame(cal_top, bg='#ffffff')
    content_frame.pack(fill=tk.BOTH, expand=True, padx=12)

    # --- 日历视图 ---
    cal_view = tk.Frame(content_frame, bg='#ffffff')

    weekday_frame = tk.Frame(cal_view, bg='#ffffff')
    weekday_frame.pack(fill=tk.X)
    for w in ['一', '二', '三', '四', '五', '六', '日']:
        fg_color = '#ff4d4f' if w in ('六', '日') else '#666666'
        tk.Label(weekday_frame, text=w, width=5, font=('Arial', 12, 'bold'),
                 bg='#ffffff', fg=fg_color).pack(side=tk.LEFT)

    days_frame = tk.Frame(cal_view, bg='#ffffff')
    days_frame.pack(fill=tk.X, pady=(2, 4))

    today_btn_frame = tk.Frame(cal_view, bg='#ffffff')
    today_btn_frame.pack(fill=tk.X, pady=(0, 10))

    def go_today():
        now = datetime.datetime.now()
        cal_state['year'] = now.year
        cal_state['month'] = now.month
        refresh_view()

    tk.Button(today_btn_frame, text="今天", command=go_today,
              bg='#1677ff', fg='#ffffff', bd=0, relief='flat',
              font=('Microsoft YaHei UI', 10), cursor='hand2',
              padx=16, pady=4).pack()

    # --- 年月选择器视图 ---
    ym_view = tk.Frame(content_frame, bg='#ffffff')

    ym_months_frame = tk.Frame(ym_view, bg='#ffffff')
    ym_months_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

    def _refresh_ym_view():
        for w in ym_months_frame.winfo_children():
            w.destroy()
        now = datetime.datetime.now()
        for row_idx in range(3):
            row_f = tk.Frame(ym_months_frame, bg='#ffffff')
            row_f.pack(fill=tk.X, pady=2)
            for col_idx in range(4):
                m = row_idx * 4 + col_idx + 1
                is_current = (cal_state['year'] == now.year and m == now.month)
                is_selected = (m == cal_state['month'])
                if is_selected:
                    bg, fg = '#1677ff', '#ffffff'
                elif is_current:
                    bg, fg = '#e6f4ff', '#1677ff'
                else:
                    bg, fg = '#f5f6f8', '#333333'

                def on_month_click(mo=m):
                    cal_state['month'] = mo
                    cal_state['mode'] = 'calendar'
                    refresh_view()

                tk.Button(row_f, text=f"{m}月", width=7, bg=bg, fg=fg,
                          bd=0, relief='flat', cursor='hand2',
                          font=('Microsoft YaHei UI', 11, 'bold' if is_selected else 'normal'),
                          activebackground='#4096ff', activeforeground='#ffffff',
                          command=on_month_click).pack(side=tk.LEFT, padx=3, pady=2)

    def _toggle_year_month_picker():
        if cal_state['mode'] == 'calendar':
            cal_state['mode'] = 'year_month'
            refresh_view()
        else:
            cal_state['mode'] = 'calendar'
            refresh_view()

    def refresh_view():
        if cal_state['mode'] == 'calendar':
            # 隐藏年月选择器，显示日历
            ym_view.pack_forget()
            cal_view.pack(fill=tk.BOTH, expand=True)
            # 导航按钮显示
            btn_prev_year.config(text="◀◀")
            btn_next_year.config(text="▶▶")
            _refresh_calendar()
        else:
            # 隐藏日历，显示年月选择器
            cal_view.pack_forget()
            ym_view.pack(fill=tk.BOTH, expand=True)
            # 导航按钮隐藏（用年月选择器自己的导航）
            month_label.config(text=f"{cal_state['year']} 年")
            _refresh_ym_view()

    def _refresh_calendar():
        month_label.config(text=f"{cal_state['year']} 年 {cal_state['month']} 月")

        for w in days_frame.winfo_children():
            w.destroy()

        c = cal_module.Calendar(firstweekday=0)
        today = datetime.datetime.now()
        # 尝试解析当前entry中的日期作为已选中高亮
        try:
            selected = parse_flexible_date(entry_widget.get().strip())
        except (ValueError, TypeError, AttributeError):
            selected = None

        weeks = c.monthdayscalendar(cal_state['year'], cal_state['month'])
        for week in weeks:
            row_f = tk.Frame(days_frame, bg='#ffffff')
            row_f.pack(fill=tk.X)
            for day in week:
                if day == 0:
                    tk.Label(row_f, text="", width=5, bg='#ffffff',
                             font=('Arial', 12)).pack(side=tk.LEFT)
                else:
                    this_date = datetime.date(cal_state['year'], cal_state['month'], day)
                    is_today = (this_date == today.date())
                    is_selected = (selected and this_date == selected)
                    # 检查是否大于今天
                    is_future = this_date > today.date()

                    if is_future:
                        bg, fg = '#f0f0f0', '#cccccc'
                        disabled = True
                    elif is_selected:
                        bg, fg = '#1677ff', '#ffffff'
                        disabled = False
                    elif is_today:
                        bg, fg = '#e6f4ff', '#1677ff'
                        disabled = False
                    else:
                        bg, fg = '#ffffff', '#333333'
                        disabled = False

                    def on_day_click(d=day):
                        ds = f"{cal_state['year']}-{cal_state['month']:02d}-{d:02d}"
                        entry_widget.delete(0, tk.END)
                        entry_widget.insert(0, ds)

                        # 自动填充 companion_entry（开始日期 → 结束日期+1天）
                        if companion_entry is not None:
                            try:
                                selected_date = datetime.date(cal_state['year'], cal_state['month'], d)
                                next_day = selected_date + datetime.timedelta(days=1)
                                end_str = next_day.strftime('%Y-%m-%d')
                                # 仅当结束日期为空或与开始日期相同时自动填充
                                current_end = companion_entry.get().strip()
                                if not current_end or current_end == ds:
                                    companion_entry.delete(0, tk.END)
                                    companion_entry.insert(0, end_str)
                            except Exception:
                                pass

                        # 触发日期选中回调（用于刷新天数等）
                        if on_date_selected:
                            try:
                                on_date_selected()
                            except Exception:
                                pass

                        cal_top.destroy()

                    btn = tk.Button(row_f, text=str(day), width=5, bg=bg, fg=fg,
                              bd=0, relief='flat', cursor='hand2' if not disabled else 'arrow',
                              font=('Arial', 12, 'bold' if is_today else 'normal'),
                              activebackground='#4096ff', activeforeground='#ffffff'
                              )
                    if not disabled:
                        btn.config(command=on_day_click)
                    else:
                        btn.config(state='disabled')
                    btn.pack(side=tk.LEFT, pady=2)

    # 初始渲染
    refresh_view()

    # 居中显示
    cal_top.update_idletasks()
    w = cal_top.winfo_width()
    h = cal_top.winfo_height()
    x = parent_toplevel.winfo_x() + (parent_toplevel.winfo_width() - w) // 2
    y = parent_toplevel.winfo_y() + (parent_toplevel.winfo_height() - h) // 2
    cal_top.geometry(f"+{x}+{y}")


def extract_date(text: str) -> Optional[str]:
    priority_patterns = [
        r'(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}[日]?)\s+\d{1,2}:\d{2}\s*开',
        r'(?:出发时间|乘车时间|乘车日期|出发日期|乘车)[：:\s]*(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}[日]?)',
        r'(?:出发时间|乘车时间|乘车日期|出发日期|乘车)[：:\s]*(\d{4}\d{2}\d{2})',
    ]
    
    for pattern in priority_patterns:
        match = re.search(pattern, text)
        if match:
            date_str = match.group(1)
            date_str = re.sub(r'[年月日]', '-', date_str)
            date_str = re.sub(r'--', '-', date_str)
            try:
                dt = datetime.datetime.strptime(date_str[:10], '%Y-%m-%d')
                return dt.strftime('%Y-%m-%d')
            except:
                pass
    
    general_patterns = [
        r'(\d{4}[-/年]\d{1,2}[-/月]\d{1,2}[日]?)',
        r'(\d{4}\d{2}\d{2})',
    ]
    
    dates_found = []
    for pattern in general_patterns:
        matches = re.findall(pattern, text)
        for m in matches:
            date_str = m
            date_str = re.sub(r'[年月日]', '-', date_str)
            date_str = re.sub(r'--', '-', date_str)
            try:
                dt = datetime.datetime.strptime(date_str[:10], '%Y-%m-%d')
                dates_found.append(dt.strftime('%Y-%m-%d'))
            except:
                pass
    
    if dates_found:
        return dates_found[0]
    
    return None


def _extract_ocr_accommodation_amount(text: str, all_numbers: List[float]) -> Optional[float]:
    """
    OCR专用：住宿票/发票金额提取
    不依赖标记词（OCR文本中标记词和金额经常对不上），改用数学验证法：
    发票的含税价 = 金额 + 税额，找到满足 a + b ≈ c 的 c 即为含税价
    例如：433.66 + 4.34 = 438.00 → 438.00就是含税价
    """
    if not all_numbers:
        return None

    # 去重并排序
    unique_nums = sorted(set(all_numbers), reverse=True)

    # 策略1：数学验证法 — 找 a + b ≈ c 的 c
    # 含税价 c = 金额 a + 税额 b，其中 a > b > 0
    best_total = None
    for i, c in enumerate(unique_nums):
        for j, a in enumerate(unique_nums):
            if j == i or a >= c:
                continue
            expected_b = round(c - a, 2)
            if expected_b <= 0:
                continue
            # 在列表中查找 expected_b
            for k, b in enumerate(unique_nums):
                if k == i or k == j:
                    continue
                if abs(b - expected_b) < 0.02:
                    # 找到满足 a + b = c 的组合
                    if best_total is None or c > best_total:
                        best_total = c
                    break
            if best_total is not None and best_total == c:
                break

    if best_total is not None:
        return best_total

    # 策略2：fallback 取最大值（无数学关系可验证时的保底）
    return max(all_numbers)


def extract_amount(text: str, ticket_type: str = "", ocr_used: bool = False) -> float:
    """提取票据金额，优先返回价税合计（含税金额）"""
    # 策略1：大写金额解析 — 对所有票据类型生效
    # 发票通常有大写金额（如"柒拾叁圆贰角壹分"），解析后在数字列表中找精确匹配
    chinese_amount = parse_chinese_number(text)

    all_numbers = []
    patterns = [
        r'¥\s*([\d,]+\.\d{2})',
        r'([\d,]+\.\d{2})元',
        r'([\d,]+\.\d{2})',
    ]

    for pattern in patterns:
        matches = re.findall(pattern, text)
        for m in matches:
            try:
                val = float(m.replace(',', ''))
                if 0 < val < 100000:
                    all_numbers.append(val)
            except:
                pass

    # 策略1结果：大写金额在数字列表中有精确匹配 → 就是价税合计
    if chinese_amount and chinese_amount > 0:
        for num in all_numbers:
            if abs(num - chinese_amount) < 0.01:
                return num

    # 策略2：数学验证法 a+b≈c — 对所有票据类型生效
    # 发票结构：金额(不含税) + 税额 = 价税合计，找到满足 a+b≈c 的最大 c 即可
    if all_numbers and len(all_numbers) >= 3:
        unique_nums = sorted(set(all_numbers), reverse=True)
        best_total = None
        for i, c in enumerate(unique_nums):
            for j, a in enumerate(unique_nums):
                if j == i or a >= c:
                    continue
                expected_b = round(c - a, 2)
                if expected_b <= 0:
                    continue
                for k, b in enumerate(unique_nums):
                    if k == i or k == j:
                        continue
                    if abs(b - expected_b) < 0.02:
                        if best_total is None or c > best_total:
                            best_total = c
                        break
                if best_total is not None and best_total == c:
                    break
        if best_total is not None:
            return best_total

    # 策略3：住宿票/发票特有 — OCR路径兜底取max
    if ticket_type in ("住宿票", "发票") and all_numbers:
        if ocr_used:
            return max(all_numbers)
        elif len(all_numbers) >= 3:
            return max(all_numbers)

    # 策略4：优先标记词（小写/价税合计后的第一个金额）
    priority_markers = ['(小写)', '（小写）', '小写', '价税合计', '含税金额']

    for marker in priority_markers:
        idx = text.find(marker)
        if idx != -1:
            after_marker = text[idx + len(marker):]
            match = re.search(r'¥\s*([\d,]+\.\d{2})', after_marker)
            if match:
                try:
                    val = float(match.group(1).replace(',', ''))
                    if 0 < val < 100000:
                        return val
                except:
                    pass
            match = re.search(r'([\d,]+\.\d{2})', after_marker)
            if match:
                try:
                    val = float(match.group(1).replace(',', ''))
                    if 0 < val < 100000:
                        return val
                except:
                    pass

    lines = text.split('\n')
    for line in lines:
        if '(小写)' in line or '（小写）' in line or '小写' in line:
            match = re.search(r'¥\s*([\d,]+\.\d{2})', line)
            if match:
                try:
                    val = float(match.group(1).replace(',', ''))
                    if 0 < val < 100000:
                        return val
                except:
                    pass
            match = re.search(r'([\d,]+\.\d{2})', line)
            if match:
                try:
                    val = float(match.group(1).replace(',', ''))
                    if 0 < val < 100000:
                        return val
                except:
                    pass

    priority_patterns = [
        r'(?:价税合计|含税金额)[^\d]*([\d,]+\.\d{2})',
        r'(?:小写|小写金额)[：:]?\s*¥\s*([\d,]+\.\d{2})',
        r'(?:合计|总价|实付|金额|总计)[^\d]*([\d,]+\.\d{2})',
        r'¥\s*([\d,]+\.\d{2})',
    ]

    for pattern in priority_patterns:
        match = re.search(pattern, text)
        if match:
            try:
                val = float(match.group(1).replace(',', ''))
                if 0 < val < 100000:
                    return val
            except:
                pass

    if all_numbers:
        return max(all_numbers)

    if chinese_amount and 0 < chinese_amount < 100000:
        return chinese_amount

    return 0.0


def extract_route(text: str) -> Tuple[Optional[str], Optional[str]]:
    """
    从 OCR / PDF 文本中提取 (出发站, 到达站) 或 (出发地, 目的地)。
    5 级优先级（置信度从高到低），P1~P4 都使用「标签语义 / 分隔符方向性」确保顺序正确，
    只有 P5 兜底时才退化到站名出现顺序（并加标签词过滤避免把到达类的站名当出发）。
    修复 v1.0 核心 Bug：原逻辑按 "先匹配到的站 → departure" 赋值，遇到始发/终到站时会反。
    """
    if not text:
        return None, None

    lines = [l.strip() for l in text.split('\n') if l.strip()]
    flat = text.replace('\r', '\n')

    # 归一化：全角冒号 / 全角空格
    flat = flat.replace('：', ':').replace('\u3000', ' ')
    norm_lines = [l.replace('：', ':').replace('\u3000', ' ') for l in lines]

    def _clean_station(s: str) -> str:
        if not s: return ''
        s = s.strip().strip('：:;；。.，,')
        s = re.sub(r'(?<![A-Za-z])\d+$', '', s).strip()
        s = re.sub(r'[站站場]+$', '', s).strip()
        s = re.sub(r'(?<![A-Za-z])\d+$', '', s).strip()
        return s

    def _is_valid_station(s: str) -> bool:
        if not s or len(s) < 2 or len(s) > 14: return False
        if not re.search(r'[\u4e00-\u9fa5]{2,}', s): return False
        # 中文字符超过 8 个的几乎不是站名（机场/火车站一般 2~5 字，加上航站楼T3也就 5~6 字）
        cn_only = re.sub(r'[A-Za-z0-9]', '', s)
        if len(cn_only) > 8: return False
        bad = {'票价', '日期', '车次', '时间', '座位', '检票', '二等座', '一等座',
               '硬座', '硬卧', '软卧', '商务座', '特等座', '开票', '金额', '合计',
               '发站', '到站', '始发站', '终到站', '出发站', '到达站', '出发地',
               '目的地', '乘车人', '报销', '凭证', '车厢', '座位号', '等级', '铺位',
               '到达', '出发', '始发', '终到', '开点', '到点', '车补', '票价额',
               '到站时效', '始发时效', '元', '票价额', '合计', '含税', '税额',
               '税率', '收款', '复核', '报销凭证', '购票', '订单号', '证件号',
               '实名', '发票', '号码', '代码', '电子客票', '二维码', '检票口',
               '起飞', '降落', '起飞地', '降落地', '航班', '航站楼', '登机口',
               '行李', '托运', '值机', '登机', '燃油', '基建', '机场建设',
               '票号', '购票日期', '乘车日期', '证件类型', '证件号码', '身份证',
               '打印日期', '姓名', '席别', '订单', '全称', '识别号', '地址',
               '开户行', '电子客票报销凭证', '报销凭证号', '车站', '验证码',
               '备注', '经办人', '开票日期', '纳税人', '规格', '型号', '单位',
               '数量', '单价', '校验码', '机器编号', '电子发票', '国家税务',
               '税务总局', '发票监制', '监制章', '二维码', '发票号码', '开票日期',
               '购买方', '销售方', '统一社会', '社会信用', '信用代码', '有限公司',
               '集团', '股份', '有限', '责任', '公司'}
        if s in bad: return False
        # 包含非站名关键词的词直接过滤（+买票/发货/请到等铁路底部标语、+公司/发票等商业词汇）
        bad_tokens = ('票号', '报销', '凭证', '订单', '证件', '姓名', '打印', '电子客票',
                      '二维码', '身份证', '号码', '日期', '车厢', '座位', '检票',
                      '登机', '航站楼', '托运', '开票', '含税', '税率', '复核',
                      '收款', '付款', '纳税人', '识别号', '开户行', '地址', '电话',
                      '单位', '数量', '单价', '金额', '规格', '型号', '备注', '经办人',
                      '买票', '发货', '请到', '旅途', '愉快', '祝您', '铁路',
                      '集团', '有限', '公司', '股份', '发票', '税务', '监制',
                      '信用', '代码', '购买', '销售', '社会', '统一')
        for tok in bad_tokens:
            if tok in s: return False
        return True

    def _mk(a, b):
        a, b = _clean_station(a), _clean_station(b)
        if _is_valid_station(a) and _is_valid_station(b) and a != b:
            return (a, b)
        return None

    # ============================================================
    # P1：强语义标签对（按标签语义赋值 → 绝对不允许出现顺序反）
    #     修复 v1.0 核心缺陷：始发/终到 标签 不认识 直接把到达当出发
    # ============================================================
    DEPARTURE_LABELS = [
        '始发站', '发站', '出发站', '出发地', '出发', '乘车站', '上车地点', '开车地点',
        '开:', '开站', '始发', '发车地点', '起站', '乘车点', '起飞', '起飞地',
        '离港', '离港地', '起飞机场',
    ]
    ARRIVAL_LABELS = [
        '终到站', '到站', '到达站', '到达地', '到达', '下车站', '下车地点', '抵达地点',
        '抵达', '到:', '到点站', '终到', '目的地', '抵站', '到达站点', '降落',
        '降落地', '进港', '进港地', '降落机场', '抵达地',
    ]

    # P1a) 成对扫描出发/到达标签，按标签语义直接赋值（最高置信度）
    #   修复：按行扫描防止跨行乱抓；同时支持 3 种 OCR 布局：
    #         (A) 标签:站名 / (B) 站名 标签 / (C) 标签独占一行，站名在下一行缩进
    dep_label, arr_label = None, None
    S_RE = r'[\u4e00-\u9fa5]{2,8}[A-Za-z0-9]{0,6}站?'
    def _p1a_station_in_line(line, LABELS):
        """在单行内找 LABELS 对应的站名：支持 标签 站名 与 站名 标签 两种布局"""
        best = None
        for lbl in LABELS:
            # 布局A：标签 [冒号] 站名（同一行内）
            m = re.search(rf'{re.escape(lbl)}[ \t]*[:：]?[ \t]*({S_RE})', line)
            if m:
                s = _clean_station(m.group(1))
                if _is_valid_station(s):
                    d = m.end(1) - m.start() - len(lbl)
                    if best is None or d < best[0]: best = (d, s)
            # 布局B：站名 [冒号/空格] 标签（如 上海虹桥站 终到）
            m = re.search(rf'({S_RE})[ \t]*[:：]?[ \t]*{re.escape(lbl)}', line)
            if m:
                s = _clean_station(m.group(1))
                if _is_valid_station(s):
                    d = m.end() - m.start(1) - len(lbl)
                    if best is None or d < best[0]: best = (d, s)
        return best[1] if best else None
    def _p1a_label_only_line(line, LABELS):
        """判断某行是否只包含标签词（无其他中文/数字），若是则返回匹配到的标签"""
        stripped = line.strip()
        for lbl in LABELS:
            if re.fullmatch(rf'{re.escape(lbl)}[ \t:：]*', stripped):
                return lbl
        return None
    def _p1a_next_line_station(next_line):
        """提取下一行开头缩进中的站名（去除前后空白/缩进）。如 '    重庆北' -> '重庆北'"""
        stripped = next_line.strip()
        m = re.match(rf'^({S_RE})', stripped)
        if m:
            s = _clean_station(m.group(1))
            return s if _is_valid_station(s) else None
        return None
    N = len(norm_lines)
    for i, line in enumerate(norm_lines):
        # 先尝试同布局A/B
        if dep_label is None:
            dep_label = _p1a_station_in_line(line, DEPARTURE_LABELS)
        if arr_label is None:
            arr_label = _p1a_station_in_line(line, ARRIVAL_LABELS)
        # 布局C：标签独占一行时，从下一行开头缩进抓站名
        if i + 1 < N:
            nxt = norm_lines[i + 1]
            if dep_label is None:
                lbl = _p1a_label_only_line(line, DEPARTURE_LABELS)
                if lbl:
                    st = _p1a_next_line_station(nxt)
                    if st: dep_label = st
            if arr_label is None:
                lbl = _p1a_label_only_line(line, ARRIVAL_LABELS)
                if lbl:
                    st = _p1a_next_line_station(nxt)
                    if st: arr_label = st
        if dep_label and arr_label: break
    if dep_label and arr_label and dep_label != arr_label:
        return (dep_label, arr_label)

    # P1b) 方向性短语：天然左出发右到达（最高置信度之一，真实OCR常见变体全覆盖）
    # 基础站名：中文2-8字 + 可选字母数字(T2/T3/S1等) + 可选"站"尾
    S = r'[\u4e00-\u9fa5]{2,8}[A-Za-z0-9]{0,6}站?'
    # P1b-1 最强匹配：带"开"和"到"的箭头格式（如 杭州东08:00开→苏州09:15到）
    P1B1 = rf'({S})[^→=>\n]{{0,25}}?开[^→=>\n]{{0,15}}?[→=>][^→=>\n]{{0,15}}?({S})[^→=>\n]{{0,25}}?到'
    for m in re.finditer(P1B1, flat):
        res = _mk(m.group(1), m.group(2))
        if res: return res
    # P1b-2 标准方向性：A 开往 B / A 前往 B
    P1B2 = rf'({S})\s*(?:开往|前往|开往方向|前往方向|驶往)\s*({S})'
    for m in re.finditer(P1B2, flat):
        res = _mk(m.group(1), m.group(2))
        if res: return res
    # P1b-3 箭头/横杠：A→B / A—B / A至B（允许中间夹时间、车次等0-25个非分隔符字符）
    #   注意："到"单字作分隔符太危险（请到/到达/到站都是常见词），因此"到"要求前后非汉字（如 南京南到上海虹桥）
    for sep in [r'[→=>]',
                r'[———\-—–]{1,3}',
                r'\s*至\s*',
                r'(?<![\u4e00-\u9fa5])到(?![\u4e00-\u9fa5])']:
        pat = rf'({S})[^→=>\-—–至到开往\n]{{0,25}}?{sep}[^=>\-—–至到开往\n]{{0,25}}?({S})'
        for m in re.finditer(pat, flat):
            res = _mk(m.group(1), m.group(2))
            if res: return res

    # ============================================================
    # 版面方向判断函数（P2/P4/P5 共用）
    # 返回 True(正常:出发在前) / False(反转:到达在前) / None(无标签无法判断)
    # ============================================================
    def _detect_layout_direction():
        first_dep = min([flat.find(l) for l in DEPARTURE_LABELS if flat.find(l) >= 0] or [10**9])
        first_arr = min([flat.find(l) for l in ARRIVAL_LABELS if flat.find(l) >= 0] or [10**9])
        if first_dep >= 10**9 or first_arr >= 10**9:
            return None
        # 全局标签顺序：到达标签在前 → 反转
        if first_arr < first_dep:
            return False
        # 同一行内检查标签左右顺序（如 "郑州东 邯郸东 / 到站 发站"）
        for line in norm_lines:
            dep_pos = -1; arr_pos = -1
            for lbl in DEPARTURE_LABELS:
                p = line.find(lbl)
                if p >= 0 and (dep_pos < 0 or p < dep_pos): dep_pos = p
            for lbl in ARRIVAL_LABELS:
                p = line.find(lbl)
                if p >= 0 and (arr_pos < 0 or p < arr_pos): arr_pos = p
            if dep_pos >= 0 and arr_pos >= 0:
                return dep_pos < arr_pos  # 出发标签在左=正常，在右=反转
        return True

    # ============================================================
    # P2：同一行内的站对（左边出发右边到达天然顺序）
    # 关键修复：只有恰好2个站才立即return，但先检查方向标签是否需要翻转
    # >2个站时仅缓存为 fallback（避免把经停站当起终点）
    # ============================================================
    p2_fallback = None  # (a, b) 仅当 P3/P4/P5 全部失败时使用
    for line in norm_lines:
        stations_in_line = []
        # 先找"带站字"的候选（末尾允许字母数字）
        for m in re.finditer(r'([\u4e00-\u9fa5]{2,8}[A-Za-z0-9]{0,6}站)', line):
            st = _clean_station(m.group(1))
            if _is_valid_station(st):
                stations_in_line.append((st, m.start()))
        # 不足2个时，再补"2-8字中文+可选字母数字"（OCR漏识别站字）
        # 注意：站名后可能紧跟车次（如 邯郸东G311郑州东），需截断车次部分
        if len(stations_in_line) < 2:
            for m in re.finditer(r'(?<![\u4e00-\u9fa5])([\u4e00-\u9fa5]{2,8})(?![\u4e00-\u9fa5])', line):
                st = _clean_station(m.group(1))
                if _is_valid_station(st) and st not in [s for s, _ in stations_in_line]:
                    stations_in_line.append((st, m.start()))
        has_train = bool(re.search(r'[GCDKTZ]\d{1,5}', line))
        has_time = bool(re.search(r'\d{1,2}[:：]\d{2}', line))
        if len(stations_in_line) >= 2:
            stations_in_line.sort(key=lambda x: x[1])
            uniq = []; seen = set()
            for s, _ in stations_in_line:
                if s not in seen: seen.add(s); uniq.append(s)
            if len(uniq) == 2:
                # 恰好2个站 → 按 OCR 从左到右扫描顺序：左边=出发，右边=到达
                # 仅当有明确的反转信号（标签方向指示）时才翻转
                layout = _detect_layout_direction()
                
                if layout is False:
                    # 有标签且方向反转 → 翻转
                    res = _mk(uniq[1], uniq[0])
                else:
                    # 默认：左边=出发，右边=到达（OCR 自然扫描顺序）
                    res = _mk(uniq[0], uniq[1])
                if res: return res
            elif len(uniq) > 2:
                # >2个站：经停站情况，首末可能不是真正的起终点
                # 只缓存为 fallback，不直接 return（交给 P3/P4 标签语义来判断）
                if p2_fallback is None:
                    fb = _mk(uniq[0], uniq[-1])
                    if fb: p2_fallback = fb

    # ============================================================
    # P3：标签附近最近站名匹配（始发类词最近=出发；终到类最近=到达）
    # 修复：同时搜索标签 前 radius 字符 + 后 radius 字符；真实距离=min(|站-标签|)
    #       禁止跨行（若站名与标签之间存在 \n，跳过 —— 跨行大概率是 OCR 下一行的另一个字段）
    # ============================================================
    def _nearest_near_labels(LABELS, radius=25):
        best = None  # (distance, station_name)
        STN_W = r'[\u4e00-\u9fa5]{2,8}[A-Za-z0-9]{0,6}站?'
        for lbl in LABELS:
            for lm in re.finditer(re.escape(lbl), flat):
                ls, le = lm.span()  # 标签本身的起止位置
                # --- 标签后 (le ~ le+radius) 搜索站名：禁止跨过 \n ---
                after_seg = flat[le: min(len(flat), le + radius)]
                nl = after_seg.find('\n')
                if nl >= 0: after_seg = after_seg[:nl]  # 截断到换行为止
                for sm in re.finditer(STN_W, after_seg):
                    st_end_in_flat = le + sm.end()
                    dist = st_end_in_flat - le  # 站(末尾)到标签(末尾)的距离
                    s = _clean_station(sm.group(0))
                    if _is_valid_station(s):
                        if best is None or dist < best[0]:
                            best = (dist, s)
                # --- 标签前 (ls-radius ~ ls) 搜索站名：同样禁止跨行 ---
                before_seg = flat[max(0, ls - radius): ls]
                nl = before_seg.rfind('\n')
                if nl >= 0: before_seg = before_seg[nl+1:]  # 只取换行之后到标签前
                bstart = max(0, ls - radius) + (nl + 1 if nl >= 0 else 0)
                for sm in re.finditer(STN_W, before_seg):
                    st_start_in_flat = (max(0, ls - radius) if nl < 0 else max(0, ls - radius) + nl + 1) + sm.start()
                    dist = ls - st_start_in_flat
                    s = _clean_station(sm.group(0))
                    if _is_valid_station(s):
                        if best is None or dist < best[0]:
                            best = (dist, s)
        return best[1] if best else None

    dep_p3 = _nearest_near_labels(DEPARTURE_LABELS)
    arr_p3 = _nearest_near_labels(ARRIVAL_LABELS)
    if dep_p3 and arr_p3 and dep_p3 != arr_p3:
        return (dep_p3, arr_p3)

    # ============================================================
    # P4：全局站名扫描 + 版面规律校正（避免 OCR 先扫到达列导致出发到达反）
    # 使用上方已定义的 _detect_layout_direction() 判断方向
    # ============================================================
    all_stations = []
    for m in re.finditer(r'([\u4e00-\u9fa5]{2,8}站)', flat):
        s = _clean_station(m.group(1))
        if _is_valid_station(s):
            all_stations.append((s, m.start()))
    uniq_stations = []; seen = set()
    for s, o in all_stations:
        if s not in seen: seen.add(s); uniq_stations.append((s, o))
    if len(uniq_stations) >= 2:
        layout = _detect_layout_direction()
        if layout is False:
            # OCR 先扫到到达列 → 翻转
            rev = list(reversed(uniq_stations))
            res = _mk(rev[0][0], rev[-1][0])
            if res: return res
        # 正常版面：先出现=出发，最后出现=到达
        res = _mk(uniq_stations[0][0], uniq_stations[-1][0])
        if res: return res
        if len(uniq_stations) >= 2:
            res = _mk(uniq_stations[0][0], uniq_stations[1][0])
            if res: return res

    # ============================================================
    # P5：兜底（不带站字的 2-8 字中文城市/地点对）
    # 增强：
    # 1. 多站时取首末而非前两个（解决经停站问题）
    # 2. 时间范围辅助推断方向（当有时间范围时，站的顺序应与时间顺序一致）
    # ============================================================
    p5_stations = []
    for m in re.finditer(r'(?<![\u4e00-\u9fa5])([\u4e00-\u9fa5]{2,8})(?![\u4e00-\u9fa5])', flat):
        s = _clean_station(m.group(1))
        if _is_valid_station(s):
            p5_stations.append((s, m.start()))
    # 去重保序
    p5_uniq = []; p5_seen = set()
    for s, o in p5_stations:
        if s not in p5_seen: p5_seen.add(s); p5_uniq.append((s, o))
    
    if len(p5_uniq) >= 2:
        # 检测时间范围（如 08:25-10:45）
        time_ranges = re.findall(r'(\d{1,2}[:：]\d{2})\s*[-~—→]\s*(\d{1,2}[:：]\d{2})', flat)
        
        # 判断是否需要反转：基于时间范围位置和站名布局
        need_reverse = False
        if len(time_ranges) > 0:
            start_time, end_time = time_ranges[0]
            start_hh, start_mm = map(int, start_time.split(':'))
            end_hh, end_mm = map(int, end_time.split(':'))
            start_total = start_hh * 60 + start_mm
            end_total = end_hh * 60 + end_mm
            
            if end_total > start_total:
                # 时间范围在文本末尾（通常OCR从上到下扫描，时间在最后表示站名已扫描完毕）
                time_pattern = f"{start_time}-{end_time}"
                time_pos = flat.find(time_pattern)
                if time_pos >= 0:
                    time_end_pos = time_pos + len(time_pattern)
                    # 如果时间范围后只有空白/换行/无内容，说明时间在最后
                    remaining = flat[time_end_pos:].strip()
                    if len(remaining) < 10:
                        # 时间在最后 → OCR从上到下扫描完成
                        # 如果有2个站且站之间有换行（跨行分布），可能需要反转
                        if len(p5_uniq) == 2:
                            first_station = p5_uniq[0][0]
                            second_station = p5_uniq[1][0]
                            # 检查两站是否在不同行
                            first_line = None
                            second_line = None
                            for i, line in enumerate(norm_lines):
                                if first_station in line:
                                    first_line = i
                                if second_station in line:
                                    second_line = i
                            # 如果两站在不同行且时间在最后
                            # 真实火车票：车次在上 → 出发站 → 到达站 → 时间在最后（从上到下）
                            # 但OCR扫描顺序可能错误，所以按行号顺序取首末站（第一行=出发，最后一行=到达）
                            if first_line is not None and second_line is not None and first_line != second_line:
                                # 按行号排序，第一行的站=出发，最后一行的站=到达
                                sorted_by_line = sorted([(first_line, first_station), (second_line, second_station)], key=lambda x: x[0])
                                dep_by_line, arr_by_line = sorted_by_line[0][1], sorted_by_line[-1][1]
                                res_by_line = _mk(dep_by_line, arr_by_line)
                                if res_by_line:
                                    return res_by_line
        
        layout = _detect_layout_direction()
        
        if len(p5_uniq) == 2:
            # 2站情况：尝试用"开"和"到"关键词辅助判断
            first_station, second_station = p5_uniq[0][0], p5_uniq[1][0]
            
            # 检查附近是否有"开"或"到"
            first_pos = flat.find(first_station)
            second_pos = flat.find(second_station)
            
            # 在两站附近搜索"开"和"到"
            search_radius = 30
            before_first = flat[max(0, first_pos - search_radius):first_pos]
            between = flat[first_pos + len(first_station):second_pos]
            after_second = flat[second_pos + len(second_station):min(len(flat), second_pos + len(second_station) + search_radius)]
            
            has_kai = ('开' in before_first) or ('开' in between) or ('开' in after_second)
            has_dao = ('到' in before_first) or ('到' in between) or ('到' in after_second)
            
            if has_kai and not has_dao:
                # 只有"开"在附近，第一站=出发
                res = _mk(first_station, second_station)
                if res: return res
            elif has_dao and not has_kai:
                # 只有"到"在附近，第二站=到达（即第一站=出发）
                res = _mk(first_station, second_station)
                if res: return res
            elif has_kai and has_dao:
                # 两者都有，检查位置
                kai_pos = flat.find('开')
                dao_pos = flat.find('到')
                if kai_pos < dao_pos:
                    res = _mk(first_station, second_station)
                else:
                    res = _mk(second_station, first_station)
                if res: return res
            else:
                # 无"开"和"到"，默认按 OCR 从左到右扫描顺序：左边=出发，右边=到达
                # 仅当有明确的反转信号（标签方向指示）时才翻转
                res = _mk(first_station, second_station)
                if res: return res
        
        if layout is False or need_reverse:
            # 反转
            if len(p5_uniq) > 2:
                res = _mk(p5_uniq[-1][0], p5_uniq[0][0])
            else:
                res = _mk(p5_uniq[1][0], p5_uniq[0][0])
            if res: return res
        else:
            # 正常或无标签：多站取首末，2站取前两个
            if len(p5_uniq) > 2:
                res = _mk(p5_uniq[0][0], p5_uniq[-1][0])
            else:
                res = _mk(p5_uniq[0][0], p5_uniq[1][0])
            if res: return res

    # ============================================================
    # P6：最后兜底 - 使用 P2 缓存的多站候选（低置信度，仅当所有高层策略失败时）
    # ============================================================
    if p2_fallback:
        return p2_fallback

    return (None, None)


def extract_train_flight(text: str) -> Optional[str]:
    train_match = re.search(r'([GCDKTZ]\d{1,5})', text)
    if train_match:
        return train_match.group(1)
    flight_match = re.search(r'([A-Z]{2}\d{1,4})', text)
    if flight_match:
        return flight_match.group(1)
    return None


CHINESE_SURNAMES = {
    '王', '李', '张', '刘', '陈', '杨', '黄', '赵', '周', '吴',
    '徐', '孙', '马', '朱', '胡', '郭', '何', '高', '林', '罗',
    '郑', '梁', '谢', '宋', '唐', '许', '韩', '冯', '邓', '曹',
    '彭', '曾', '肖', '田', '董', '潘', '袁', '于', '蒋', '蔡',
    '余', '杜', '叶', '程', '苏', '魏', '吕', '丁', '任', '沈',
    '姚', '卢', '姜', '崔', '钟', '谭', '陆', '汪', '范', '金',
    '石', '廖', '贾', '夏', '韦', '付', '方', '白', '邹', '孟',
    '熊', '秦', '邱', '江', '尹', '薛', '闫', '段', '雷', '侯',
    '龙', '史', '陶', '黎', '贺', '顾', '毛', '郝', '龚', '邵',
    '万', '钱', '严', '覃', '武', '戴', '莫', '孔', '向', '汤',
    '温', '康', '施', '文', '牛', '樊', '葛', '邢', '安', '齐',
    '易', '乔', '伍', '庞', '颜', '倪', '庄', '聂', '章', '鲁',
}

TICKET_INVALID_WORDS = {
    '站', '市', '省', '区', '县', '镇', '乡', '路', '街', '号', '楼',
    '票价', '日期', '开票', '金额', '车次', '时间', '座位', '检票',
    '二等座', '一等座', '硬座', '硬卧', '软卧', '商务座', '特等座',
    '高级软卧', '软座', '无座', '车厢', '检票口', '候车室', '座位号',
    '折扣', '优惠', '车票', '火车票', '动车票',
    '城际票', '电子客票', '票号', '编号', '订单号', '流水号',
    '出发', '到达', '开车', '当天', '次日', '候车', '始发', '终到',
    '合计', '总计', '应收', '实收', '付款', '支付', '现金', '微信',
    '支付宝', '银行卡', '卡号', '身份', '身份证',
    '元', '角', '分', '整', '零', '壹', '贰', '叁', '肆', '伍',
    '陆', '柒', '捌', '玖', '拾', '佰', '仟', '圆', '万', '亿',
    '三', '四', '五', '六', '七', '八', '九', '十', '百', '千',
}

STATION_WORDS = {
    '北京', '上海', '天津', '重庆', '南京', '杭州', '广州', '深圳',
    '武汉', '成都', '西安', '郑州', '长沙', '合肥', '南昌', '济南',
    '青岛', '大连', '沈阳', '长春', '哈尔滨', '昆明', '贵阳', '兰州',
    '南宁', '福州', '厦门', '海口', '石家庄', '太原', '苏州', '无锡',
    '常州', '徐州', '宁波', '温州', '绍兴', '嘉兴', '金华', '义乌',
    '珠海', '佛山', '东莞', '惠州', '中山', '江门', '湛江', '茂名',
    '桂林', '柳州', '北海', '三亚', '洛阳', '开封', '南阳', '信阳',
    '宜昌', '襄阳', '荆州', '岳阳', '株洲', '湘潭', '衡阳', '邵阳',
    '九江', '赣州', '景德镇', '芜湖', '安庆', '蚌埠', '淮南', '淮北',
    '邯郸', '沧州', '保定', '唐山', '秦皇岛', '张家口', '承德', '邢台',
    '廊坊', '德州', '泰安', '曲阜', '枣庄', '菏泽', '临沂', '潍坊',
    '淄博', '烟台', '威海', '日照', '东营', '滨州', '聊城', '济宁',
    '南京南', '北京西', '北京南', '上海虹桥', '广州南', '深圳北',
    '杭州东', '武汉站', '郑州东', '西安北', '成都东', '重庆北',
    '邯郸东', '沧州西', '德州东', '保定东', '石家庄站', '邢台东',
    '安阳东', '鹤壁东', '新乡东', '许昌东', '漯河西', '驻马店西',
    '信阳东', '孝感北', '宿州东', '徐州东', '滁州', '定远', '全椒',
    '长沙南', '贵阳北', '昆明南', '南宁东', '福州南', '厦门北',
    '合肥南', '南昌西', '济南西', '青岛北', '天津西', '天津南',
    '沈阳北', '大连北', '哈尔滨西', '长春西', '呼和浩特东',
    '太原南', '兰州西', '银川站', '西宁站', '乌鲁木齐站',
}


def _is_valid_person_name(name: str) -> bool:
    if len(name) < 2 or len(name) > 4:
        return False
    if not all('\u4e00' <= ch <= '\u9fff' for ch in name):
        return False
    if name[0] not in CHINESE_SURNAMES:
        return False
    for word in TICKET_INVALID_WORDS:
        if word in name:
            return False
    for word in STATION_WORDS:
        if word in name:
            return False
    return True


def extract_passenger(text: str) -> Optional[str]:
    """从OCR文本中提取乘车人姓名。

    策略（优先级从高到低）：
    1. 同行含"乘车人"/"旅客"/"购票人"关键字，取同行或下一行的中文名
    2. 身份证脱敏号码（1101****1234）同行或相邻行的2-4汉字名
    3. 完整身份证号相邻的2-4汉字名
    4. 座位类别后跟随的中文名
    所有候选用 _is_valid_person_name 校验姓氏+非地名
    """
    lines = [l.strip() for l in text.split('\n') if l.strip()]

    # ---- 策略1：关键字同行或下一行 ----
    name_kw = re.compile(r'(?:乘车人|旅客|购票人)')
    for i, line in enumerate(lines):
        if name_kw.search(line):
            # 同行后半部分
            after = name_kw.sub('', line).strip().lstrip('：: ')
            m = re.search(r'[\u4e00-\u9fa5]{2,4}', after)
            if m and _is_valid_person_name(m.group()):
                return m.group()
            # 下一行
            if i + 1 < len(lines):
                m2 = re.match(r'^([\u4e00-\u9fa5]{2,4})$', lines[i + 1])
                if m2 and _is_valid_person_name(m2.group(1)):
                    return m2.group(1)
                m3 = re.search(r'[\u4e00-\u9fa5]{2,4}', lines[i + 1])
                if m3 and _is_valid_person_name(m3.group()):
                    return m3.group()

    # ---- 策略2：脱敏身份证号同行或相邻行（最常见：火车票格式） ----
    # 百度OCR火车票典型行：  "王小明" 和  "1101****1234" 可能同行或相邻
    masked_id = re.compile(r'\d{4}\*{4,6}\d{3,4}')
    for i, line in enumerate(lines):
        if masked_id.search(line):
            # 同行中文名
            rest = masked_id.sub('', line).strip()
            m = re.search(r'[\u4e00-\u9fa5]{2,4}', rest)
            if m and _is_valid_person_name(m.group()):
                return m.group()
            # 相邻行中文名（上行或下行）
            for j in [i - 1, i + 1]:
                if 0 <= j < len(lines):
                    m2 = re.match(r'^([\u4e00-\u9fa5]{2,4})$', lines[j])
                    if m2 and _is_valid_person_name(m2.group(1)):
                        return m2.group(1)
                    m3 = re.search(r'[\u4e00-\u9fa5]{2,4}', lines[j])
                    if m3 and _is_valid_person_name(m3.group()):
                        return m3.group()

    # ---- 策略3：完整身份证号相邻行 ----
    full_id = re.compile(r'\d{17}[\dXx]|\d{18}')
    for i, line in enumerate(lines):
        if full_id.search(line):
            rest = full_id.sub('', line).strip()
            m = re.search(r'[\u4e00-\u9fa5]{2,4}', rest)
            if m and _is_valid_person_name(m.group()):
                return m.group()
            for j in [i - 1, i + 1]:
                if 0 <= j < len(lines):
                    m2 = re.match(r'^([\u4e00-\u9fa5]{2,4})$', lines[j])
                    if m2 and _is_valid_person_name(m2.group(1)):
                        return m2.group(1)

    # ---- 策略4：座位类别后的名字 ----
    seat_pat = re.compile(r'(?:二等座|一等座|硬座|硬卧|软卧|商务座|特等座)\s*([\u4e00-\u9fa5]{2,4})')
    for line in lines:
        m = seat_pat.search(line)
        if m and _is_valid_person_name(m.group(1)):
            return m.group(1)

    return None


def extract_location_from_text(text: str) -> Optional[str]:
    lines = text.split('\n')
    for line in lines:
        line = line.strip()
        if any(bad in line for bad in BAD_TOKENS):
            continue
        if any(kw in line for kw in ["酒店", "宾馆", "旅馆", "饭店", "餐厅"]):
            name = re.sub(r'^[^\u4e00-\u9fa5]*', '', line)
            name = re.sub(r'[^\u4e00-\u9fa5]*$', '', name)
            if len(name) >= 2:
                return name
    return None


def identify_ticket_type(text: str) -> Tuple[str, str]:
    """识别票据类型和费用类别
    
    仅使用记忆库进行匹配，记忆库已包含系统默认关键词
    """
    # 使用记忆库匹配
    matched_keyword, matched_category, matched_bill_type = match_memory_keyword(text)
    if matched_keyword and matched_category:
        # 如果记忆库中有指定票据类型，直接使用
        if matched_bill_type:
            return matched_bill_type, matched_category
        
        # 否则根据分类和关键词推断票据类型
        # 高铁和动车统一归为火车票
        if matched_category == "交通费":
            if matched_keyword in ("车次", "中国铁路", "电子客票号", "铁路电子客票", "火车票", "铁路",
                                   "高铁", "G次", "动车", "城际", "C字头", "D字头", "复兴号", "和谐号",
                                   "硬座", "硬卧", "软卧", "二等座", "一等座", "商务座", "特等座",
                                   "无座", "站票", "软座", "直达", "快速", "特快", "普速",
                                   "K字头", "T字头", "Z字头"):
                return "火车票", "交通费"
        return "", matched_category
    
    # 默认分类
    return "", "零星采购"


def find_duplicate_pairs(tickets: list) -> list:
    """检测本次报销中的疑似重复票据对，返回 [(idx_a, idx_b, reason, level), ...]
    
    level: "certain" (文件MD5相同) 或 "suspected" (OCR内容字段匹配)
    reason: 人类可读的重复原因描述
    """
    pairs = []
    n = len(tickets)
    # 只检查已确认的票据，排除附件（附件不计金额，不应参与重复检测）
    confirmed_indices = [i for i in range(n)
                         if tickets[i].get("confirmed") and not tickets[i].get("is_attachment")]
    
    # 预计算文件MD5（同一文件只读一次）
    md5_cache = {}
    for i in confirmed_indices:
        fp = tickets[i].get("file_path", "")
        if fp and os.path.isfile(fp):
            try:
                with open(fp, "rb") as f:
                    md5_cache[i] = hashlib.md5(f.read()).hexdigest()
            except:
                md5_cache[i] = ""
    
    for idx_a, ai in enumerate(confirmed_indices):
        for bi in confirmed_indices[idx_a+1:]:
            ta, tb = tickets[ai], tickets[bi]
            
            # 确定重复：文件MD5相同（同一文件被选了两次）
            md5_a = md5_cache.get(ai, "")
            md5_b = md5_cache.get(bi, "")
            if md5_a and md5_b and md5_a == md5_b:
                pairs.append((ai, bi, "文件完全相同", "certain"))
                continue
            
            # 疑似重复：票据类型+金额+日期完全一致
            type_match = ta.get("ticket_type", "") == tb.get("ticket_type", "") and ta.get("ticket_type", "") != ""
            amount_match = abs(ta.get("amount", 0) - tb.get("amount", 0)) < 0.01
            date_match = ta.get("date", "") == tb.get("date", "") and ta.get("date", "") != ""
            
            if not (type_match and amount_match and date_match):
                continue
            
            # 交通票：额外检查出发地+到达地
            transit_types = {"飞机票", "火车票", "汽车票"}
            if ta.get("ticket_type", "") in transit_types:
                dep_match = ta.get("departure", "") == tb.get("departure", "")
                dst_match = ta.get("destination", "") == tb.get("destination", "")
                if dep_match and dst_match:
                    reason = f"{ta['ticket_type']} ¥{ta['amount']} {ta['date']} {ta.get('departure','')}→{ta.get('destination','')}"
                    pairs.append((ai, bi, reason, "suspected"))
                elif dep_match or dst_match:
                    # 部分路线匹配，仍然疑似（OCR可能漏识别）
                    reason = f"{ta['ticket_type']} ¥{ta['amount']} {ta['date']} 路线部分匹配"
                    pairs.append((ai, bi, reason, "suspected"))
            else:
                reason = f"{ta['ticket_type']} ¥{ta['amount']} {ta['date']}"
                pairs.append((ai, bi, reason, "suspected"))
    
    return pairs


def process_single_file(file_path: str, config: Dict, log_callback) -> Optional[Dict]:
    ext = os.path.splitext(file_path)[1].lower()
    text = ""
    ocr_used = False

    _SUPPORTED_IMG = {'.png', '.jpg', '.jpeg', '.bmp', '.tiff', '.tif', '.webp'}

    if ext == '.pdf':
        force_ocr = bool(config.get('force_ocr', True))
        # ocr_used 判定：
        #   force_ocr=True → 无论如何主流程都走 OCR 管线（即使最后回退内嵌文本），标记为 ocr_used
        #   force_ocr=False → 只有当"内嵌文本字符数 < 40（不足以可靠解析）"时，才回退走 OCR
        if force_ocr:
            ocr_used = True
            log_callback(f"[OCR] PDF（force_ocr=True）启动多页多预处理模式识别...")
        else:
            embed_text, embed_len = extract_pdf_text(file_path)
            if embed_text and embed_len >= 40:
                log_callback(f"[OCR] PDF内嵌文本充足（字符数≈{embed_len}），直接使用（force_ocr=False）")
                ocr_used = False
            else:
                log_callback(f"[OCR] PDF内嵌文本不足（字符数≈{embed_len}），回退OCR（force_ocr=False）")
                ocr_used = True
        text = extract_text_from_file(file_path, config=config, log_callback=log_callback, force_ocr=force_ocr) or ""
    elif ext in _SUPPORTED_IMG:
        ocr_used = True
        log_callback(f"[OCR] 图片文件启动多预处理模式识别...")
        text = extract_text_from_file(file_path, config=config, log_callback=log_callback) or ""
    else:
        text = ""
        ocr_used = False

    if not text:
        log_callback(f"警告: {os.path.basename(file_path)} 无法提取文本")

    vehicle_usage_mode = bool(config.get('vehicle_usage_mode', False))
    if vehicle_usage_mode:
        # 车辆使用费模式：不对票据进行智能分类，统一归为交通费/其他
        ticket_type = "其他"
        cost_category = "交通费"
        log_callback(f"[车辆使用费模式] 统一归为交通费/其他: {os.path.basename(file_path)}")
    else:
        ticket_type, cost_category = identify_ticket_type(text)
    date = extract_date(text)
    amount = extract_amount(text, ticket_type, ocr_used=ocr_used)
    location = extract_location_from_text(text) if ticket_type in ["住宿票", "餐饮票", "香烟", "酒水", "茶叶"] else None

    log_callback(f"[调试] 类型={ticket_type}, OCR文本前300字: {repr(text[:300]) if text else '(空)'}")

    if ticket_type == "住宿票":
        departure = ""
        destination = location or ""
        train_flight = ""
        passenger = ""
    elif ticket_type == "火车票":
        departure, destination = extract_route(text)
        train_flight = extract_train_flight(text)
        passenger = extract_passenger(text)
    else:
        departure = ""
        destination = ""
        train_flight = ""
        passenger = ""

    # 从文件名提取默认名称（不含扩展名）
    default_name = os.path.splitext(os.path.basename(file_path))[0]
    # 名称规则：车辆使用费模式、交通费、住宿费强制为空，其他保留文件名
    if vehicle_usage_mode or cost_category in ("交通费", "住宿费"):
        default_name = ""

    info = {
        "file_path": file_path,
        "original_filename": os.path.basename(file_path),
        "ticket_type": ticket_type,
        "cost_category": cost_category,
        "ticket_desc": default_name,  # 名称默认为文件名（用户可编辑）
        "date": date or "",
        "amount": amount,
        "departure": departure,
        "destination": destination,
        "train_flight": train_flight,
        "passenger": passenger,
        "location": location or "",
        "text": text,
        "ocr_used": ocr_used,
        "is_duplicate": False,
        "skipped": False,
        "duplicate_of": "",  # 重复时记录与哪个文件重复
        "is_attachment": False,  # 附件标记：有金额但不计入报销金额，仅做合并
        "notes": "",
        "confirmed": False,
        "renamed_filename": "",
    }
    return info


def scan_folder(folder_path: str, config: Dict, log_callback) -> List[str]:
    """递归扫描文件夹及其所有子文件夹中的票据文件"""
    files = []
    for root, dirs, filenames in os.walk(folder_path):
        # 跳过输出目录
        dirs[:] = [d for d in dirs if d != EXCLUDED_DIR]
        for f in filenames:
            ext = os.path.splitext(f)[1].lower()
            if ext in SUPPORTED_EXTENSIONS:
                files.append(os.path.join(root, f))
    return files


def generate_temp_filename(ticket_info: Dict) -> str:
    """生成临时重命名文件名
    
    命名规则：
    1. 已确认的火车票：费用类别_日期_名称_出发地-目的地_金额元[-附件].扩展名
    2. 已确认的其他票据：费用类别_日期_名称_金额元[-附件].扩展名
    3. 附件文件：费用类别_名称-附件.扩展名（不含日期和金额）
    4. 跳过文件：费用类别_名称-跳过.扩展名（不含日期和金额）
    """
    # 获取名称字段内容（如果为空则使用默认值）
    name = ticket_info.get("ticket_desc", "") or "未命名"
    
    # 是否为附件或跳过
    is_attachment = ticket_info.get("is_attachment", False)
    is_skipped = ticket_info.get("skipped", False)
    
    # 附件或跳过的文件：简化命名，不含日期和金额
    if is_attachment:
        new_name = f"{ticket_info['cost_category']}_{name}-附件{os.path.splitext(ticket_info['original_filename'])[1]}"
        new_name = re.sub(r'[<>:"/\\|?*]', '_', new_name)
        return new_name
    
    if is_skipped:
        new_name = f"{ticket_info['cost_category']}_{name}-跳过{os.path.splitext(ticket_info['original_filename'])[1]}"
        new_name = re.sub(r'[<>:"/\\|?*]', '_', new_name)
        return new_name
    
    # 已确认的文件：完整命名
    date_str = ticket_info["date"].replace("-", "") if ticket_info["date"] != "未知日期" else "00000000"
    amount_str = f"{ticket_info['amount']:.2f}"
    
    # 只有火车票才需要路线
    ticket_type = ticket_info.get("ticket_type", "")
    if ticket_type == "火车票":
        route = f"_{ticket_info['departure']}-{ticket_info['destination']}"
    else:
        route = ""

    # 新文件名格式
    new_name = f"{ticket_info['cost_category']}_{date_str}_{name}{route}_{amount_str}元{os.path.splitext(ticket_info['original_filename'])[1]}"
    new_name = re.sub(r'[<>:"/\\|?*]', '_', new_name)
    return new_name


class ToolTip:
    """鼠标悬停提示组件"""
    def __init__(self, widget, text):
        self.widget = widget
        self.text = text
        self.tip_window = None
        self.widget.bind("<Enter>", self.show_tip)
        self.widget.bind("<Leave>", self.hide_tip)

    def show_tip(self, event=None):
        if self.tip_window:
            return
        x = event.x_root + 20
        y = event.y_root + 20
        # 防止超出屏幕右侧，自动换行
        screen_w = self.widget.winfo_screenwidth()
        max_width = max(150, screen_w - x - 20)
        self.tip_window = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        label = tk.Label(tw, text=self.text, justify=tk.LEFT,
                         bg="#ffffe0", relief=tk.SOLID, borderwidth=1,
                         font=('Microsoft YaHei UI', 9),
                         wraplength=max_width)
        label.pack(ipadx=5, ipady=3)

    def hide_tip(self, event=None):
        if self.tip_window:
            self.tip_window.destroy()
            self.tip_window = None


class TicketConfirmDialog:
    # 类变量：记住上一个窗口是否最大化，以及窗口位置/大小
    _last_maximized = True  # 默认第一次显示时最大化
    _last_geometry = None

    def __init__(self, parent, ticket_info: Dict, image_data: bytes = None,
                 current_index: int = 0, total_count: int = 0):
        self.result = None
        self.ticket_info = ticket_info.copy()
        self.image_data = image_data
        self.current_index = current_index
        self.total_count = total_count
        # is_attachment 由 attach() 按钮直接设置，无需 BooleanVar
        
        # 保存原始分类，用于判断用户是否修改了分类
        self.ticket_info["original_cost_category"] = ticket_info.get("cost_category", "")
        
        # 先创建窗口但不显示，减少闪动
        self.top = tk.Toplevel(parent)
        self.top.withdraw()  # 先隐藏
        self.top.title(f"确认票据 [{ticket_info.get('cost_category', '')}] - {ticket_info['original_filename']}")
        self.top.minsize(800, 560)
        self.top.resizable(True, True)
        self.top.protocol("WM_DELETE_WINDOW", self.stop_early)

        # 设置默认位置
        if TicketConfirmDialog._last_geometry:
            self.top.geometry(TicketConfirmDialog._last_geometry)
        else:
            self.top.geometry("960x680+40+40")

        self.create_widgets()

        # 所有控件创建完毕后再显示窗口
        self.top.deiconify()
        
        # 更新窗口状态，确保最大化设置生效
        self.top.update_idletasks()
        
        # 如果上一个窗口是最大化的，这个也最大化
        if TicketConfirmDialog._last_maximized:
            self.top.state('zoomed')
        
        # 确保最大化状态已生效后再绑定监听事件
        self.top.update_idletasks()
        self.top.bind("<Configure>", self._on_window_configure)
        
        self.top.lift()
        self.top.focus_force()

    def create_widgets(self):
        # 统一配色与主窗口一致
        self.bg_main = '#f5f6f8'
        self.bg_card = '#ffffff'
        self.primary = '#1677ff'
        self.top.configure(bg=self.bg_main)

        # 配置 ttk 样式，使所有 ttk 控件背景色与主窗口一致
        style = ttk.Style()
        style.configure('Dialog.TFrame', background=self.bg_main)
        style.configure('Dialog.TLabel', background=self.bg_main)
        style.configure('Dialog.TLabelframe', background=self.bg_main)
        style.configure('Dialog.TLabelframe.Label', background=self.bg_main, foreground=self.primary)
        style.configure('Dialog.TButton', padding=4)

        main_frame = ttk.Frame(self.top, padding="15", style='Dialog.TFrame')
        main_frame.pack(fill=tk.BOTH, expand=True)
        main_frame.columnconfigure(0, weight=1)  # 左侧自动撑满
        main_frame.columnconfigure(1, weight=0)  # 右侧固定宽度
        main_frame.rowconfigure(0, weight=1)

        # === 左侧：票据信息 + 预览 ===
        left_frame = ttk.Frame(main_frame, style='Dialog.TFrame')
        left_frame.grid(row=0, column=0, sticky='nsew', padx=(0, 10))

        info_frame = ttk.LabelFrame(left_frame, text="票据信息", padding="10", style='Dialog.TLabelframe')
        info_frame.pack(fill=tk.X, pady=(0, 10))

        # 计数显示
        if self.total_count > 0:
            count_text = f"  {self.current_index + 1} / {self.total_count}"
            ttk.Label(info_frame, text=count_text, font=('Arial', 11, 'bold'),
                      foreground=self.primary, style='Dialog.TLabel').grid(
                row=0, column=0, sticky='w', columnspan=3)
            row_offset = 1
        else:
            row_offset = 0

        ttk.Label(info_frame, text="原始文件:", font=('Arial', 9, 'bold'), style='Dialog.TLabel').grid(row=row_offset, column=0, sticky='w')
        ttk.Label(info_frame, text=self.ticket_info['original_filename'], wraplength=600, style='Dialog.TLabel').grid(row=row_offset, column=1, sticky='w', columnspan=2)

        ttk.Label(info_frame, text="预重命名:", font=('Arial', 9, 'bold'), style='Dialog.TLabel').grid(row=row_offset+1, column=0, sticky='w', pady=(8, 0))
        temp_name = generate_temp_filename(self.ticket_info)
        ttk.Label(info_frame, text=temp_name, foreground='blue', wraplength=600, style='Dialog.TLabel').grid(row=row_offset+1, column=1, sticky='w', columnspan=2, pady=(8, 0))

        preview_frame = ttk.LabelFrame(left_frame, text="票据预览（Ctrl+滚轮缩放）", padding="10", style='Dialog.TLabelframe')
        preview_frame.pack(fill=tk.BOTH, expand=True)

        if self.image_data:
            try:
                self._orig_img = Image.open(io.BytesIO(self.image_data))
                self._zoom_level = 1.0  # 1.0 = 适配预览区域

                # 默认缩放适配预览区域，显示全部
                max_width, max_height = 750, 800
                fit_img = self._orig_img.copy()
                fit_img.thumbnail((max_width, max_height), Image.Resampling.LANCZOS)
                self._base_ratio = fit_img.width / self._orig_img.width
                self.photo = ImageTk.PhotoImage(fit_img)

                # Canvas 显示图片，无滚动条，放大后靠拖拽平移
                self.preview_canvas = tk.Canvas(preview_frame, bg=self.bg_main,
                                                scrollregion=(0, 0, fit_img.width, fit_img.height))
                self.preview_canvas.pack(fill=tk.BOTH, expand=True)
                self._img_id = self.preview_canvas.create_image(0, 0, anchor='nw', image=self.photo)

                # 绑定鼠标事件：Ctrl+滚轮缩放 + 拖拽平移
                self._bind_preview_events(self.preview_canvas)
            except Exception as e:
                ttk.Label(preview_frame, text=f"图片加载失败: {e}").pack()
        else:
            ttk.Label(preview_frame, text="(无可用预览)").pack()

        # === 右侧：编辑信息（固定宽度，与按钮行宽度一致） ===
        right_frame = ttk.LabelFrame(main_frame, text="编辑信息", padding="10", style='Dialog.TLabelframe')
        right_frame.grid(row=0, column=1, sticky='nsew')

        fields = [
            ("费用类别：", "cost_category"),
            ("票据类型：", "ticket_type"),
            ("名称：", "ticket_desc"),   # 可编辑文本框
            ("日期：", "date"),
            ("金额（元）：", "amount"),
            ("出发地：", "departure"),
            ("目的地：", "destination"),
            ("车次：", "train_flight"),
            ("乘车人：", "passenger"),
            ("备注：", "notes"),
        ]

        self.entries = {}
        cost_cat = self.ticket_info.get("cost_category", "")
        ticket_type_val = self.ticket_info.get("ticket_type", "")
        # 根据票据类型决定哪些字段需要置空
        # 出发地：仅火车票非空
        # 目的地：火车票、住宿票非空
        # 车次：仅火车票非空
        # 乘车人：仅火车票非空
        _tt = ticket_type_val
        blank_field_map = {
            "departure": _tt != "火车票",
            "destination": _tt not in ("火车票", "住宿票"),
            "train_flight": _tt != "火车票",
            "passenger": _tt != "火车票",
        }
        # 需要清空X按钮的字段（日期以下的可编辑字段，不含日期）
        clearable_keys = {"amount", "departure", "destination", "train_flight", "passenger", "notes", "ticket_desc"}
        for i, (label_text, key) in enumerate(fields):
            ttk.Label(right_frame, text=label_text, width=10, font=('Arial', 11), style='Dialog.TLabel').grid(row=i, column=0, sticky='w', pady=3)

            if key == "cost_category":
                entry = ttk.Combobox(right_frame, values=COST_CATEGORIES, width=12, font=('Arial', 11), state='readonly')
                entry.grid(row=i, column=1, sticky='ew', pady=3, columnspan=2)
                entry.set(str(self.ticket_info.get(key, "交通费")))
                entry.bind('<<ComboboxSelected>>', self._on_cost_category_changed)
                self.entries[key] = entry

            elif key == "ticket_type":
                # 票据类型下拉框，跟随费用类别变化
                ticket_values = COST_TICKET_TYPES.get(cost_cat, [])
                entry = ttk.Combobox(right_frame, values=ticket_values, width=18, font=('Arial', 11), state='readonly')
                entry.grid(row=i, column=1, sticky='ew', pady=3, columnspan=2)
                if ticket_values:
                    # 如果费用类别只有一个票据类型选项（如住宿费→住宿票），自动设置
                    if len(ticket_values) == 1:
                        entry.set(ticket_values[0])
                    else:
                        entry.set(str(self.ticket_info.get(key, ticket_values[0])))
                else:
                    entry.set("")
                    entry.config(state='disabled')
                entry.bind('<<ComboboxSelected>>', lambda e: self._clear_fields_by_ticket_type(entry.get()))
                self.entries[key] = entry

            elif key == "ticket_desc":
                # 名称：可编辑文本框
                # 交通费、住宿费默认留空（用户通常不需要额外描述）
                if cost_cat in ("交通费", "住宿费"):
                    default_desc = ""
                else:
                    default_desc = str(self.ticket_info.get(key, ""))
                desc_frame = ttk.Frame(right_frame, style='Dialog.TFrame')
                desc_frame.grid(row=i, column=1, sticky='ew', pady=3, columnspan=2)
                desc_frame.columnconfigure(0, weight=1)

                entry = ttk.Entry(desc_frame, width=10, font=('Arial', 11))
                entry.grid(row=0, column=0, sticky='ew')
                entry.insert(0, default_desc)
                self.entries[key] = entry

                clear_btn = ttk.Button(desc_frame, text="✕", width=3,
                                       command=lambda e=entry: e.delete(0, tk.END))
                clear_btn.grid(row=0, column=1, padx=(2, 0))

            elif key == "date":
                # 日期：输入框 + 日历按钮（无X），纯 tkinter 实现
                date_frame = ttk.Frame(right_frame, style='Dialog.TFrame')
                date_frame.grid(row=i, column=1, sticky='ew', pady=3, columnspan=2)
                date_frame.columnconfigure(0, weight=1)

                entry = ttk.Entry(date_frame, width=10, font=('Arial', 11))
                entry.grid(row=0, column=0, sticky='ew')
                entry.insert(0, str(self.ticket_info.get(key, "")))
                self.entries[key] = entry

                cal_btn = ttk.Button(date_frame, text="📅", width=3,
                                     command=lambda e=entry: self.show_calendar(e))
                cal_btn.grid(row=0, column=1, padx=(2, 0))

            elif key == "notes":
                # 备注：Text 控件 + 清空按钮
                note_frame = ttk.Frame(right_frame, style='Dialog.TFrame')
                note_frame.grid(row=i, column=1, sticky='ew', pady=3, columnspan=2)
                note_frame.columnconfigure(0, weight=1)

                entry = tk.Text(note_frame, height=3, width=12, font=('Arial', 11))
                entry.grid(row=0, column=0, sticky='nsew')
                entry.insert('1.0', self.ticket_info.get(key, ""))
                self.entries[key] = entry

                clear_btn = ttk.Button(note_frame, text="✕", width=3,
                                       command=lambda e=entry: e.delete('1.0', tk.END))
                clear_btn.grid(row=0, column=1, padx=(2, 0), sticky='n')

            elif key in clearable_keys:
                # 可编辑字段：输入框 + 清空按钮
                field_frame = ttk.Frame(right_frame, style='Dialog.TFrame')
                field_frame.grid(row=i, column=1, sticky='ew', pady=3, columnspan=2)
                field_frame.columnconfigure(0, weight=1)

                entry = ttk.Entry(field_frame, width=10, font=('Arial', 11))
                entry.grid(row=0, column=0, sticky='ew')
                if key == "amount":
                    val = self.ticket_info.get(key, 0)
                    try:
                        entry.insert(0, f"{float(val):.2f}")
                    except:
                        entry.insert(0, str(val))
                else:
                    if blank_field_map.get(key, False):
                        entry.insert(0, "")
                    else:
                        entry.insert(0, str(self.ticket_info.get(key, "")))
                self.entries[key] = entry

                clear_btn = ttk.Button(field_frame, text="✕", width=3,
                                       command=lambda e=entry: e.delete(0, tk.END))
                clear_btn.grid(row=0, column=1, padx=(2, 0))

            else:
                entry = ttk.Entry(right_frame, width=12, font=('Arial', 11))
                entry.grid(row=i, column=1, sticky='ew', pady=3, columnspan=2)
                entry.insert(0, str(self.ticket_info.get(key, "")))
                self.entries[key] = entry

        btn_frame = ttk.Frame(right_frame, style='Dialog.TFrame')
        btn_frame.grid(row=len(fields), column=0, columnspan=3, pady=(10, 2), sticky='ew')
        for c in range(4):
            btn_frame.columnconfigure(c, weight=1)

        btn_confirm = tk.Button(btn_frame, text="✓ 确认", command=self.confirm, width=6,
                  bg='#1677ff', fg='#ffffff', bd=0, relief='flat', font=('Microsoft YaHei UI', 10, 'bold'),
                  padx=4, pady=3, cursor='hand2')
        btn_confirm.grid(row=0, column=0, sticky='ew', padx=(3, 2))
        
        btn_attach = tk.Button(btn_frame, text="📎 附件", command=self.attach, width=6,
                  bg='#13c2c2', fg='#ffffff', bd=0, relief='flat', font=('Microsoft YaHei UI', 10, 'bold'),
                  padx=4, pady=3, cursor='hand2')
        btn_attach.grid(row=0, column=1, sticky='ew', padx=(2, 2))
        
        btn_skip = tk.Button(btn_frame, text="→ 跳过", command=self.skip, width=6,
                  bg='#fa8c16', fg='#ffffff', bd=0, relief='flat', font=('Microsoft YaHei UI', 10, 'bold'),
                  padx=4, pady=3, cursor='hand2')
        btn_skip.grid(row=0, column=2, sticky='ew', padx=(2, 2))
        
        btn_stop = tk.Button(btn_frame, text="■ 停止", command=self.stop_early, width=6,
                  bg='#ff4d4f', fg='#ffffff', bd=0, relief='flat', font=('Microsoft YaHei UI', 10, 'bold'),
                  padx=4, pady=3, cursor='hand2')
        btn_stop.grid(row=0, column=3, sticky='ew', padx=(2, 3))

        # 底部按钮区域：全部确认 + 清除数值 + 记忆库（3 列等宽，总宽度 = 上面 4 个按钮总宽度）
        bottom_btn_frame = ttk.Frame(right_frame, style='Dialog.TFrame')
        bottom_btn_frame.grid(row=len(fields) + 1, column=0, columnspan=3, pady=(2, 2), sticky='ew')
        bottom_btn_frame.columnconfigure(0, weight=1, uniform='dlgbot')
        bottom_btn_frame.columnconfigure(1, weight=1, uniform='dlgbot')
        bottom_btn_frame.columnconfigure(2, weight=1, uniform='dlgbot')
        
        btn_confirm_all = tk.Button(bottom_btn_frame, text="✓ 全部确认", command=self.confirm_all,
                  bg='#52c41a', fg='#ffffff', bd=0, relief='flat', font=('Microsoft YaHei UI', 10, 'bold'),
                  padx=4, pady=4, cursor='hand2')
        btn_confirm_all.grid(row=0, column=0, sticky='ew', padx=(3, 2))
        
        btn_clear = tk.Button(bottom_btn_frame, text="清除数值", command=self.clear_all_fields,
                  bg='#8c8c8c', fg='#ffffff', bd=0, relief='flat', font=('Microsoft YaHei UI', 10, 'bold'),
                  padx=4, pady=4, cursor='hand2')
        btn_clear.grid(row=0, column=1, sticky='ew', padx=(2, 2))
        
        btn_memory = tk.Button(bottom_btn_frame, text="📚 记忆库", command=self.open_memory_manager,
                  bg='#722ed1', fg='#ffffff', bd=0, relief='flat', font=('Microsoft YaHei UI', 10, 'bold'),
                  padx=4, pady=4, cursor='hand2')
        btn_memory.grid(row=0, column=2, sticky='ew', padx=(2, 3))

        # 按钮说明区域（固定显示在下方）
        desc_text = (
            "按钮说明：\n"
            "确认：计入报销金额，文件合并PDF\n"
            "附件：不计入报销金额，文件合并PDF\n"
            "跳过：不计入报销金额，文件不合并PDF\n"
            "停止：汇总已经确认过的票据\n"
            "全部确认：剩余票据用默认值执行\n"
            "清除数值：清空当前表单日期以下内容\n"
            "记忆库：管理自定义识别关键词"
        )
        desc_label = tk.Label(right_frame, text=desc_text, font=('Microsoft YaHei UI', 9),
                              fg='#666666', bg='#f5f6f8', justify=tk.LEFT)
        desc_label.grid(row=len(fields) + 2, column=0, columnspan=3, pady=(6, 4), sticky='ew', padx=4)

    def clear_all_fields(self):
        """清空日期和金额以下所有可编辑字段（保留日期、金额）"""
        clearable_keys = ["departure", "destination",
                          "train_flight", "passenger", "notes", "ticket_desc"]
        for key in clearable_keys:
            if key in self.entries:
                entry = self.entries[key]
                if key == "notes":
                    entry.delete('1.0', tk.END)
                else:
                    entry.delete(0, tk.END)

    def open_memory_manager(self):
        """打开记忆库管理窗口"""
        MemoryManagerWindow(self.top)

    def _on_cost_category_changed(self, event=None):
        """费用类别变化时，更新票据类型下拉框的可选项"""
        cost_cat = self.entries["cost_category"].get()
        ticket_combo = self.entries.get("ticket_type")
        if not ticket_combo:
            return
        ticket_values = COST_TICKET_TYPES.get(cost_cat, [])
        ticket_combo.config(values=ticket_values)
        if ticket_values:
            ticket_combo.config(state='readonly')
            ticket_combo.set(ticket_values[0])
        else:
            # 办公费/零星采购/其他费 → 票据类别为空且不可编辑
            ticket_combo.set("")
            ticket_combo.config(state='disabled')
        # 清空需要置空的字段
        self._clear_fields_by_ticket_type(ticket_combo.get() if ticket_combo else "")
        # 名称：交通费、住宿费强制为空
        if cost_cat in ("交通费", "住宿费"):
            desc_entry = self.entries.get("ticket_desc")
            if desc_entry:
                desc_entry.delete(0, tk.END)

    def _clear_fields_by_ticket_type(self, ticket_type):
        """根据票据类型清空对应字段：
        出发地仅火车票非空，目的地火车票/住宿票非空，车次/乘车人仅火车票非空
        """
        rules = {
            "departure": ticket_type != "火车票",
            "destination": ticket_type not in ("火车票", "住宿票"),
            "train_flight": ticket_type != "火车票",
            "passenger": ticket_type != "火车票",
        }
        for key, should_clear in rules.items():
            if should_clear:
                entry = self.entries.get(key)
                if entry:
                    entry.delete(0, tk.END)

    def show_calendar(self, entry_widget):
        """增强版日历弹窗（委托给模块级函数）"""
        show_calendar_popup(self.top, entry_widget)

    def _read_fields(self):
        """从表单读取用户填写的字段到 ticket_info"""
        for key, entry in self.entries.items():
            if key == "notes":
                self.ticket_info[key] = entry.get('1.0', tk.END).strip()
            elif key == "amount":
                try:
                    self.ticket_info[key] = float(entry.get().strip())
                except:
                    self.ticket_info[key] = 0.0
            else:
                self.ticket_info[key] = entry.get().strip()
        # 办公费/其他费 无票据类型时自动填写费用类别，零星采购保持为空
        cost_cat = self.ticket_info.get("cost_category", "")
        if cost_cat in ("办公费", "其他费") and not self.ticket_info.get("ticket_type"):
            self.ticket_info["ticket_type"] = cost_cat

    def confirm(self):
        """确认：计入金额，PDF合并"""
        self._read_fields()
        
        # 验证日期和金额
        date = self.ticket_info.get("date", "").strip()
        amount = self.ticket_info.get("amount", "")
        
        if not date:
            messagebox.showerror("错误", "日期不能为空，请填写日期后再确认！", parent=self.top)
            return
        
        if not amount or float(amount) <= 0:
            messagebox.showerror("错误", "金额不能为空且必须大于0，请填写正确金额后再确认！", parent=self.top)
            return
        
        self.ticket_info["is_attachment"] = False
        self.ticket_info["skipped"] = False
        self.ticket_info["confirmed"] = True
        
        self.result = self.ticket_info
        self.top.destroy()

    def _ask_add_to_memory(self, new_category: str):
        """询问用户是否将当前票据添加到记忆库"""
        ocr_text = self.ticket_info.get("text", "")  # 使用"text"字段（process_single_file中保存）
        # 尝试从OCR文本中提取可能的关键词
        suggested_keyword = self._extract_suggested_keyword(ocr_text)
        
        dialog = AddKeywordDialog(
            self.top,
            ocr_text=ocr_text,
            suggested_keyword=suggested_keyword,
            suggested_category=new_category
        )
        self.top.wait_window(dialog.top)
        # 用户选择后继续执行（无论是否添加到记忆库）

    def _extract_suggested_keyword(self, ocr_text: str) -> str:
        """从OCR文本中提取可能的关键词"""
        if not ocr_text:
            return ""
        
        # 简单策略：提取OCR文本中的前10个字符作为建议关键词
        # 用户可以在弹窗中编辑
        lines = [l.strip() for l in ocr_text.split('\n') if l.strip()]
        if lines:
            # 取第一个非空行的前10个字符
            first_line = lines[0]
            # 去除常见的发票抬头
            for prefix in ["发票", "收据", "凭证", "订单", "票据"]:
                if first_line.startswith(prefix):
                    first_line = first_line[len(prefix):].strip()
            return first_line[:10]
        
        return ""

    def attach(self):
        """附件：不计金额，但PDF合并；文件名加-附件"""
        self._read_fields()
        self.ticket_info["is_attachment"] = True
        self.ticket_info["skipped"] = False
        self.ticket_info["confirmed"] = True
        self.result = self.ticket_info
        self.top.destroy()

    def skip(self):
        """跳过：不计金额，PDF也不合并；文件名加-跳过"""
        self._read_fields()  # 保存用户当前表单上的选择（费用类别/票据类型等）
        self.ticket_info["confirmed"] = False
        self.ticket_info["notes"] = "跳过"
        self.ticket_info["skipped"] = True
        self.ticket_info["is_attachment"] = False
        self.result = self.ticket_info
        self.top.destroy()

    def _on_window_configure(self, event=None):
        """记录窗口是否处于最大化状态及窗口位置/大小"""
        try:
            state = self.top.state()
            TicketConfirmDialog._last_maximized = (state == 'zoomed')
            if state != 'zoomed':
                TicketConfirmDialog._last_geometry = self.top.geometry()
        except:
            pass

    def _bind_preview_events(self, canvas):
        """绑定预览 Canvas 事件：Ctrl+滚轮缩放、拖拽平移、普通滚轮滚动"""
        # --- 拖拽平移 ---
        self._drag_start = None

        def on_press(event):
            self._drag_start = (canvas.canvasx(event.x), canvas.canvasy(event.y))
            canvas.configure(cursor='fleur')

        def on_drag(event):
            if self._drag_start:
                cx, cy = canvas.canvasx(event.x), canvas.canvasy(event.y)
                dx = cx - self._drag_start[0]
                dy = cy - self._drag_start[1]
                canvas.xview_scroll(int(-dx), "units")
                canvas.yview_scroll(int(-dy), "units")
                self._drag_start = (cx, cy)

        def on_release(event):
            self._drag_start = None
            canvas.configure(cursor='')

        canvas.bind("<ButtonPress-1>", on_press)
        canvas.bind("<B1-Motion>", on_drag)
        canvas.bind("<ButtonRelease-1>", on_release)

        # --- 鼠标滚轮：Ctrl+滚轮缩放，普通滚轮上下滚动 ---
        def on_mousewheel(event):
            if event.state & 0x4:  # Ctrl 键按住 → 缩放
                factor = 1.05 if event.delta > 0 else 1 / 1.05
                new_zoom = self._zoom_level * factor
                new_zoom = max(0.5, min(5.0, new_zoom))
                if abs(new_zoom - self._zoom_level) > 0.001:
                    self._zoom_level = new_zoom
                    self._apply_zoom(canvas)
            else:
                # 普通滚轮 = 上下滚动
                canvas.yview_scroll(int(-1 * event.delta / 120), "units")

        def on_shift_mousewheel(event):
            canvas.xview_scroll(int(-1 * event.delta / 120), "units")

        # 绑定到 Canvas 和顶层窗口，确保滚轮事件不丢失
        canvas.bind("<MouseWheel>", on_mousewheel)
        canvas.bind("<Shift-MouseWheel>", on_shift_mousewheel)
        self.top.bind("<MouseWheel>", on_mousewheel)
        self.top.bind("<Shift-MouseWheel>", on_shift_mousewheel)
        # Linux
        canvas.bind("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"))
        canvas.bind("<Button-5>", lambda e: canvas.yview_scroll(1, "units"))
        # 鼠标进入 Canvas 时获取焦点
        canvas.bind("<Enter>", lambda e: canvas.focus_set())

    def _apply_zoom(self, canvas):
        """根据当前缩放级别重新渲染图片并更新 scrollregion"""
        ratio = self._base_ratio * self._zoom_level
        new_w = int(self._orig_img.width * ratio)
        new_h = int(self._orig_img.height * ratio)
        if new_w < 10 or new_h < 10:
            return
        zoomed = self._orig_img.resize((new_w, new_h), Image.Resampling.LANCZOS)
        self.photo = ImageTk.PhotoImage(zoomed)
        canvas.itemconfig(self._img_id, image=self.photo)
        canvas.configure(scrollregion=(0, 0, new_w, new_h))

    def stop_early(self):
        """停止确认剩余票据，仅对已确认的文件汇总"""
        self.result = "STOP_EARLY"
        self.top.destroy()

    def confirm_all(self):
        """全部确认：当前票据用默认值，剩余所有票据也跳过确认，直接汇总"""
        self._read_fields()
        
        # 全部确认时：日期为空用今天日期
        if not self.ticket_info.get("date", "").strip():
            self.ticket_info["date"] = datetime.datetime.now().strftime("%Y-%m-%d")
        
        # 全部确认时：金额为空或≤0用0.00
        amount_val = self.ticket_info.get("amount", 0.0)
        if isinstance(amount_val, str):
            amount_val = float(amount_val.strip()) if amount_val.strip() else 0.0
        if amount_val <= 0:
            self.ticket_info["amount"] = 0.0
        
        self.ticket_info["is_attachment"] = False
        self.ticket_info["skipped"] = False
        self.ticket_info["confirmed"] = True
        self.result = "CONFIRM_ALL"  # 特殊标记
        self.top.destroy()


class ResultSummaryWindow:
    """票据确认完成后的汇总窗口，包含出差周期设置、查看结果、重新生成功能"""

    def __init__(self, parent, app):
        self.app = app
        self.result = None
        self._regenerating = False  # 防止重复触发的标记
        self._destroyed = False  # 窗口是否已销毁

        self.top = tk.Toplevel(parent)
        self.top.title("票据确认完成")
        self.top.geometry("500x350+300+120")
        self.top.configure(bg='#f5f6f8')
        self.top.resizable(True, True)
        self.top.protocol("WM_DELETE_WINDOW", self._on_close)

        self.bg_main = '#f5f6f8'
        self.primary = '#1677ff'
        self.trip_periods = list(app.trip_periods) if app.trip_periods else []

        self._create_widgets()
        # 窗口显示后自动触发首次生成（重命名+Excel+PDF）
        self.top.after(100, self._regenerate)

    def _create_widgets(self):
        # --- 完成提示 ---
        info_frame = tk.Frame(self.top, bg=self.bg_main)
        info_frame.pack(fill=tk.X, padx=20, pady=(15, 5))

        # 正式确认（不含附件）
        confirmed_count = len([t for t in self.app.confirmed_tickets if t.get("confirmed") and not t.get("is_duplicate") and not t.get("is_attachment")])
        skipped_count = len([t for t in self.app.confirmed_tickets if t.get("skipped")])
        duplicate_count = len([t for t in self.app.confirmed_tickets if t.get("is_duplicate")])
        attachment_count = len([t for t in self.app.confirmed_tickets if t.get("confirmed") and t.get("is_attachment") and not t.get("is_duplicate")])
        total_amount = sum(t.get("amount", 0) for t in self.app.confirmed_tickets if t.get("confirmed") and not t.get("is_duplicate") and not t.get("is_attachment"))

        tk.Label(info_frame, text="✅ 票据确认完成", font=('Microsoft YaHei UI', 14, 'bold'),
                 bg=self.bg_main, fg=self.primary).pack(anchor='w')
        attach_tip = f"  附件: {attachment_count}张（不计金额）" if attachment_count > 0 else ""
        self.stats_label = tk.Label(info_frame, text=f"已确认: {confirmed_count}张  跳过: {skipped_count}张  重复: {duplicate_count}张  合计: ¥{total_amount:,.2f}{attach_tip}",
                 font=('Microsoft YaHei UI', 10), bg=self.bg_main, fg='#666666')
        self.stats_label.pack(anchor='w', pady=(5, 0))

        # --- 出差周期区域 ---
        period_frame = tk.LabelFrame(self.top, text="出差周期", font=('Microsoft YaHei UI', 10, 'bold'),
                                     bg=self.bg_main, fg=self.primary, padx=10, pady=5)
        period_frame.pack(fill=tk.X, padx=20, pady=10)

        self.period_info_label = tk.Label(period_frame, text="", font=('Microsoft YaHei UI', 10),
                                          bg=self.bg_main, fg='#666666', wraplength=440, justify='left')
        self.period_info_label.pack(anchor='w')

        # 修改出差周期 + 调整分类 并列居中
        period_btn_row = tk.Frame(period_frame, bg=self.bg_main)
        period_btn_row.pack(pady=(8, 5))

        self.period_btn = tk.Button(period_btn_row, text="📅 设置出差周期", font=('Microsoft YaHei UI', 10),
                                    bg=self.primary, fg='#ffffff', bd=0, relief='flat',
                                    padx=15, pady=5, cursor='hand2', command=self._open_trip_periods)
        self.period_btn.pack(side=tk.LEFT, padx=(0, 8))

        btn_style = {'font': ('Microsoft YaHei UI', 10), 'bd': 0, 'relief': 'flat',
                     'padx': 15, 'pady': 5, 'cursor': 'hand2', 'width': 14}

        self.reclassify_btn = tk.Button(period_btn_row, text="✏️ 调整分类", bg=self.primary, fg='#ffffff',
                                        command=self._open_reclassify, **btn_style)
        self.reclassify_btn.pack(side=tk.LEFT)

        self._update_period_display()

        # --- 操作按钮 + 状态提示（居中） ---
        action_frame = tk.Frame(self.top, bg=self.bg_main)
        action_frame.pack(pady=8)

        self.open_btn = tk.Button(action_frame, text="📁 打开输出目录", bg='#faad14', fg='#ffffff',
                                  command=self._open_output_dir, **btn_style)
        self.open_btn.pack(side=tk.LEFT, padx=(0, 6))

        self.excel_btn = tk.Button(action_frame, text="📊 查看Excel报表", bg='#faad14', fg='#ffffff',
                                   command=self._view_excel, **btn_style)
        self.excel_btn.pack(side=tk.LEFT, padx=(0, 6))

        # --- 结果状态（与按钮并列） ---
        self.status_label = tk.Label(action_frame, text="", font=('Microsoft YaHei UI', 10),
                                     bg=self.bg_main, fg='#52c41a')
        self.status_label.pack(side=tk.LEFT, padx=(4, 0))

    def _update_period_display(self):
        if self.trip_periods:
            lines = []
            for p in self.trip_periods:
                lines.append(f"  第{p['index']}次: {p['start']} ~ {p['end']} ({p['days']}天)")
            total_days = sum(p['days'] for p in self.trip_periods)
            lines.append(f"  共 {len(self.trip_periods)} 次出差，{total_days} 天")
            self.period_info_label.config(text="\n".join(lines))
            self.period_btn.config(text="📅 修改出差周期")
        else:
            self.period_info_label.config(text="无交通费/住宿费日期\n无法自动推算出差周期")
            self.period_btn.config(text="📅 设置出差周期")

    def _open_trip_periods(self):
        """打开出差周期设置窗口"""
        if self._destroyed:
            return
        if self._regenerating:
            messagebox.showinfo("提示", "正在生成报表，请稍候...")
            return

        # 临时禁用按钮防止重复点击
        self._set_buttons_state('disabled')

        try:
            dlg = TripPeriodDialog(self.top, existing_periods=self.trip_periods, tickets=self.app.confirmed_tickets)
            self.top.wait_window(dlg.top)
            if not self._destroyed and dlg.result is not None:
                self.trip_periods = dlg.result
                self.app.trip_periods = dlg.result
                self._update_period_display()
                # 自动重新生成
                self._regenerate()
        except Exception as e:
            try:
                messagebox.showerror("错误", f"打开出差周期设置失败：\n{e}")
            except tk.TclError:
                pass
        finally:
            # 恢复按钮状态（如果不是正在生成）
            if not self._destroyed and not self._regenerating:
                self._set_buttons_state('normal')

    def _open_output_dir(self):
        if not self._destroyed:
            self.app.open_output_dir()

    def _view_excel(self):
        if not self._destroyed:
            self.app.view_excel()

    def _open_reclassify(self):
        """打开票据分类调整窗口，确认后自动重新生成报表"""
        if self._destroyed:
            return
        if self._regenerating:
            messagebox.showinfo("提示", "正在生成报表，请稍候...")
            return

        # 临时禁用按钮防止重复点击
        self._set_buttons_state('disabled')

        try:
            dlg = ReclassifyDialog(self.top, self.app)
            self.top.wait_window(dlg.top)
            if not self._destroyed and dlg.confirmed:
                self._refresh_stats()
                self._regenerate()
        except Exception as e:
            try:
                messagebox.showerror("错误", f"打开分类调整失败：\n{e}")
            except tk.TclError:
                pass
        finally:
            # 恢复按钮状态（如果不是正在生成）
            if not self._destroyed and not self._regenerating:
                self._set_buttons_state('normal')

    def _refresh_stats(self):
        """刷新汇总窗口的统计数据"""
        confirmed_count = len([t for t in self.app.confirmed_tickets if t.get("confirmed") and not t.get("is_duplicate") and not t.get("is_attachment")])
        skipped_count = len([t for t in self.app.confirmed_tickets if t.get("skipped")])
        duplicate_count = len([t for t in self.app.confirmed_tickets if t.get("is_duplicate")])
        attachment_count = len([t for t in self.app.confirmed_tickets if t.get("confirmed") and t.get("is_attachment") and not t.get("is_duplicate")])
        total_amount = sum(t.get("amount", 0) for t in self.app.confirmed_tickets if t.get("confirmed") and not t.get("is_duplicate") and not t.get("is_attachment"))
        attach_tip = f"  附件: {attachment_count}张（不计金额）" if attachment_count > 0 else ""
        self.stats_label.config(text=f"已确认: {confirmed_count}张  跳过: {skipped_count}张  重复: {duplicate_count}张  合计: ¥{total_amount:,.2f}{attach_tip}")

    def _regenerate(self):
        """重新生成报表，在后台线程执行避免阻塞GUI
        流程：主线程(匹配出差周期+未归类检查) → 后台线程(重命名+Excel+PDF)
        """
        if self._destroyed:
            return
        if self._regenerating:
            return
        self._regenerating = True
        self.status_label.config(text="⏳ 正在生成报表...", fg='#faad14')
        self._set_buttons_state('disabled')
        self.top.update_idletasks()
        self.app.trip_periods = self.trip_periods

        # 缓存文件夹路径（后台线程中不能访问tkinter变量，否则会死锁）
        self.app._folder_path_cached = self.app.folder_path.get().strip()

        # 预检查：输出文件是否被占用（避免后台线程卡死）
        folder = self.app._folder_path_cached
        output_dir = os.path.join(folder, EXCLUDED_DIR)
        locked_files = self.app._check_file_locks(output_dir)
        if locked_files:
            self._regenerating = False
            self.app._folder_path_cached = None
            self._set_buttons_state('normal')
            self.status_label.config(text="❌ 文件被占用", fg='#ff4d4f')
            messagebox.showwarning(
                "文件被占用",
                f"以下文件被占用，请先关闭后再调整：\n" +
                "\n".join(f"  • {f}" for f in locked_files) +
                "\n（Excel/PDF 被其他程序打开时无法覆盖写入）"
            )
            return

        # 步骤1: 在主线程做出差周期匹配和未归类检查（可能弹对话框）
        try:
            self.app._match_trip_periods_and_check(parent_window=self.top)
        except Exception as e:
            self._regenerating = False
            self.app._folder_path_cached = None
            self._set_buttons_state('normal')
            self.status_label.config(text=f"❌ 匹配失败: {e}", fg='#ff4d4f')
            return

        # 步骤2: 在后台线程生成文件（不涉及UI操作）
        def _run():
            # 临时替换log为线程安全版本
            orig_log = self.app.log
            self.app.log = self.app._log_from_thread
            try:
                self.app._generate_output()
            except Exception as e:
                self.app.log = orig_log
                # 异常时也要恢复UI状态
                try:
                    self.top.after(0, lambda: self._on_regen_error(str(e)))
                except tk.TclError:
                    pass
                return
            finally:
                self.app.log = orig_log
            # 完成后在主线程更新UI
            try:
                self.top.after(0, self._on_regen_done)
            except tk.TclError:
                pass  # 窗口已关闭

        threading.Thread(target=_run, daemon=True).start()

    def _set_buttons_state(self, state):
        """批量设置按钮状态（disabled/normal）"""
        if self._destroyed:
            return
        for btn in [self.reclassify_btn, self.period_btn, self.open_btn, self.excel_btn]:
            try:
                btn.config(state=state)
            except tk.TclError:
                pass

    def _on_regen_done(self):
        """后台生成完成后的主线程回调"""
        if self._destroyed:
            return
        self._regenerating = False
        self.app._folder_path_cached = None
        self._set_buttons_state('normal')
        self._refresh_stats()
        self.status_label.config(text="✅ 报表已生成！", fg='#52c41a')

    def _on_regen_error(self, error_msg):
        """后台重新生成异常时的主线程回调"""
        if self._destroyed:
            return
        self._regenerating = False
        self.app._folder_path_cached = None
        self._set_buttons_state('normal')
        self.status_label.config(text="❌ 重新生成失败", fg='#ff4d4f')
        # 文件占用等需要用户操作的问题，弹窗提示
        if "占用" in error_msg or "PermissionError" in error_msg:
            messagebox.showwarning("文件被占用", error_msg)
        else:
            messagebox.showerror("生成失败", f"重新生成报表时出错：\n{error_msg}")

    def _on_close(self):
        """关闭窗口时检查是否正在重新生成"""
        if self._regenerating:
            # 正在重新生成时提示，但允许强制关闭
            if messagebox.askyesno("提示", "正在生成报表，确定要关闭吗？\n（关闭后报表可能不完整）"):
                self._regenerating = False  # 允许关闭
                self.app._folder_path_cached = None
            else:
                return
        self._destroyed = True
        self.app._folder_path_cached = None
        try:
            self.top.destroy()
        except tk.TclError:
            pass


class ReclassifyDialog:
    """票据分类调整弹窗：编辑费用类别/票据类型/金额/日期/名称/状态，支持全量修改后重新生成"""

    STATUS_OPTIONS = ["确认", "附件", "跳过"]
    # 类变量：记住上一个窗口是否最大化
    _last_maximized = True  # 默认第一次显示时最大化

    def __init__(self, parent, app):
        self.app = app
        self.confirmed = False

        self.top = tk.Toplevel(parent)
        self.top.title("调整票据分类")
        self.top.grab_set()
        self.top.configure(bg='#f5f6f8')
        self.top.resizable(True, True)

        self.bg_main = '#f5f6f8'
        self.primary = '#1677ff'

        # 筛选非重复票据用于编辑
        self.editable_tickets = [t for t in app.confirmed_tickets if not t.get("is_duplicate")]

        # 每行对应的控件变量
        self.row_widgets = []  # [{'ticket', 'cost_cat_var', 'ticket_type_var', 'amount_var', 'date_var', 'name_var', 'status_var', 'ticket_type_combo'}]

        self._create_widgets()

        # 居中显示
        self.top.update_idletasks()
        w = max(960, self.top.winfo_reqwidth())
        h = min(640, max(400, self.top.winfo_reqheight()))
        sw = self.top.winfo_screenwidth()
        sh = self.top.winfo_screenheight()
        self.top.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
        
        # 更新窗口状态，确保最大化设置生效
        self.top.update_idletasks()
        
        # 如果上一个窗口是最大化的，这个也最大化
        if ReclassifyDialog._last_maximized:
            self.top.state('zoomed')
        
        # 确保最大化状态已生效后再绑定监听事件
        self.top.update_idletasks()
        
        def on_state_change(event):
            ReclassifyDialog._last_maximized = (self.top.state() == 'zoomed')
        self.top.bind('<Configure>', on_state_change)

    def _create_widgets(self):
        bg = self.bg_main
        primary = self.primary

        # --- 标题区 ---
        header = tk.Frame(self.top, bg=primary)
        header.pack(fill=tk.X)
        tk.Label(header, text=f"调整票据分类（共 {len(self.editable_tickets)} 张非重复票据）",
                 font=('Microsoft YaHei UI', 13, 'bold'),
                 bg=primary, fg='#ffffff', pady=10).pack(side=tk.LEFT, padx=15)
        tk.Label(header, text="直接在表格中点击下拉框修改，全部完成后点\"确认修改\"",
                 font=('Microsoft YaHei UI', 9), bg=primary, fg='#cce0ff').pack(side=tk.LEFT, padx=10)

        # --- 固定表头区域（不随滚动条滚动，类似 Excel 冻结窗格）---
        header_font = ('Microsoft YaHei UI', 10, 'bold')
        cell_font = ('Microsoft YaHei UI', 10)
        col_widths = {'seq': 5, 'filename': 24, 'cost_cat': 9, 'ticket_type': 10, 'amount': 7, 'date': 15, 'name': 15, 'status': 6, 'new_filename': 72}
        headers = [('序号', 'seq'), ('文件名', 'filename'), ('费用类别', 'cost_cat'),
                   ('票据类型', 'ticket_type'), ('金额', 'amount'), ('日期', 'date'),
                   ('名称', 'name'), ('状态', 'status'), ('新文件名', 'new_filename')]

        border_color = '#ececec'
        header_bg = '#e8f0fe'
        header_fg = '#333333'

        # 固定表头 Frame（放在滚动区域上方）
        frozen_header = tk.Frame(self.top, bg=header_bg)
        frozen_header.pack(fill=tk.X, padx=10, pady=(8, 0))
        self._header_labels = []
        for col_idx, (text, key) in enumerate(headers):
            display_text = '\u3000\u3000' + text if key == 'new_filename' else text
            h_anchor = 'w' if key == 'new_filename' else 'center'
            h_padx = 2 if key == 'new_filename' else 4
            lbl = tk.Label(frozen_header, text=display_text, font=header_font,
                           bg=header_bg, fg=header_fg, anchor=h_anchor,
                           padx=h_padx, pady=5,
                           highlightbackground=border_color, highlightthickness=1,
                           relief='flat')
            lbl.grid(row=0, column=col_idx, sticky='nsew')
            self._header_labels.append(lbl)

        # --- 可滚动数据区域（Canvas + Frame）---
        list_outer = tk.Frame(self.top, bg=bg)
        list_outer.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 4))

        # 垂直滚动条
        v_scrollbar = ttk.Scrollbar(list_outer, orient="vertical")
        # 水平滚动条
        h_scrollbar = ttk.Scrollbar(list_outer, orient="horizontal")
        
        self.canvas = tk.Canvas(list_outer, bg='#ffffff', highlightthickness=0,
                                yscrollcommand=v_scrollbar.set,
                                xscrollcommand=h_scrollbar.set)
        
        v_scrollbar.config(command=self.canvas.yview)
        h_scrollbar.config(command=self.canvas.xview)
        
        self.scrollable_frame = tk.Frame(self.canvas, bg='#ffffff')

        self.scrollable_frame.bind(
            '<Configure>',
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox('all'))
        )
        self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor='nw')

        # 布局：水平滚动条在底部，垂直滚动条在右侧
        h_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)
        v_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # 绑定鼠标滚轮
        def _on_mousewheel(event):
            self.canvas.yview_scroll(int(-1 * (event.delta / 120)), 'units')
        self.canvas.bind_all('<MouseWheel>', _on_mousewheel)
        self._mousewheel_binding = _on_mousewheel

        # --- 数据行（放在 scrollable_frame 中，行号从 0 开始）---
        for i, ticket in enumerate(self.editable_tickets):
            row_bg = '#ffffff' if i % 2 == 0 else '#f7f9fc'
            r = i  # 数据行从第 0 行开始（表头已移到滚动区域外）
            fname = ticket.get('original_filename', '')
            display_fname = (fname[:22] + '..') if len(fname) > 24 else fname
            cost_cat = ticket.get('cost_category', '')
            ticket_type = ticket.get('ticket_type', '')
            amount = f"{ticket.get('amount', 0):.2f}"
            date = ticket.get('date', '')
            name = ticket.get('ticket_desc', '')
            if ticket.get('skipped'):
                status = '跳过'
            elif ticket.get('is_attachment'):
                status = '附件'
            else:
                status = '确认'

            # 序号（只读）
            tk.Label(self.scrollable_frame, text=str(i + 1), font=cell_font, bg=row_bg,
                     anchor='center', width=col_widths['seq'], padx=4, pady=3,
                     highlightbackground=border_color, highlightthickness=1,
                     relief='flat').grid(row=r, column=0, sticky='nsew')

            # 文件名（只读）
            tk.Label(self.scrollable_frame, text=display_fname, font=cell_font, bg=row_bg,
                     anchor='w', width=col_widths['filename'], padx=4, pady=3,
                     highlightbackground=border_color, highlightthickness=1,
                     relief='flat').grid(row=r, column=1, sticky='nsew')

            # 费用类别（下拉框）
            cost_cat_var = tk.StringVar(value=cost_cat)
            cost_cat_combo = ttk.Combobox(self.scrollable_frame, textvariable=cost_cat_var,
                                          values=COST_CATEGORIES, state='readonly',
                                          width=col_widths['cost_cat'], font=cell_font)
            cost_cat_combo.grid(row=r, column=2, sticky='nsew', padx=0, pady=0)

            # 票据类型（下拉框，联动费用类别）
            ticket_type_opts = COST_TICKET_TYPES.get(cost_cat, [])
            ticket_type_var = tk.StringVar(value=ticket_type)
            ticket_type_combo = ttk.Combobox(self.scrollable_frame, textvariable=ticket_type_var,
                                             values=ticket_type_opts,
                                             state='readonly' if ticket_type_opts else 'disabled',
                                             width=col_widths['ticket_type'], font=cell_font)
            ticket_type_combo.grid(row=r, column=3, sticky='nsew', padx=0, pady=0)

            # 金额（输入框）
            amount_var = tk.StringVar(value=amount)
            amount_entry = ttk.Entry(self.scrollable_frame, textvariable=amount_var,
                                     width=col_widths['amount'], font=cell_font, justify='right')
            amount_entry.grid(row=r, column=4, sticky='nsew', padx=0, pady=0)

            # 日期（输入框 + 日历按钮）
            date_var = tk.StringVar(value=date)
            date_entry = ttk.Entry(self.scrollable_frame, textvariable=date_var,
                                   width=col_widths['date'], font=cell_font)
            date_entry.grid(row=r, column=5, sticky='nsew', padx=0, pady=0)
            
            # 日历按钮（放在日期列右侧）
            calendar_btn = ttk.Button(self.scrollable_frame, text="📅", width=3,
                                     command=lambda e=date_entry: show_calendar_popup(self.top, e))
            calendar_btn.grid(row=r, column=5, sticky='e', padx=(0, 2), pady=0)

            # 名称（输入框）
            name_var = tk.StringVar(value=name)
            name_entry = ttk.Entry(self.scrollable_frame, textvariable=name_var,
                                   width=col_widths['name'], font=cell_font)
            name_entry.grid(row=r, column=6, sticky='nsew', padx=0, pady=0)

            # 状态（下拉框）
            status_var = tk.StringVar(value=status)
            status_combo = ttk.Combobox(self.scrollable_frame, textvariable=status_var,
                                        values=self.STATUS_OPTIONS, state='readonly',
                                        width=col_widths['status'], font=cell_font)
            status_combo.grid(row=r, column=7, sticky='nsew', padx=0, pady=0)

            # 新文件名（只读，左对齐）
            new_fname = ticket.get('renamed_filename', '')
            display_new_fname = (new_fname[:70] + '..') if len(new_fname) > 72 else new_fname
            tk.Label(self.scrollable_frame, text=display_new_fname, font=cell_font, bg=row_bg,
                     anchor='w', width=col_widths['new_filename'], padx=2, pady=3,
                     highlightbackground=border_color, highlightthickness=1,
                     relief='flat').grid(row=r, column=8, sticky='nsew')

            # 保存行数据引用
            self.row_widgets.append({
                'ticket': ticket,
                'cost_cat_var': cost_cat_var,
                'ticket_type_var': ticket_type_var,
                'ticket_type_combo': ticket_type_combo,
                'amount_var': amount_var,
                'date_var': date_var,
                'name_var': name_var,
                'status_var': status_var,
            })

            # 费用类别变化时联动票据类型
            def on_cost_cat_change(event, rw=self.row_widgets[-1]):
                new_cat = rw['cost_cat_var'].get()
                opts = COST_TICKET_TYPES.get(new_cat, [])
                rw['ticket_type_combo'].config(values=opts,
                                               state='readonly' if opts else 'disabled')
                if opts:
                    rw['ticket_type_var'].set(opts[0])
                else:
                    rw['ticket_type_var'].set('')
            cost_cat_combo.bind('<<ComboboxSelected>>', on_cost_cat_change)

        # 布局完成后，同步表头与数据行的列宽（确保对齐）
        if self.editable_tickets:
            self.scrollable_frame.update_idletasks()
            for col_idx in range(len(headers)):
                col_pixel_width = self.scrollable_frame.grid_bbox(col_idx, 0)[2]
                frozen_header.grid_columnconfigure(col_idx, minsize=col_pixel_width)

        # 关闭窗口时解绑
        self.top.protocol('WM_DELETE_WINDOW', self._cancel)

        # --- 底部按钮 ---
        btn_area = tk.Frame(self.top, bg=bg)
        btn_area.pack(fill=tk.X, padx=15, pady=(4, 12))

        tk.Label(btn_area, text='提示：直接在表格中点击下拉框或输入框修改，全部完成后点\"确认修改\"将自动重新生成报表并覆盖原文件。',
                 font=('Microsoft YaHei UI', 8), bg=bg, fg='#888', wraplength=700, justify='left').pack(anchor='w', pady=(0, 6))

        btn_row = tk.Frame(btn_area, bg=bg)
        btn_row.pack(anchor='e')

        tk.Button(btn_row, text='确认修改', font=('Microsoft YaHei UI', 10, 'bold'),
                  bg=self.primary, fg='#fff', bd=0, relief='flat', padx=15, pady=5, cursor='hand2',
                  command=self._confirm).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(btn_row, text='取消', font=('Microsoft YaHei UI', 10),
                  bg='#f0f0f0', fg='#666', bd=0, relief='flat', padx=15, pady=5, cursor='hand2',
                  command=self._cancel).pack(side=tk.LEFT)

    def _confirm(self):
        """将用户修改写回各 ticket"""
        try:
            for rw in self.row_widgets:
                ticket = rw['ticket']

                # 费用类别
                new_cost_cat = rw['cost_cat_var'].get()
                ticket['cost_category'] = new_cost_cat

                # 票据类型
                new_ticket_type = rw['ticket_type_var'].get()
                # 办公费/其他费 自动设置，零星采购保持为空
                if new_cost_cat in ("办公费", "其他费") and not new_ticket_type:
                    ticket['ticket_type'] = new_cost_cat
                else:
                    ticket['ticket_type'] = new_ticket_type

                # 金额
                try:
                    ticket['amount'] = float(rw['amount_var'].get().strip())
                except (ValueError, TypeError):
                    ticket['amount'] = 0.0

                # 日期
                ticket['date'] = rw['date_var'].get().strip()

                # 名称
                ticket['ticket_desc'] = rw['name_var'].get().strip()

                # 状态
                new_status = rw['status_var'].get()
                if new_status == "确认":
                    ticket['confirmed'] = True
                    ticket['is_attachment'] = False
                    ticket['skipped'] = False
                    # 清除旧的状态备注
                    if ticket.get("notes") in ("跳过",):
                        ticket["notes"] = ""
                elif new_status == "附件":
                    ticket['confirmed'] = True
                    ticket['is_attachment'] = True
                    ticket['skipped'] = False
                    # 清除旧的跳过备注，避免与附件标记叠加
                    if ticket.get("notes") in ("跳过",):
                        ticket["notes"] = ""
                elif new_status == "跳过":
                    ticket['confirmed'] = False
                    ticket['is_attachment'] = False
                    ticket['skipped'] = True
                    ticket["notes"] = "跳过"

            self.confirmed = True
        except Exception as e:
            self.confirmed = False
            print(f"[ReclassifyDialog._confirm] 出错: {e}")
        finally:
            self._cleanup()
            try:
                self.top.destroy()
            except tk.TclError:
                pass

    def _cancel(self):
        self._cleanup()
        try:
            self.top.destroy()
        except tk.TclError:
            pass

    def _cleanup(self):
        """解绑全局鼠标滚轮事件，避免窗口关闭后残留"""
        try:
            # 释放 grab，避免影响其他窗口
            self.top.grab_release()
        except tk.TclError:
            pass
        try:
            # 使用简单的解绑方式，避免绑定ID问题
            self.top.unbind_all("<MouseWheel>")
        except tk.TclError:
            pass


class UnclassifiedTicketsDialog:
    """未归类票据提醒弹窗：显示列表，允许手动指定归属哪次出差"""

    def __init__(self, parent, unclassified_tickets: list, trip_periods: list):
        """
        unclassified_tickets: confirmed_tickets 中 trip_index==0 的票据列表（引用，修改后同步）
        trip_periods: 出差周期列表，每项含 index/start/end
        """
        self.tickets = unclassified_tickets
        self.trip_periods = trip_periods
        self.confirmed = False  # 用户是否点了确认

        self.top = tk.Toplevel(parent)
        self.top.title("未归类票据处理")
        self.top.transient(parent)
        self.top.grab_set()
        self.top.configure(bg='#f5f6f8')
        self.top.resizable(True, True)
        self.top.protocol("WM_DELETE_WINDOW", self._skip)

        self.bg_main = '#f5f6f8'
        self.primary = '#1677ff'

        # 每行对应的 Combobox 变量
        self.period_vars = []

        self._create_widgets()

        # 居中显示
        self.top.update_idletasks()
        w, h = max(830, self.top.winfo_reqwidth()), min(520, max(280, self.top.winfo_reqheight() + 20))
        sw = self.top.winfo_screenwidth()
        sh = self.top.winfo_screenheight()
        self.top.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

    def _create_widgets(self):
        bg = self.bg_main
        primary = self.primary

        # --- 标题区 ---
        header = tk.Frame(self.top, bg=primary)
        header.pack(fill=tk.X)
        tk.Label(header, text=f"发现 {len(self.tickets)} 张未归类票据",
                 font=('Microsoft YaHei UI', 14, 'bold'),
                 bg=primary, fg='#ffffff', pady=10).pack(side=tk.LEFT, padx=15)
        tk.Label(header, text="（日期不在任何出差周期内）",
                 font=('Microsoft YaHei UI', 11), bg=primary, fg='#cce0ff').pack(side=tk.LEFT)

        # --- 滚动列表 ---
        list_outer = tk.Frame(self.top, bg=bg)
        list_outer.pack(fill=tk.BOTH, expand=True, padx=12, pady=(10, 4))

        # 列标题
        hdr = tk.Frame(list_outer, bg='#e8edf5')
        hdr.pack(fill=tk.X)
        for txt, w in [("费用类别", 8), ("票据类型", 8), ("日期", 10), ("金额", 9), ("文件名", 14), ("归属出差周期", 30)]:
            tk.Label(hdr, text=txt, font=('Microsoft YaHei UI', 10, 'bold'),
                     bg='#e8edf5', fg='#333', width=w, anchor='w').pack(side=tk.LEFT, padx=2, pady=3)

        # 滚动容器
        canvas = tk.Canvas(list_outer, bg=bg, highlightthickness=0)
        scrollbar = ttk.Scrollbar(list_outer, orient="vertical", command=canvas.yview)
        self.rows_frame = tk.Frame(canvas, bg=bg)
        self.rows_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.rows_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        # 鼠标滚轮
        self._mousewheel_bind_id = canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        # 出差周期选项（含"不归类"）
        period_options = ["不归类（单独统计）"] + [
            f"第{p['index']}次出差（{p['start']} ~ {p['end']}）"
            for p in self.trip_periods
        ]

        for i, ticket in enumerate(self.tickets):
            row_bg = '#ffffff' if i % 2 == 0 else '#f0f4fb'
            row = tk.Frame(self.rows_frame, bg=row_bg)
            row.pack(fill=tk.X, pady=1)

            tk.Label(row, text=ticket.get('cost_category', ''), width=8, anchor='w',
                     bg=row_bg, font=('Microsoft YaHei UI', 10)).pack(side=tk.LEFT, padx=2, pady=4)
            tk.Label(row, text=ticket.get('ticket_type', ''), width=8, anchor='w',
                     bg=row_bg, font=('Microsoft YaHei UI', 10)).pack(side=tk.LEFT, padx=2)
            tk.Label(row, text=ticket.get('date', ''), width=10, anchor='w',
                     bg=row_bg, font=('Microsoft YaHei UI', 10)).pack(side=tk.LEFT, padx=2)
            amount = ticket.get('amount', 0)
            tk.Label(row, text=f"¥{amount:.2f}", width=9, anchor='e',
                     bg=row_bg, font=('Microsoft YaHei UI', 10), fg='#c0392b').pack(side=tk.LEFT, padx=2)
            fname = ticket.get('original_filename', '')
            if len(fname) > 12:
                fname = fname[:10] + '…'
            tk.Label(row, text=fname, width=14, anchor='w',
                     bg=row_bg, font=('Microsoft YaHei UI', 10), fg='#555').pack(side=tk.LEFT, padx=2)

            var = tk.StringVar(value="不归类（单独统计）")
            cb = ttk.Combobox(row, textvariable=var, values=period_options,
                               state='readonly', width=33, font=('Microsoft YaHei UI', 10))
            cb.pack(side=tk.LEFT, padx=(4, 6))
            self.period_vars.append(var)

        # --- 底部按钮 ---
        btn_area = tk.Frame(self.top, bg=bg)
        btn_area.pack(fill=tk.X, padx=15, pady=(4, 12))

        tk.Label(btn_area, text='提示：选择归属周期后点"确认并生成"，选"不归类"的票据将单独在"未归类"组统计。',
                 font=('Microsoft YaHei UI', 9), bg=bg, fg='#888', wraplength=560, justify='left').pack(anchor='w', pady=(0, 6))

        btn_row = tk.Frame(btn_area, bg=bg)
        btn_row.pack(anchor='e')

        tk.Button(btn_row, text="全部归入第1次出差", font=('Microsoft YaHei UI', 10),
                  bg='#e8edf5', fg='#333', bd=0, relief='flat', padx=10, pady=5, cursor='hand2',
                  command=self._select_all_first).pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(btn_row, text="确认并生成", font=('Microsoft YaHei UI', 11, 'bold'),
                  bg=self.primary, fg='#fff', bd=0, relief='flat', padx=18, pady=6, cursor='hand2',
                  command=self._confirm).pack(side=tk.LEFT, padx=(0, 6))

        tk.Button(btn_row, text="跳过（保持不归类）", font=('Microsoft YaHei UI', 10),
                  bg='#f0f0f0', fg='#666', bd=0, relief='flat', padx=10, pady=5, cursor='hand2',
                  command=self._skip).pack(side=tk.LEFT)

    def _select_all_first(self):
        """快捷：将所有未归类票据归入第1次出差"""
        if not self.trip_periods:
            return
        first_option = f"第{self.trip_periods[0]['index']}次出差（{self.trip_periods[0]['start']} ~ {self.trip_periods[0]['end']}）"
        for var in self.period_vars:
            var.set(first_option)

    def _confirm(self):
        """将用户选择写回各 ticket 的 trip_index"""
        try:
            for i, (ticket, var) in enumerate(zip(self.tickets, self.period_vars)):
                chosen = var.get()
                if chosen == "不归类（单独统计）":
                    ticket["trip_index"] = 0
                else:
                    # 从选项字符串中提取 index
                    for p in self.trip_periods:
                        label = f"第{p['index']}次出差（{p['start']} ~ {p['end']}）"
                        if chosen == label:
                            ticket["trip_index"] = p["index"]
                            break
            self.confirmed = True
        except Exception as e:
            self.confirmed = False
            print(f"[UnclassifiedTicketsDialog._confirm] 出错: {e}")
        finally:
            self._cleanup()
            try:
                self.top.destroy()
            except tk.TclError:
                pass

    def _skip(self):
        """保持所有未归类票据不变，直接生成"""
        self.confirmed = True
        self._cleanup()
        try:
            self.top.destroy()
        except tk.TclError:
            pass

    def _cleanup(self):
        """解绑全局鼠标滚轮事件，避免窗口关闭后残留"""
        try:
            # 释放 grab，避免影响其他窗口
            self.top.grab_release()
        except tk.TclError:
            pass
        try:
            # 使用简单的解绑方式，避免绑定ID问题
            self.top.unbind_all("<MouseWheel>")
        except tk.TclError:
            pass


class DuplicateReviewDialog:
    """票据重复复核窗口：显示疑似重复对，提供对比图供人工判定"""
    # 类变量：记住上一个窗口是否最大化
    _last_maximized = True  # 默认第一次显示时最大化

    def __init__(self, parent, app, pairs):
        """
        parent: 主窗口
        app: TravelReimbursementApp 实例
        pairs: [(idx_a, idx_b, reason, level), ...]  find_duplicate_pairs 返回的疑似对列表
        """
        self.app = app
        self.pairs = pairs
        self.tickets = app.confirmed_tickets
        # 每组的判定结果: "a_dup" | "b_dup" | "not_dup"
        # 根据文件创建时间预设：较晚的文件标记为重复，保留较早的
        self.decisions = []
        for ia, ib, reason, level in pairs:
            fp_a = self.tickets[ia].get("file_path", "")
            fp_b = self.tickets[ib].get("file_path", "")
            try:
                ct_a = os.path.getctime(fp_a) if fp_a and os.path.isfile(fp_a) else 0
                ct_b = os.path.getctime(fp_b) if fp_b and os.path.isfile(fp_b) else 0
            except OSError:
                ct_a = ct_b = 0
            if ct_a and ct_b and ct_a != ct_b:
                # 创建时间较晚的文件标记为重复
                self.decisions.append("b_dup" if ct_a < ct_b else "a_dup")
            else:
                self.decisions.append("not_dup")

        self.top = tk.Toplevel(parent)
        self.top.withdraw()  # 先隐藏，布局完成后再显示，避免闪动
        self.top.title("🔍 票据重复复核")
        self.top.grab_set()
        self.top.configure(bg='#f5f6f8')
        self.top.resizable(True, True)

        self.bg_main = '#f5f6f8'
        self.primary = '#1677ff'

        # 组图片关联：存储每组的两个图片容器，用于同步缩放
        self._group_image_pairs = {}

        self._create_widgets()

        # 居中并最大化（第一次打开时）
        self.top.update_idletasks()
        if DuplicateReviewDialog._last_maximized:
            self.top.state('zoomed')
        else:
            w = min(1200, self.top.winfo_screenwidth() - 40)
            h = min(700, self.top.winfo_screenheight() - 40)
            sw = self.top.winfo_screenwidth()
            sh = self.top.winfo_screenheight()
            self.top.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
        
        # 记录窗口状态变化
        def on_state_change(event):
            DuplicateReviewDialog._last_maximized = (self.top.state() == 'zoomed')
        self.top.bind('<Configure>', on_state_change)
        self.top.deiconify()  # 布局完成，显示窗口

    def _create_widgets(self):
        bg = self.bg_main
        primary = self.primary

        # --- 标题区 ---
        header = tk.Frame(self.top, bg=primary)
        header.pack(fill=tk.X)
        tk.Label(header, text=f"发现 {len(self.pairs)} 组疑似重复票据",
                 font=('Microsoft YaHei UI', 13, 'bold'),
                 bg=primary, fg='#ffffff', pady=10).pack(side=tk.LEFT, padx=15)
        tk.Label(header, text="请逐组核对，判定是否重复",
                 font=('Microsoft YaHei UI', 10), bg=primary, fg='#cce0ff').pack(side=tk.LEFT)

        # --- 滚动区域 ---
        list_outer = tk.Frame(self.top, bg=bg)
        list_outer.pack(fill=tk.BOTH, expand=True, padx=4, pady=(6, 4))

        canvas = tk.Canvas(list_outer, bg=bg, highlightthickness=0)
        scrollbar = ttk.Scrollbar(list_outer, orient="vertical", command=canvas.yview)
        self.groups_frame = tk.Frame(canvas, bg=bg)
        self.groups_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.groups_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        # 鼠标滚轮 - 但 Ctrl+滚轮时跳过（留给图片缩放）
        self._mousewheel_bind_id = canvas.bind_all("<MouseWheel>", 
            lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units") if not (e.state & 0x4) else None)

        self._decision_vars = []  # 每组一个 StringVar

        for gi, (ia, ib, reason, level) in enumerate(self.pairs):
            ta, tb = self.tickets[ia], self.tickets[ib]
            self._create_group(gi, ia, ib, reason, level, ta, tb)

        # --- 底部按钮 ---
        btn_area = tk.Frame(self.top, bg=bg)
        btn_area.pack(fill=tk.X, padx=15, pady=(4, 12))

        tk.Label(btn_area, text='提示：标记为重复的票据将不计入金额、不合并PDF，文件名加"-重复"后缀。\nCtrl+滚轮：缩放图片大小    滚轮：上下滚动页面',
                 font=('Microsoft YaHei UI', 8), bg=bg, fg='#888', wraplength=700, justify='left').pack(anchor='w', pady=(0, 6))

        btn_row = tk.Frame(btn_area, bg=bg)
        btn_row.pack(anchor='e')

        tk.Button(btn_row, text="全部不重复", font=('Microsoft YaHei UI', 9),
                  bg='#e8edf5', fg='#333', bd=0, relief='flat', padx=10, pady=5, cursor='hand2',
                  command=self._mark_all_not_dup).pack(side=tk.LEFT, padx=(0, 8))

        tk.Button(btn_row, text="✓ 确认判定", font=('Microsoft YaHei UI', 10, 'bold'),
                  bg=primary, fg='#fff', bd=0, relief='flat', padx=18, pady=6, cursor='hand2',
                  command=self._confirm).pack(side=tk.LEFT)

    def _create_group(self, gi, ia, ib, reason, level, ta, tb):
        """创建一组疑似重复的UI"""
        bg = self.bg_main
        level_color = '#ff4d4f' if level == "certain" else '#faad14'
        level_icon = '🔴' if level == "certain" else '🟡'
        level_text = '确定重复' if level == "certain" else '疑似重复'

        group_frame = tk.LabelFrame(self.groups_frame,
                                     text=f" 第{gi+1}组  {level_icon} {level_text}  {reason} ",
                                     font=('Microsoft YaHei UI', 10, 'bold'),
                                     fg=level_color, bg=bg, padx=2, pady=3)
        group_frame.pack(fill=tk.X, pady=(0, 8), padx=0)

        # 对比区：左右两张缩略图
        compare = tk.Frame(group_frame, bg=bg)
        compare.pack(fill=tk.X)

        # 左边：票据A
        left = tk.Frame(compare, bg='#ffffff', bd=1, relief='solid')
        left.pack(side=tk.LEFT, expand=True, fill=tk.BOTH, padx=(0, 1))
        left_label = self._add_ticket_card(left, ta, ia, bg='#ffffff')

        # 右边：票据B
        right = tk.Frame(compare, bg='#ffffff', bd=1, relief='solid')
        right.pack(side=tk.LEFT, expand=True, fill=tk.BOTH, padx=(1, 0))
        right_label = self._add_ticket_card(right, tb, ib, bg='#ffffff')

        # 记录这组的两个图片标签，用于同步缩放
        self._group_image_pairs[gi] = (left_label, right_label)

        # 判定区：三选一
        decision_frame = tk.Frame(group_frame, bg=bg)
        decision_frame.pack(fill=tk.X, pady=(6, 0))

        tk.Label(decision_frame, text="判定：", font=('Microsoft YaHei UI', 9, 'bold'), bg=bg).pack(side=tk.LEFT, padx=(0, 8))

        var = tk.StringVar(value=self.decisions[gi])
        self._decision_vars.append(var)

        fa_name = ta.get('original_filename', '')
        fb_name = tb.get('original_filename', '')
        if len(fa_name) > 20:
            fa_name = fa_name[:18] + '…'
        if len(fb_name) > 20:
            fb_name = fb_name[:18] + '…'

        tk.Radiobutton(decision_frame, text=f"A重复（{fa_name}）", variable=var, value="a_dup",
                       font=('Microsoft YaHei UI', 9), bg=bg, activebackground=bg).pack(side=tk.LEFT, padx=4)
        tk.Radiobutton(decision_frame, text=f"B重复（{fb_name}）", variable=var, value="b_dup",
                       font=('Microsoft YaHei UI', 9), bg=bg, activebackground=bg).pack(side=tk.LEFT, padx=4)
        tk.Radiobutton(decision_frame, text="不重复", variable=var, value="not_dup",
                       font=('Microsoft YaHei UI', 9, 'bold'), bg=bg, activebackground=bg,
                       fg='#52c41a').pack(side=tk.LEFT, padx=4)

    def _add_ticket_card(self, parent, ticket, idx, bg='#ffffff'):
        """在 parent 中添加一张票据的卡片：缩略图+基本信息，返回图片容器用于同步缩放"""
        # 文件名
        fname = ticket.get('original_filename', '')
        tk.Label(parent, text=fname, font=('Microsoft YaHei UI', 8), bg=bg, fg='#666',
                 anchor='w', wraplength=580, justify='left').pack(fill=tk.X, padx=2, pady=(2, 0))

        # 缩略图容器 - 使用 Canvas 实现流畅缩放
        thumb_frame = tk.Frame(parent, bg=bg)
        thumb_frame.pack(fill=tk.BOTH, expand=True, padx=0, pady=2)

        # 创建 Canvas 用于显示图片
        canvas = tk.Canvas(thumb_frame, bg=bg, highlightthickness=0, width=550, height=400)
        canvas.pack(fill=tk.BOTH, expand=True)
        
        # 初始化缩放参数
        canvas.scale_x = 1.0
        canvas.scale_y = 1.0
        canvas.offset_x = 0
        canvas.offset_y = 0
        canvas.image_id = None
        canvas.original_img = None

        # 显示加载提示
        canvas.create_text(225, 170, text="加载中...", fill='#999', font=('Microsoft YaHei UI', 9))

        # 异步加载缩略图（避免大图卡UI）
        self.top.after(50, lambda: self._load_thumbnail_canvas(ticket, canvas, bg))

        # 信息行
        info_parts = []
        if ticket.get('date'):
            info_parts.append(ticket['date'])
        info_parts.append(f"¥{ticket.get('amount', 0):.2f}")
        if ticket.get('departure') or ticket.get('destination'):
            info_parts.append(f"{ticket.get('departure', '?')}→{ticket.get('destination', '?')}")
        info_text = "  ".join(info_parts)
        tk.Label(parent, text=info_text, font=('Microsoft YaHei UI', 9), bg=bg, fg='#333',
                 anchor='center').pack(fill=tk.X, padx=2, pady=(0, 2))
        
        # 返回 canvas，用于同步缩放
        return canvas

    def _load_thumbnail_canvas(self, ticket, canvas, bg):
        """加载票据文件缩略图并显示到 Canvas"""
        try:
            file_path = ticket.get("file_path", "")
            if not file_path or not os.path.isfile(file_path):
                canvas.delete(tk.ALL)
                canvas.create_text(canvas.winfo_width()//2, canvas.winfo_height()//2, 
                                  text="文件不存在", fill='#ff4d4f', font=('Microsoft YaHei UI', 9))
                return

            ext = os.path.splitext(file_path)[1].lower()
            thumb_w, thumb_h = 550, 400  # 缩略图尺寸

            if ext == '.pdf':
                img_data = pdf_page_to_image(file_path)
                if img_data:
                    img = Image.open(io.BytesIO(img_data))
                else:
                    canvas.delete(tk.ALL)
                    canvas.create_text(canvas.winfo_width()//2, canvas.winfo_height()//2, 
                                      text="PDF无法预览", fill='#ff4d4f', font=('Microsoft YaHei UI', 9))
                    return
            else:
                img = Image.open(file_path)

            # 保存原始图片用于缩放
            canvas.original_img = img.copy()

            # 等比缩放计算
            img_w, img_h = img.size
            scale = min(thumb_w / img_w, thumb_h / img_h)
            display_w, display_h = int(img_w * scale), int(img_h * scale)
            
            # 缩放图片
            scaled_img = img.resize((display_w, display_h), Image.LANCZOS)
            if scaled_img.mode != 'RGB':
                scaled_img = scaled_img.convert('RGB')

            # 转换为 PhotoImage
            photo = ImageTk.PhotoImage(scaled_img)
            
            # 保存引用避免被垃圾回收
            canvas.photo = photo
            
            # 清空画布并显示图片
            canvas.delete(tk.ALL)
            
            # 居中显示
            offset_x = (thumb_w - display_w) // 2
            offset_y = (thumb_h - display_h) // 2
            
            # 存储缩放参数
            canvas.scale_x = scale
            canvas.scale_y = scale
            canvas.offset_x = offset_x
            canvas.offset_y = offset_y
            
            # 创建图片
            canvas.image_id = canvas.create_image(offset_x, offset_y, anchor=tk.NW, image=photo)

            # 绑定滚轮缩放事件，使用 '+' 添加处理器而非覆盖
            def zoom_handler(e, c=canvas):
                if e.state & 0x4:  # 仅 Ctrl+滚轮 时缩放，并阻止传播
                    self._on_canvas_zoom(e, c)
                    return "break"
                # 无 Ctrl 时不阻断，让事件继续传播到外层 bind_all 滚动页面
            canvas.bind('<MouseWheel>', zoom_handler, '+')

        except Exception as e:
            canvas.delete(tk.ALL)
            canvas.create_text(canvas.winfo_width()//2, canvas.winfo_height()//2, 
                              text=f"预览失败", fill='#ff4d4f', font=('Microsoft YaHei UI', 9))

    def _on_canvas_zoom(self, event, canvas):
        """处理 Canvas 图片缩放：Ctrl+滚轮放大/缩小，两张图片同步缩放"""
        # 只在按住 Ctrl 键时响应
        if not (event.state & 0x4):  # Ctrl 键的状态位
            return

        # 检查是否有原始图片
        if canvas.original_img is None:
            return

        # 阻止事件继续传播，避免触发滚动条
        event_break = getattr(event, 'widget', None)
        if event_break:
            try:
                event_break.update_idletasks()
            except:
                pass

        # 计算缩放增量（每次滚轮约5%）
        delta = event.delta / 120
        zoom_factor = 1.05 ** delta

        # 更新缩放比例（限制在 0.3x ~ 5x 之间）
        new_scale = max(0.3, min(5.0, canvas.scale_x * zoom_factor))

        # 找到当前图片所属的组，实现同步缩放
        target_canvases = [canvas]
        for gi, (canvas_a, canvas_b) in self._group_image_pairs.items():
            if canvas_a == canvas or canvas_b == canvas:
                if canvas_a != canvas:
                    target_canvases.append(canvas_a)
                if canvas_b != canvas:
                    target_canvases.append(canvas_b)
                break

        # 对所有目标图片应用相同的缩放
        for target_canvas in target_canvases:
            if target_canvas.original_img is None:
                continue
            
            target_canvas.scale_x = new_scale
            target_canvas.scale_y = new_scale

            # 根据新比例缩放图片
            orig_w, orig_h = target_canvas.original_img.size
            new_w = int(orig_w * new_scale)
            new_h = int(orig_h * new_scale)

            # 使用高质量缩放
            scaled_img = target_canvas.original_img.resize((new_w, new_h), Image.LANCZOS)
            if scaled_img.mode != 'RGB':
                scaled_img = scaled_img.convert('RGB')

            # 更新显示
            photo = ImageTk.PhotoImage(scaled_img)
            target_canvas.photo = photo
            
            # 计算居中偏移
            canvas_w = 450  # 固定画布宽度
            canvas_h = 340  # 固定画布高度
            offset_x = max(0, (canvas_w - new_w) // 2)
            offset_y = max(0, (canvas_h - new_h) // 2)
            
            target_canvas.offset_x = offset_x
            target_canvas.offset_y = offset_y
            
            # 更新画布
            target_canvas.delete(tk.ALL)
            target_canvas.image_id = target_canvas.create_image(offset_x, offset_y, anchor=tk.NW, image=photo)

    def _mark_all_not_dup(self):
        """快捷: 将所有组标记为不重复"""
        for var in self._decision_vars:
            var.set("not_dup")

    def _confirm(self):
        """根据用户判定，写入 is_duplicate/duplicate_of 到 confirmed_tickets"""
        for gi, (ia, ib, reason, level) in enumerate(self.pairs):
            decision = self._decision_vars[gi].get()
            ta, tb = self.tickets[ia], self.tickets[ib]

            if decision == "a_dup":
                ta["is_duplicate"] = True
                ta["duplicate_of"] = tb.get("original_filename", "")
                ta["notes"] = f"重复(与{tb.get('original_filename', '')}重复)"
            elif decision == "b_dup":
                tb["is_duplicate"] = True
                tb["duplicate_of"] = ta.get("original_filename", "")
                tb["notes"] = f"重复(与{ta.get('original_filename', '')}重复)"
            # "not_dup" → 不做任何标记

        self._cleanup()
        self.top.destroy()

    def _cleanup(self):
        """解绑全局鼠标滚轮事件，避免窗口关闭后残留"""
        try:
            # 释放 grab，避免影响其他窗口
            self.top.grab_release()
        except tk.TclError:
            pass
        try:
            # 使用简单的解绑方式，避免绑定ID问题
            self.top.unbind_all("<MouseWheel>")
        except tk.TclError:
            pass


class TripPeriodDialog:
    """出差周期设置弹窗"""
    def __init__(self, parent, existing_periods=None, tickets=None):
        self.result = None
        self.top = tk.Toplevel(parent)
        self.top.title("出差周期设置")
        self.top.geometry("800x680+300+120")
        self.top.configure(bg='#f5f6f8')
        self.top.resizable(True, True)
        # 启用最大化/最小化按钮（不使用 transient，避免成为子窗口）
        self.top.attributes('-toolwindow', False)  # Windows 下显示标准窗口控件
        self.top.state('zoomed')  # 默认最大化

        self.bg_main = '#f5f6f8'
        self.bg_card = '#ffffff'
        self.primary = '#1677ff'
        self.periods = list(existing_periods) if existing_periods else []
        self.period_rows = []
        self.tickets = list(tickets) if tickets else []

        self.create_widgets()

    def create_widgets(self):
        # ===== 票据信息参考区域（放在最上面，占满宽度） =====
        self._create_ticket_reference()

        # 标题区域（居中显示）
        tk.Label(self.top, text="设置出差周期", font=('Microsoft YaHei UI', 16, 'bold'),
                 bg=self.bg_main, fg=self.primary).pack(pady=(15, 5))
        tk.Label(self.top, text="票据将按日期自动归入对应出差周期", font=('Microsoft YaHei UI', 10),
                 bg=self.bg_main, fg='#999999').pack(pady=(0, 15))

        # 出差周期表头（在可滚动区域内顶部）
        # 可滚动区域（包含表头和内容）
        container = tk.Frame(self.top, bg=self.bg_main, bd=1, relief='solid',
                            highlightbackground='#d9d9d9', highlightthickness=1,
                            height=210)  # 固定高度为210像素
        container.pack(fill=tk.X, padx=15, pady=(0, 15), side=tk.TOP)
        container.pack_propagate(False)  # 防止子控件改变容器大小
        
        # 表头（固定在 Canvas 外部，不随内容滚动）
        header_frame = tk.Frame(container, bg=self.bg_main)
        header_frame.pack(pady=(5, 2))
        tk.Label(header_frame, text="序号", width=10, font=('Microsoft YaHei UI', 10, 'bold'),
                 bg=self.bg_main, fg='#666').pack(side=tk.LEFT)
        tk.Label(header_frame, text="开始日期", width=30, font=('Microsoft YaHei UI', 10, 'bold'),
                 bg=self.bg_main, fg='#666').pack(side=tk.LEFT, padx=(0, 5))
        tk.Label(header_frame, text="结束日期", width=30, font=('Microsoft YaHei UI', 10, 'bold'),
                 bg=self.bg_main, fg='#666').pack(side=tk.LEFT, padx=(0, 5))
        tk.Label(header_frame, text="天数", width=10, font=('Microsoft YaHei UI', 10, 'bold'),
                 bg=self.bg_main, fg='#666').pack(side=tk.LEFT, padx=(0, 5))
        
        self.period_canvas = tk.Canvas(container, bg=self.bg_main, highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=self.period_canvas.yview)
        
        # 将 Canvas 和 Scrollbar 添加到布局中
        self.period_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.scroll_frame = tk.Frame(self.period_canvas, bg=self.bg_main)

        self.scroll_frame.bind("<Configure>",
            lambda e: self.period_canvas.configure(scrollregion=self.period_canvas.bbox("all")))
        
        # 使用 center anchor 实现水平居中
        self._canvas_window = self.period_canvas.create_window((0, 0), window=self.scroll_frame, anchor="n")
        self.period_canvas.configure(yscrollcommand=scrollbar.set)

        # 监听 Canvas 宽度变化，动态居中内容
        def _center_content(e):
            canvas_width = e.width
            # 将窗口位置设置为 Canvas 中心
            self.period_canvas.coords(self._canvas_window, canvas_width // 2, 0)
        self.period_canvas.bind("<Configure>", _center_content)

        # 初始化时立即居中
        self.top.update_idletasks()
        canvas_width = self.period_canvas.winfo_width()
        if canvas_width > 1:
            self.period_canvas.coords(self._canvas_window, canvas_width // 2, 0)
        
        # 为出差周期区域绑定鼠标滚轮事件（只在鼠标位于该区域时响应）
        def _on_period_scroll(event):
            # 向上滚动 event.delta > 0，向下滚动 event.delta < 0
            if event.delta > 0:
                self.period_canvas.yview_scroll(-1, "units")
            else:
                self.period_canvas.yview_scroll(1, "units")
            return "break"  # 阻止事件传播
        
        # 绑定到出差周期区域的各个组件
        container.bind('<Enter>', lambda e: container.focus_set())
        container.bind('<MouseWheel>', _on_period_scroll)
        header_frame.bind('<MouseWheel>', _on_period_scroll)
        self.period_canvas.bind('<MouseWheel>', _on_period_scroll)
        self.scroll_frame.bind('<MouseWheel>', _on_period_scroll)

        # 已有周期
        for p in self.periods:
            self._add_period_row(p.get("start", ""), p.get("end", ""))

        # 底部按钮 - 使用 grid 布局确保可见
        bottom_frame = tk.Frame(self.top, bg=self.bg_main)
        bottom_frame.pack(fill=tk.X, side=tk.BOTTOM, padx=15, pady=(10, 15))

        tk.Button(bottom_frame, text="清空所有", command=self.clear_all,
                  bg='#fff2f0', fg='#ff4d4f', font=('Microsoft YaHei UI', 9),
                  bd=0, relief='flat', padx=12, pady=6, cursor='hand2').pack(side=tk.LEFT)

        tk.Button(bottom_frame, text="取消", command=self.cancel,
                  bg='#f0f0f0', fg='#666666', font=('Microsoft YaHei UI', 9),
                  bd=0, relief='flat', padx=15, pady=6, cursor='hand2').pack(side=tk.RIGHT, padx=(8, 0))
        tk.Button(bottom_frame, text="确定", command=self.confirm,
                  bg=self.primary, fg='#ffffff', font=('Microsoft YaHei UI', 9, 'bold'),
                  bd=0, relief='flat', padx=20, pady=6, cursor='hand2').pack(side=tk.RIGHT, padx=(0, 4))
        tk.Button(bottom_frame, text="+ 添加出差周期", command=self.add_period,
                  bg='#e6f4ff', fg=self.primary, font=('Microsoft YaHei UI', 9),
                  bd=0, relief='flat', padx=12, pady=6, cursor='hand2').pack(side=tk.RIGHT, padx=(0, 8))

    def _create_ticket_reference(self):
        """创建票据信息参考区域，显示交通和住宿票据的关键信息"""
        ticket_frame = tk.Frame(self.top, bg=self.bg_card, bd=1, relief='solid',
                               highlightbackground='#e8e8e8', highlightthickness=1,
                               height=310)  # 固定高度为310像素
        ticket_frame.pack(fill=tk.X, padx=15, pady=(0, 10))
        ticket_frame.pack_propagate(False)  # 防止子控件改变容器大小
        
        # 区域标题 - 居中显示
        header = tk.Frame(ticket_frame, bg='#e6f4ff')
        header.pack(fill=tk.X)
        tk.Label(header, text=" 票据信息参考  （交通/住宿票据，帮助设置出差周期）",
                 font=('Microsoft YaHei UI', 12, 'bold'), bg='#e6f4ff', fg=self.primary,
                 justify='center').pack(pady=8)
        
        # 筛选交通和住宿票据
        transport_categories = ['交通费', '交通补贴']
        accommodation_categories = ['住宿费', '住宿补贴']
        
        relevant_tickets = []
        for ticket in self.tickets:
            category = ticket.get('cost_category', '').strip()
            if category in transport_categories or category in accommodation_categories:
                # 排除重复票据
                if not ticket.get('is_duplicate', False):
                    relevant_tickets.append(ticket)
        
        # 如果没有相关票据，显示提示
        if not relevant_tickets:
            tk.Label(ticket_frame, text=" 暂无交通/住宿票据数据", font=('Microsoft YaHei UI', 10),
                     bg=self.bg_card, fg='#999').pack(pady=10)
            return
        
        # 固定表头（放在滚动区域外面，滚动时不动）
        header_frame = tk.Frame(ticket_frame, bg='#e8e8e8', highlightbackground='#d0d0d0', highlightthickness=1)
        header_frame.pack(fill=tk.X, padx=10, pady=(5, 2))
        
        # 日期（统一宽度12）
        tk.Label(header_frame, text='日期', font=('Microsoft YaHei UI', 11, 'bold'),
                 bg='#e8e8e8', fg='#333', width=12, anchor='w').pack(side=tk.LEFT, padx=(0, 10))
        # 票据类型（统一宽度12）
        tk.Label(header_frame, text='票据类型', font=('Microsoft YaHei UI', 11, 'bold'),
                 bg='#e8e8e8', fg='#333', width=12, anchor='w').pack(side=tk.LEFT, padx=(0, 10))
        # 出发地（统一宽度12）
        tk.Label(header_frame, text='出发地', font=('Microsoft YaHei UI', 11, 'bold'),
                 bg='#e8e8e8', fg='#333', width=12, anchor='w').pack(side=tk.LEFT, padx=(0, 10))
        # 目的地（统一宽度12）
        tk.Label(header_frame, text='目的地', font=('Microsoft YaHei UI', 11, 'bold'),
                 bg='#e8e8e8', fg='#333', width=12, anchor='w').pack(side=tk.LEFT, padx=(0, 10))
        # 金额（统一宽度12）
        tk.Label(header_frame, text='金额', font=('Microsoft YaHei UI', 11, 'bold'),
                 bg='#e8e8e8', fg='#333', width=12, anchor='w').pack(side=tk.LEFT, padx=(0, 10))
        # 住宿地（3倍统一宽度=36）
        tk.Label(header_frame, text='住宿地', font=('Microsoft YaHei UI', 11, 'bold'),
                 bg='#e8e8e8', fg='#333', width=36, anchor='w').pack(side=tk.LEFT)
        
        # 添加滚动条容器
        scroll_container = tk.Frame(ticket_frame, bg=self.bg_card)
        scroll_container.pack(fill=tk.BOTH, expand=True)
        self.ticket_scroll_container = scroll_container  # 供全局滚轮事件判断区域用
        
        # 创建滚动条
        scrollbar = tk.Scrollbar(scroll_container, orient=tk.VERTICAL)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 创建画布用于滚动
        self.ticket_canvas = tk.Canvas(scroll_container, bg=self.bg_card, yscrollcommand=scrollbar.set,
                          width=740, height=200)
        self.ticket_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.ticket_canvas.yview)
        
        # 在画布内创建内容框架
        content_wrapper = tk.Frame(self.ticket_canvas, bg=self.bg_card)
        self.ticket_canvas.create_window((0, 0), window=content_wrapper, anchor=tk.NW)
        
        # 表格内容（不含表头，表头已固定在外面）
        content_frame = tk.Frame(content_wrapper, bg=self.bg_card)
        content_frame.pack(fill=tk.X, padx=10)
        
        # 按日期排序
        relevant_tickets.sort(key=lambda t: t.get('date', '') or '')
        
        for ticket in relevant_tickets:
            row = tk.Frame(content_frame, bg=self.bg_card, highlightbackground='#f0f0f0', highlightthickness=1)
            row.pack(fill=tk.X, pady=2)
            
            date = ticket.get('date', '-')[:10]
            cost_cat = ticket.get('cost_category', '')
            # 票据类型：零星采购为空，其他类别默认使用费用类别
            ticket_type = ticket.get('ticket_type', '')
            if not ticket_type and cost_cat and cost_cat != '零星采购':
                ticket_type = cost_cat
            elif not ticket_type:
                ticket_type = '-'  # 零星采购或其他情况保持为空
            
            if cost_cat in transport_categories:
                from_loc = ticket.get('departure', ticket.get('from_location', ticket.get('from', '-')))
                to_loc = ticket.get('destination', ticket.get('to_location', ticket.get('to', '-')))
                hotel_loc = '-'
            else:
                # 住宿票：出发地和目的地都显示'-'，只在住宿地列显示地址
                from_loc = '-'
                to_loc = '-'
                hotel_loc = ticket.get('location', '-')[:30]  # 限制长度
            
            amount = f"{ticket.get('amount', '0')}"
            
            # 日期（统一宽度12）
            lbl_date = tk.Label(row, text=date, font=('Microsoft YaHei UI', 11),
                     bg=self.bg_card, fg='#333', width=12, anchor='w')
            lbl_date.pack(side=tk.LEFT, padx=(0, 10))
            # 票据类型（统一宽度12）
            lbl_type = tk.Label(row, text=ticket_type, font=('Microsoft YaHei UI', 11),
                     bg=self.bg_card, fg='#333', width=12, anchor='w')
            lbl_type.pack(side=tk.LEFT, padx=(0, 10))
            # 出发地（统一宽度12）
            lbl_from = tk.Label(row, text=from_loc, font=('Microsoft YaHei UI', 11),
                     bg=self.bg_card, fg='#333', width=12, anchor='w')
            lbl_from.pack(side=tk.LEFT, padx=(0, 10))
            # 目的地（统一宽度12）
            lbl_to = tk.Label(row, text=to_loc, font=('Microsoft YaHei UI', 11),
                     bg=self.bg_card, fg='#333', width=12, anchor='w')
            lbl_to.pack(side=tk.LEFT, padx=(0, 10))
            # 金额（统一宽度12）
            lbl_amount = tk.Label(row, text=amount, font=('Microsoft YaHei UI', 11),
                     bg=self.bg_card, fg=self.primary, width=12, anchor='w')
            lbl_amount.pack(side=tk.LEFT, padx=(0, 10))
            # 住宿地（3倍统一宽度=36）
            lbl_hotel = tk.Label(row, text=hotel_loc, font=('Microsoft YaHei UI', 11),
                     bg=self.bg_card, fg='#666', width=36, anchor='w')
            lbl_hotel.pack(side=tk.LEFT)
            
            # 为该行的所有组件绑定滚轮事件
            def _on_ticket_scroll(event):
                if event.delta > 0:
                    self.ticket_canvas.yview_scroll(-1, "units")
                else:
                    self.ticket_canvas.yview_scroll(1, "units")
                return "break"
            
            row.bind('<MouseWheel>', _on_ticket_scroll)
            lbl_date.bind('<MouseWheel>', _on_ticket_scroll)
            lbl_type.bind('<MouseWheel>', _on_ticket_scroll)
            lbl_from.bind('<MouseWheel>', _on_ticket_scroll)
            lbl_to.bind('<MouseWheel>', _on_ticket_scroll)
            lbl_amount.bind('<MouseWheel>', _on_ticket_scroll)
            lbl_hotel.bind('<MouseWheel>', _on_ticket_scroll)
        
        # 更新画布滚动区域
        content_wrapper.update_idletasks()
        self.ticket_canvas.config(scrollregion=self.ticket_canvas.bbox("all"))
        
        # 为票据区域绑定鼠标滚轮事件（只在鼠标位于该区域时响应）
        def _on_ticket_scroll(event):
            # 检查鼠标是否在票据区域内
            widget = event.widget
            # 向上滚动 event.delta > 0，向下滚动 event.delta < 0
            if event.delta > 0:
                self.ticket_canvas.yview_scroll(-1, "units")
            else:
                self.ticket_canvas.yview_scroll(1, "units")
            return "break"  # 阻止事件传播
        
        # 绑定到票据区域的各个组件
        ticket_frame.bind('<Enter>', lambda e: ticket_frame.focus_set())
        ticket_frame.bind('<MouseWheel>', _on_ticket_scroll)
        header.bind('<MouseWheel>', _on_ticket_scroll)
        header_frame.bind('<MouseWheel>', _on_ticket_scroll)
        scroll_container.bind('<MouseWheel>', _on_ticket_scroll)
        self.ticket_canvas.bind('<MouseWheel>', _on_ticket_scroll)
        content_wrapper.bind('<MouseWheel>', _on_ticket_scroll)
        content_frame.bind('<MouseWheel>', _on_ticket_scroll)

    def _add_period_row(self, start_val="", end_val=""):
        row_data = {}
        row_frame = tk.Frame(self.scroll_frame, bg=self.bg_card, bd=1, relief='flat',
                             highlightbackground='#e0e0e0', highlightthickness=1)
        row_frame.pack(pady=2, ipady=4)

        idx = len(self.period_rows) + 1
        row_data['idx_label'] = tk.Label(row_frame, text=str(idx), width=10,
                                          font=('Microsoft YaHei UI', 11),
                                          bg=self.bg_card, fg='#333', anchor='center')
        row_data['idx_label'].pack(side=tk.LEFT)

        row_data['start_entry'] = tk.Entry(row_frame, width=25, font=('Arial', 11),
                                            bd=0, bg='#fafafa', highlightthickness=1,
                                            highlightcolor=self.primary, highlightbackground='#d9d9d9',
                                            justify='center')
        row_data['start_entry'].pack(side=tk.LEFT, padx=(5, 3), ipady=3)
        row_data['start_entry'].insert(0, start_val)

        # 开始日期日历按钮 — 选中后自动填充结束日期+1天
        cal_btn1 = tk.Button(row_frame, text="📅", width=3, bd=0, bg=self.bg_card,
                              cursor='hand2', font=('Arial', 10),
                              command=lambda: show_calendar_popup(
                                  self.top, row_data['start_entry'],
                                  companion_entry=row_data['end_entry'],
                                  on_date_selected=lambda: self._on_calendar_selected(row_data, is_start=True)))
        cal_btn1.pack(side=tk.LEFT)

        row_data['end_entry'] = tk.Entry(row_frame, width=25, font=('Arial', 11),
                                          bd=0, bg='#fafafa', highlightthickness=1,
                                          highlightcolor=self.primary, highlightbackground='#d9d9d9',
                                          justify='center')
        row_data['end_entry'].pack(side=tk.LEFT, padx=(8, 3), ipady=3)
        row_data['end_entry'].insert(0, end_val)

        # 结束日期日历按钮
        cal_btn2 = tk.Button(row_frame, text="📅", width=3, bd=0, bg=self.bg_card,
                              cursor='hand2', font=('Arial', 10),
                              command=lambda: show_calendar_popup(
                                  self.top, row_data['end_entry'],
                                  on_date_selected=lambda: self._on_calendar_selected(row_data, is_start=False)))
        cal_btn2.pack(side=tk.LEFT)

        # 天数（自动计算）
        days_text = self._calc_days(start_val, end_val)
        row_data['days_label'] = tk.Label(row_frame, text=days_text, width=10,
                                           font=('Microsoft YaHei UI', 11),
                                           bg=self.bg_card, fg=self.primary, anchor='center')
        row_data['days_label'].pack(side=tk.LEFT, padx=(5, 0))

        # 删除按钮
        row_data['frame'] = row_frame
        tk.Button(row_frame, text="✕", width=3, bd=0, bg=self.bg_card,
                  fg='#ff4d4f', cursor='hand2', font=('Arial', 10, 'bold'),
                  command=lambda r=row_data: self._remove_row(r)).pack(side=tk.RIGHT, padx=5)

        # 绑定事件：按键释放 → 自动格式化日期 + 更新天数
        def _on_date_input(event, r=row_data):
            # 格式化当前编辑的 Entry
            format_date_auto(event.widget)
            self._update_days(r)

        row_data['start_entry'].bind('<KeyRelease>', _on_date_input)
        row_data['end_entry'].bind('<KeyRelease>', _on_date_input)

        # 开始日期回车/失去焦点：格式化 + 自动填充结束日期+1天 + 约束检查
        def _on_start_input(event, r=row_data):
            format_date_auto(event.widget)
            start_text = r['start_entry'].get().strip()
            end_text = r['end_entry'].get().strip()
            
            if start_text and not end_text:
                try:
                    sd = parse_flexible_date(start_text)
                    next_day = sd + datetime.timedelta(days=1)
                    r['end_entry'].delete(0, tk.END)
                    r['end_entry'].insert(0, next_day.strftime('%Y-%m-%d'))
                except ValueError:
                    pass
            # 约束：结束日期不能小于开始日期
            try:
                if start_text and end_text:
                    sd = parse_flexible_date(start_text)
                    ed = parse_flexible_date(end_text)
                    if ed < sd:
                        r['end_entry'].delete(0, tk.END)
                        r['end_entry'].insert(0, sd.strftime('%Y-%m-%d'))
            except (ValueError, tk.TclError, AttributeError):
                pass
            # 约束：下一行开始日期不能小于当前行结束日期
            self._enforce_next_start_constraint(r)
            self._update_days(r)

        row_data['start_entry'].bind('<Return>', _on_start_input)
        row_data['start_entry'].bind('<FocusOut>', _on_start_input)

        # 结束日期回车/失去焦点：格式化 + 约束检查
        def _on_end_input(event, r=row_data):
            format_date_auto(event.widget)
            start_text = r['start_entry'].get().strip()
            end_text = r['end_entry'].get().strip()
            
            # 约束：结束日期不能小于开始日期
            try:
                if start_text and end_text:
                    sd = parse_flexible_date(start_text)
                    ed = parse_flexible_date(end_text)
                    if ed < sd:
                        r['end_entry'].delete(0, tk.END)
                        r['end_entry'].insert(0, sd.strftime('%Y-%m-%d'))
            except (ValueError, tk.TclError, AttributeError):
                pass
            # 约束：下一行开始日期不能小于当前行结束日期
            self._enforce_next_start_constraint(r)
            self._update_days(r)

        row_data['end_entry'].bind('<Return>', _on_end_input)
        row_data['end_entry'].bind('<FocusOut>', _on_end_input)

        self.period_rows.append(row_data)
        
        # 为新添加的行绑定滚轮事件
        def _on_period_scroll(event):
            if event.delta > 0:
                self.period_canvas.yview_scroll(-1, "units")
            else:
                self.period_canvas.yview_scroll(1, "units")
            return "break"
        
        row_frame.bind('<MouseWheel>', _on_period_scroll)
        row_data['idx_label'].bind('<MouseWheel>', _on_period_scroll)
        row_data['start_entry'].bind('<MouseWheel>', _on_period_scroll)
        row_data['end_entry'].bind('<MouseWheel>', _on_period_scroll)
        row_data['days_label'].bind('<MouseWheel>', _on_period_scroll)
        cal_btn1.bind('<MouseWheel>', _on_period_scroll)
        cal_btn2.bind('<MouseWheel>', _on_period_scroll)
        
        # 刷新布局，确保新行显示并触发 scrollregion 更新
        self.top.update_idletasks()

    def _calc_days(self, start_str, end_str):
        try:
            s = parse_flexible_date(start_str)
            e = parse_flexible_date(end_str)
            return str((e - s).days + 1)
        except (ValueError, TypeError):
            return ""

    def _update_days(self, row_data):
        start = row_data['start_entry'].get().strip()
        end = row_data['end_entry'].get().strip()
        days = self._calc_days(start, end)
        row_data['days_label'].config(text=days)

    def _enforce_next_start_constraint(self, row_data):
        """约束：下一行开始日期不能小于当前行结束日期+1天
        如果下一行已有内容且违反约束，自动调整下一行的开始日期
        """
        try:
            idx = self.period_rows.index(row_data)
        except ValueError:
            return
        # 仅对非最后一行检查下一行
        if idx >= len(self.period_rows) - 1:
            return
        current_end_text = row_data['end_entry'].get().strip()
        if not current_end_text:
            return
        try:
            current_end = parse_flexible_date(current_end_text)
        except (ValueError, TypeError):
            return
        next_row = self.period_rows[idx + 1]
        next_start_text = next_row['start_entry'].get().strip()
        if not next_start_text:
            return
        try:
            next_start = parse_flexible_date(next_start_text)
        except (ValueError, TypeError):
            return
        # 下一行开始日期必须大于等于当前行结束日期+1天
        if next_start < current_end:
            new_next_start = current_end + datetime.timedelta(days=1)
            new_next_start_str = new_next_start.strftime('%Y-%m-%d')
            next_row['start_entry'].delete(0, tk.END)
            next_row['start_entry'].insert(0, new_next_start_str)
            # 触发下一行的天数更新
            self._update_days(next_row)

    def _on_calendar_selected(self, row_data, is_start=True):
        """日历选择日期后的回调：执行约束检查和天数刷新
        Args:
            row_data: 当前行数据
            is_start: 是否是开始日期（True=开始日期，False=结束日期）
        """
        start_text = row_data['start_entry'].get().strip()
        end_text = row_data['end_entry'].get().strip()
        # 约束：结束日期不能小于开始日期
        try:
            if start_text and end_text:
                sd = parse_flexible_date(start_text)
                ed = parse_flexible_date(end_text)
                if ed < sd:
                    row_data['end_entry'].delete(0, tk.END)
                    row_data['end_entry'].insert(0, sd.strftime('%Y-%m-%d'))
        except (ValueError, tk.TclError, AttributeError):
            pass
        # 约束：下一行开始日期不能小于当前行结束日期
        self._enforce_next_start_constraint(row_data)
        # 刷新天数
        self._update_days(row_data)

    def _remove_row(self, row_data):
        row_data['frame'].destroy()
        self.period_rows.remove(row_data)
        self._renumber()

    def _renumber(self):
        for i, row_data in enumerate(self.period_rows):
            row_data['idx_label'].config(text=str(i + 1))

    def add_period(self):
        self._add_period_row()

    def clear_all(self):
        for row_data in self.period_rows[:]:
            row_data['frame'].destroy()
        self.period_rows.clear()

    def confirm(self):
        periods = []
        try:
            for i, row_data in enumerate(self.period_rows):
                # 先格式化输入
                try:
                    format_date_auto(row_data['start_entry'])
                    format_date_auto(row_data['end_entry'])
                except (tk.TclError, Exception):
                    pass
                start = row_data['start_entry'].get().strip()
                end = row_data['end_entry'].get().strip()
                if start and end:
                    try:
                        s = parse_flexible_date(start)
                        e = parse_flexible_date(end)
                        
                        if e >= s:
                            # 统一存储为 YYYY-MM-DD 格式
                            s_str = s.strftime('%Y-%m-%d')
                            e_str = e.strftime('%Y-%m-%d')
                            periods.append({
                                "index": i + 1,
                                "start": s_str,
                                "end": e_str,
                                "days": (e - s).days + 1,
                            })
                    except (ValueError, TypeError, AttributeError):
                        pass
            self.result = periods
        except Exception as e:
            self.result = None
            print(f"[TripPeriodDialog.confirm] 出错: {e}")
        finally:
            # 确保窗口被销毁，否则 wait_window 会永久阻塞
            try:
                self.top.destroy()
            except tk.TclError:
                pass

    def cancel(self):
        self.result = None
        try:
            self.top.destroy()
        except tk.TclError:
            pass


class SettingsDialog:
    def __init__(self, parent, config: Dict):
        self.config = config.copy()
        self.result = None
        self._vehicle_usage_mode = self.config.get('vehicle_usage_mode', False)
        self.top = tk.Toplevel(parent)
        self.top.title("")
        self.top.geometry("580x500+280+60")
        self.top.transient(parent)
        self.top.grab_set()
        self.top.configure(bg='#f0f2f5')
        self.top.resizable(True, True)

        self.primary = '#1677ff'
        self.primary_hover = '#4096ff'
        self.bg_card = '#ffffff'
        self.text_main = '#333333'
        self.text_secondary = '#888888'
        self.text_hint = '#aaaaaa'

        self.create_widgets()

    def create_widgets(self):
        # 顶部标题栏
        title_bar = tk.Frame(self.top, bg=self.primary, height=52)
        title_bar.pack(fill=tk.X)
        title_bar.pack_propagate(False)
        tk.Label(title_bar, text="系统设置", bg=self.primary, fg='white',
                 font=('Microsoft YaHei UI', 14, 'bold')).pack(side=tk.LEFT, padx=24, pady=12)

        # 卡片主体
        card = tk.Frame(self.top, bg=self.bg_card, bd=0)
        card.pack(fill=tk.BOTH, padx=20, pady=(20, 0))

        # ---- OCR 配置区块 ----
        ocr_title_row = tk.Frame(card, bg=self.bg_card)
        ocr_title_row.pack(fill=tk.X, padx=24, pady=(20, 6))
        tk.Label(ocr_title_row, text="百度云 OCR 配置", bg=self.bg_card, fg=self.primary,
                 font=('Microsoft YaHei UI', 11, 'bold')).pack(side=tk.LEFT)
        # 申请方法超链接
        apply_link = tk.Label(ocr_title_row, text="申请方法", bg=self.bg_card, fg='#1677ff',
                              font=('Microsoft YaHei UI', 9, 'underline'), cursor='hand2')
        apply_link.pack(side=tk.LEFT, padx=(12, 0))
        apply_link.bind('<Button-1>', lambda e: self._open_ocr_guide())
        tk.Label(card, text="用于识别票据图片中的文字信息", bg=self.bg_card, fg=self.text_hint,
                 font=('Microsoft YaHei UI', 9)).pack(anchor='w', padx=24, pady=(0, 14))

        # API Key
        row1 = tk.Frame(card, bg=self.bg_card)
        row1.pack(fill=tk.X, padx=24)
        tk.Label(row1, text="API Key", bg=self.bg_card, fg=self.text_secondary,
                 font=('Microsoft YaHei UI', 10), width=10, anchor='w').pack(side=tk.LEFT, padx=(0, 10))
        self.api_key_entry = tk.Entry(row1, font=('Consolas', 10), bd=1, relief='solid',
                                       highlightthickness=0)
        self.api_key_entry.insert(0, self.config.get('api_key', ''))
        self.api_key_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=4)

        # Secret Key
        row2 = tk.Frame(card, bg=self.bg_card)
        row2.pack(fill=tk.X, padx=24, pady=(12, 0))
        tk.Label(row2, text="Secret Key", bg=self.bg_card, fg=self.text_secondary,
                 font=('Microsoft YaHei UI', 10), width=10, anchor='w').pack(side=tk.LEFT, padx=(0, 10))
        self.secret_key_entry = tk.Entry(row2, font=('Consolas', 10), bd=1, relief='solid',
                                          highlightthickness=0)
        self.secret_key_entry.insert(0, self.config.get('secret_key', ''))
        self.secret_key_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=4)

        # 恢复默认按钮
        reset_btn = tk.Button(row2, text="恢复默认", command=self._reset_ocr_keys,
                              bg='#f0f0f0', fg='#666', font=('Microsoft YaHei UI', 8),
                              bd=0, relief='flat', padx=8, pady=2, cursor='hand2')
        reset_btn.pack(side=tk.LEFT, padx=(8, 0))

        # 分隔线
        sep = tk.Frame(card, bg='#e8e8e8', height=1)
        sep.pack(fill=tk.X, padx=24, pady=(18, 14))

        # ---- 补贴配置 ----
        tk.Label(card, text="出差补贴标准", bg=self.bg_card, fg=self.primary,
                 font=('Microsoft YaHei UI', 11, 'bold')).pack(anchor='w', padx=24, pady=(0, 4))

        row3 = tk.Frame(card, bg=self.bg_card)
        row3.pack(fill=tk.X, padx=24, pady=(10, 0))
        tk.Label(row3, text="每日补贴", bg=self.bg_card, fg=self.text_secondary,
                 font=('Microsoft YaHei UI', 10), width=10, anchor='w').pack(side=tk.LEFT, padx=(0, 10))
        self.subsidy_entry = tk.Entry(row3, font=('Microsoft YaHei UI', 12), bd=1, relief='solid',
                                       width=8, justify='center', highlightthickness=0)
        self.subsidy_entry.insert(0, str(int(self.config.get('daily_subsidy', 60))))
        self.subsidy_entry.pack(side=tk.LEFT, ipady=3)
        tk.Label(row3, text="元 / 天", bg=self.bg_card, fg=self.text_secondary,
                 font=('Microsoft YaHei UI', 10)).pack(side=tk.LEFT, padx=(8, 0))

        # ---- OCR 强制开关 ----
        row4 = tk.Frame(card, bg=self.bg_card)
        row4.pack(fill=tk.X, padx=24, pady=(16, 0))
        self.force_ocr_var = tk.BooleanVar(value=self.config.get('force_ocr', True))
        self.force_ocr_check = tk.Checkbutton(
            row4,
            text="强制使用OCR识别（关闭则优先读取PDF内嵌文字）",
            variable=self.force_ocr_var,
            bg=self.bg_card,
            fg=self.text_secondary,
            font=('Microsoft YaHei UI', 10),
            activebackground=self.bg_card,
            selectcolor=self.bg_card,
            cursor='hand2',
        )
        self.force_ocr_check.pack(anchor='w')

        # ---- 车辆使用费模式 ----
        row5 = tk.Frame(card, bg=self.bg_card)
        row5.pack(fill=tk.X, padx=24, pady=(8, 0))
        self.vehicle_usage_var = tk.BooleanVar(value=self._vehicle_usage_mode)
        self.vehicle_usage_check = tk.Checkbutton(
            row5,
            text="车辆使用费报销模式（所有票据统一归为交通费/其他，Excel不计算出差天数）",
            variable=self.vehicle_usage_var,
            bg=self.bg_card,
            fg=self.text_secondary,
            font=('Microsoft YaHei UI', 10),
            activebackground=self.bg_card,
            selectcolor=self.bg_card,
            cursor='hand2',
        )
        self.vehicle_usage_check.pack(anchor='w')

        # ---- 底部按钮 ----
        btn_frame = tk.Frame(self.top, bg='#f0f2f5')
        btn_frame.pack(fill=tk.X, padx=20, pady=(16, 16))

        cancel_btn = tk.Button(btn_frame, text="取 消", command=self.cancel,
                                bg='white', fg=self.text_secondary, font=('Microsoft YaHei UI', 10),
                                bd=1, relief='solid', padx=24, pady=6, cursor='hand2',
                                highlightbackground='#d9d9d9', activebackground='#f5f5f5')
        cancel_btn.pack(side=tk.RIGHT, padx=(8, 4))

        save_btn = tk.Button(btn_frame, text="保 存", command=self.save,
                              bg=self.primary, fg='white', font=('Microsoft YaHei UI', 10, 'bold'),
                              bd=0, relief='flat', padx=28, pady=6, cursor='hand2',
                              activebackground=self.primary_hover)
        save_btn.pack(side=tk.RIGHT, padx=4)

    def save(self):
        self.config['api_key'] = self.api_key_entry.get().strip()
        self.config['secret_key'] = self.secret_key_entry.get().strip()
        try:
            self.config['daily_subsidy'] = int(float(self.subsidy_entry.get().strip()))
        except:
            self.config['daily_subsidy'] = 60
        self.config['force_ocr'] = self.force_ocr_var.get()
        self.config['vehicle_usage_mode'] = self.vehicle_usage_var.get()
        # 保存前清除 vehicle_usage_mode（不持久化到配置文件）
        config_to_save = self.config.copy()
        config_to_save['vehicle_usage_mode'] = False
        self.result = self.config
        save_config(config_to_save)  # 用清除后的版本写盘
        self.top.destroy()

    def _reset_ocr_keys(self):
        """恢复系统自带的 OCR API Key 和 Secret Key"""
        default_config = load_config()  # load_config 在无配置文件时返回默认值
        # 获取硬编码的默认值
        default_api_key = "T6sO4nrQIzu32hRAR7HElq4w"
        default_secret_key = "HdobteG7IRMZW0Sd9f89PLSl7X0B3qeA"
        self.api_key_entry.delete(0, tk.END)
        self.api_key_entry.insert(0, default_api_key)
        self.secret_key_entry.delete(0, tk.END)
        self.secret_key_entry.insert(0, default_secret_key)

    def _open_ocr_guide(self):
        """打开 OCR 申请方法说明页面（每次点击强制用内嵌模板覆盖写盘，确保是最新版本）"""
        ensure_data_dir()
        guide_path = os.path.join(DATA_DIR, OCR_GUIDE_FILE)

        guide_html = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>百度云OCR申请方法</title>
<style>
body { font-family: 'Microsoft YaHei UI', sans-serif; max-width: 700px; margin: 30px auto; padding: 0 20px; color: #333; line-height: 1.8; }
h1 { color: #1677ff; border-bottom: 2px solid #1677ff; padding-bottom: 10px; }
h2 { color: #333; margin-top: 30px; }
.step { background: #f5f6f8; border-left: 4px solid #1677ff; padding: 12px 16px; margin: 12px 0; border-radius: 4px; }
.step b { color: #1677ff; }
a { color: #1677ff; text-decoration: none; }
a:hover { text-decoration: underline; }
.note { background: #fff7e6; border-left: 4px solid #faad14; padding: 10px 14px; margin: 12px 0; border-radius: 4px; }
code { background: #f0f0f0; padding: 2px 6px; border-radius: 3px; font-size: 13px; }
</style>
</head>
<body>
<h1>百度云 OCR 申请方法</h1>
<p>本工具使用百度智能云的 OCR 服务识别票据文字。您需要申请自己的 API Key 和 Secret Key。</p>

<h2>第一步：注册百度智能云账号</h2>
<div class="step">
<b>1.</b> 访问 <a href="https://cloud.baidu.com/" target="_blank">百度智能云官网</a>，点击右上角「注册」<br>
<b>2.</b> 使用手机号完成注册和实名认证
</div>

<h2>第二步：创建 OCR 应用</h2>
<div class="step">
<b>1.</b> 登录后，进入 <a href="https://console.bce.baidu.com/ai/#/ai/ocr/overview/index" target="_blank">文字识别控制台</a><br>
<b>2.</b> 点击「创建应用」<br>
<b>3.</b> 填写应用名称（如"差旅报销"），应用归属选择「个人」<br>
<b>4.</b> 接口选择中勾选「通用文字识别（高精度版）」<br>
<b>5.</b> 点击「立即创建」
</div>

<h2>第三步：获取密钥</h2>
<div class="step">
<b>1.</b> 创建完成后，在应用列表中找到刚创建的应用<br>
<b>2.</b> 复制 <code>API Key</code> 和 <code>Secret Key</code><br>
<b>3.</b> 在系统设置中粘贴到对应输入框，点击「保存」
</div>

<h2>第四步：了解免费额度</h2>
<div class="note">
<b>💡 免费额度说明：</b><br>
• 通用文字识别（高精度版）：每月 <b>50次</b> 免费调用<br>
• 通用文字识别（标准版）：每月 <b>1000次</b> 免费调用<br>
• 超出免费额度后按次计费，价格约 <b>0.01元/次</b><br>
• 如果识别次数较多，建议在百度云控制台开通付费<br>
• <b>注：</b>具体免费额度和价格请以百度云官网最新公布为准
</div>

<h2>常用链接</h2>
<ul>
<li><a href="https://cloud.baidu.com/doc/OCR/s/Ek3h7yeiq" target="_blank">📖 OCR 产品文档</a></li>
<li><a href="https://cloud.baidu.com/doc/OCR/s/dk3iqnq51" target="_blank">📖 API 接口文档</a></li>
<li><a href="https://console.bce.baidu.com/ai/#/ai/ocr/overview/index" target="_blank">🔧 文字识别控制台</a></li>
<li><a href="https://cloud.baidu.com/product/ocr.html" target="_blank">📋 OCR 产品介绍</a></li>
</ul>

</body>
</html>"""
        try:
            with open(guide_path, 'w', encoding='utf-8') as f:
                f.write(guide_html)
            import webbrowser
            webbrowser.open('file://' + guide_path)
        except Exception as e:
            messagebox.showerror("打开失败", f"无法打开申请方法页面：{e}")

    def cancel(self):
        self.result = None
        self.top.destroy()


class TravelReimbursementApp:
    def __init__(self, root):
        self.root = root
        self.root.title("差旅报销助手")
        self.root.geometry("720x620+250+60")
        self.root.configure(bg='#f5f6f8')

        self.config = load_config()
        self.config['vehicle_usage_mode'] = False  # 每次启动默认不勾选
        self._vehicle_usage_mode = False  # 会话级变量，不持久化
        self.folder_path = tk.StringVar()
        self.processing = False
        self.cancel_requested = False
        self.partial_stop_requested = False  # 阶段1识别中途停止，仅处理已识别的
        self.tickets = []
        self.confirmed_tickets = []
        self.current_ticket_index = 0
        self.trip_periods = []  # 出差周期列表

        self.setup_styles()
        self.create_widgets()

    def setup_styles(self):
        self.style = ttk.Style()
        self.style.theme_use('clam')

        self.primary = '#1677ff'
        self.primary_hover = '#4096ff'
        self.success = '#52c41a'
        self.error = '#ff6b6b'
        self.warning = '#faad14'
        self.bg_main = '#f5f6f8'
        self.bg_card = '#ffffff'
        self.text_title = '#333333'
        self.text_main = '#666666'
        self.text_secondary = '#999999'

        self.style.configure('Main.TFrame', background=self.bg_main)
        self.style.configure('Title.TLabel', background=self.bg_main, foreground=self.primary, font=('Microsoft YaHei UI', 22, 'bold'))
        self.style.configure('Card.TFrame', background=self.bg_card)

        self.style.configure('Primary.TButton', font=('Microsoft YaHei UI', 10), background=self.primary, foreground=self.bg_card, padding=(15, 8))
        self.style.map('Primary.TButton', background=[('active', self.primary_hover), ('pressed', self.primary_hover)])

        self.style.configure('Secondary.TButton', font=('Microsoft YaHei UI', 10), padding=(15, 8))
        self.style.map('Secondary.TButton', bordercolor=[('focus', self.primary)], lightcolor=[('focus', self.primary)], darkcolor=[('focus', self.primary)])

        self.style.configure('TEntry', padding=5, borderwidth=1)
        self.style.map('TEntry', bordercolor=[('focus', self.primary)], lightcolor=[('focus', self.primary)], darkcolor=[('focus', self.primary)])

        self.style.configure('TProgressbar', thickness=8, background=self.primary)

    def create_widgets(self):
        main_container = tk.Frame(self.root, bg=self.bg_main)
        main_container.pack(fill=tk.BOTH, expand=True)

        title_frame = tk.Frame(main_container, bg=self.bg_main, pady=20)
        title_frame.pack(fill=tk.X)
        
        title_inner_frame = tk.Frame(title_frame, bg=self.bg_main)
        title_inner_frame.pack()
        
        tk.Label(title_inner_frame, text="差旅报销助手", bg=self.bg_main, fg=self.primary, font=('Microsoft YaHei UI', 22, 'bold')).pack(side=tk.LEFT)
        
        help_link = tk.Label(title_inner_frame, text="使用说明", bg=self.bg_main, fg=self.primary, font=('Microsoft YaHei UI', 9, 'underline'), cursor='hand2')
        help_link.pack(side=tk.LEFT, padx=(15, 0))
        help_link.bind('<Button-1>', lambda e: self.show_help())

        card1_shadow = tk.Frame(main_container, bg='#e8e8e8')
        card1_shadow.pack(fill=tk.X, padx=25, pady=(0, 12))
        card1 = tk.Frame(card1_shadow, bg=self.bg_card, bd=0)
        card1.pack(fill=tk.X, padx=1, pady=1)

        input_frame = tk.Frame(card1, bg=self.bg_card, pady=15)
        input_frame.pack(fill=tk.X)

        label_frame = tk.Frame(input_frame, bg=self.bg_card)
        label_frame.pack(anchor='w', padx=20, pady=(0, 8))
        tk.Label(label_frame, text="📁", font=('Microsoft YaHei UI', 10)).pack(side=tk.LEFT)
        tk.Label(label_frame, text="选取票据文件夹", bg=self.bg_card, fg=self.text_secondary, font=('Microsoft YaHei UI', 10, 'bold')).pack(side=tk.LEFT, padx=4)

        path_frame = tk.Frame(input_frame, bg=self.bg_card)
        path_frame.pack(fill=tk.X, padx=20)

        self.folder_entry = tk.Entry(path_frame, textvariable=self.folder_path, font=('Microsoft YaHei UI', 10), bd=1, relief='flat', bg='#fafafa', insertwidth=1, highlightcolor=self.primary, highlightthickness=1, highlightbackground='#e0e0e0')
        self.folder_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=6)

        browse_btn = tk.Button(path_frame, text="浏览...", command=self.browse_folder, bg='#f0f0f0', fg=self.text_main, font=('Microsoft YaHei UI', 10), bd=0, relief='flat', padx=15, pady=6, cursor='hand2')
        browse_btn.pack(side=tk.LEFT, padx=(10, 0))

        btn_frame = tk.Frame(card1, bg=self.bg_card)
        btn_frame.pack(fill=tk.X, padx=20, pady=(0, 15))

        self.start_btn = tk.Button(btn_frame, text="▶ 开始处理", command=self.start_processing, bg=self.primary, fg=self.bg_card, font=('Microsoft YaHei UI', 10, 'bold'), bd=0, relief='flat', padx=20, pady=8, cursor='hand2')
        self.start_btn.pack(side=tk.LEFT)

        self.partial_btn = tk.Button(btn_frame, text="⏭ 部分处理", command=self.partial_stop,
                                     bg='#faad14', fg='#ffffff', font=('Microsoft YaHei UI', 10, 'bold'),
                                     bd=0, relief='flat', padx=16, pady=8, cursor='hand2', state='disabled')
        self.partial_btn.pack(side=tk.LEFT, padx=(10, 0))

        # 记忆库按钮（在设置按钮左边）
        memory_btn = tk.Button(btn_frame, text="📚 记忆库", command=self.open_memory_manager, 
                              bg=self.bg_card, fg=self.text_secondary, font=('Microsoft YaHei UI', 10), 
                              bd=1, relief='flat', padx=15, pady=8, cursor='hand2', highlightbackground='#d9d9d9')
        memory_btn.pack(side=tk.RIGHT, padx=(10, 0))
        
        settings_btn = tk.Button(btn_frame, text="⚙ 设置", command=self.open_settings, bg=self.bg_card, fg=self.text_secondary, font=('Microsoft YaHei UI', 10), bd=1, relief='flat', padx=15, pady=8, cursor='hand2', highlightbackground='#d9d9d9')
        settings_btn.pack(side=tk.RIGHT, padx=(10, 0))

        log_label = tk.Label(main_container, text="📋 处理日志", bg=self.bg_main, fg=self.text_secondary, font=('Microsoft YaHei UI', 10, 'bold'))
        log_label.pack(anchor='w', padx=25, pady=(10, 5))

        card2_shadow = tk.Frame(main_container, bg='#e8e8e8')
        card2_shadow.pack(fill=tk.BOTH, expand=True, padx=25, pady=(0, 10))
        card2 = tk.Frame(card2_shadow, bg=self.bg_card, bd=0)
        card2.pack(fill=tk.BOTH, expand=True, padx=1, pady=1)

        self.log_text = scrolledtext.ScrolledText(card2, height=10, state='disabled', font=('Consolas', 9), bg=self.bg_card, bd=0, relief='flat', padx=10, pady=10, highlightthickness=0)
        self.log_text.pack(fill=tk.BOTH, expand=True)

        self.progress_frame = tk.Frame(main_container, bg='#eaeaea')
        self.progress_frame.pack(fill=tk.X, padx=25, pady=(8, 8))

        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(self.progress_frame, variable=self.progress_var, maximum=100, style='TProgressbar')
        self.progress_bar.pack(fill=tk.X, ipady=4)
        self.progress_label = tk.Label(self.progress_frame, text="", bg='#eaeaea', fg=self.text_secondary, font=('Microsoft YaHei UI', 9))
        self.progress_label.pack(pady=(5, 0))

        self.result_frame = tk.Frame(main_container, bg='#eaeaea')
        self.result_frame.pack(fill=tk.X, padx=25, pady=10)

        self.result_label = tk.Label(self.result_frame, text="", bg='#eaeaea', fg=self.text_main, font=('Microsoft YaHei UI', 10))
        self.result_label.pack(side=tk.LEFT)


    def log(self, message: str, msg_type='info'):
        self.log_text.config(state='normal')
        color_map = {
            'info': self.text_main,
            'success': self.success,
            'error': self.error,
            'warning': self.warning,
        }
        color = color_map.get(msg_type, self.text_main)
        self.log_text.tag_config(msg_type, foreground=color)
        self.log_text.insert(tk.END, f"{message}\n", msg_type)
        self.log_text.see(tk.END)
        self.log_text.config(state='disabled')
        self.root.update_idletasks()

    def browse_folder(self):
        folder = filedialog.askdirectory(title="选择票据文件夹")
        if folder:
            self.folder_path.set(folder)

    def open_settings(self):
        dlg = SettingsDialog(self.root, self.config)
        self.root.wait_window(dlg.top)
        if dlg.result:
            self.config = dlg.result
            self._vehicle_usage_mode = self.config.get('vehicle_usage_mode', False)
            self.log("设置已保存")
    
    def open_memory_manager(self):
        """打开记忆库管理窗口"""
        MemoryManagerWindow(self.root)

    def _get_folder(self):
        """线程安全地获取文件夹路径，优先使用缓存（后台线程中避免访问tkinter变量导致死锁）"""
        cached = getattr(self, '_folder_path_cached', None)
        if cached is not None:
            return cached
        return self.folder_path.get().strip()

    def _log_from_thread(self, msg, msg_type='info'):
        """线程安全的日志调用，子线程中通过 root.after 转到主线程输出"""
        self.root.after(0, lambda m=msg, t=msg_type: self.log(m, t))

    def _update_progress_safe(self, value=None, text=None, result_text=None, processing=None, start_btn_state=None):
        """线程安全的UI控件更新，子线程中通过 root.after 转到主线程执行
        
        参数均为可选，只更新传入的部分：
        - value: 进度条数值
        - text: 进度标签文本
        - result_text: 结果标签文本
        - processing: self.processing 布尔值
        - start_btn_state: 开始按钮状态 ('normal'/'disabled')
        """
        def _do():
            try:
                if value is not None:
                    self.progress_var.set(value)
                if text is not None:
                    self.progress_label.config(text=text)
                if result_text is not None:
                    self.result_label.config(text=result_text)
                if processing is not None:
                    self.processing = processing
                if start_btn_state is not None:
                    self.start_btn.config(state=start_btn_state)
            except tk.TclError:
                pass
        # 判断是否在主线程：主线程直接执行，子线程通过after转主线程
        if threading.current_thread() is threading.main_thread():
            _do()
        else:
            try:
                self.root.after(0, _do)
            except tk.TclError:
                pass

    def start_processing(self):
        if self.processing:
            return

        folder = self.folder_path.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("警告", "请选择有效的文件夹")
            return

        # 同步会话级 vehicle_usage_mode 到 config（处理时读取）
        self.config['vehicle_usage_mode'] = self._vehicle_usage_mode

        self.processing = True
        self.start_btn.config(state='disabled')
        self.cancel_requested = False
        self.partial_stop_requested = False
        self.tickets = []
        self.confirmed_tickets = []
        self.current_ticket_index = 0
        self.log("=" * 60, 'info')
        self.log("开始扫描文件夹...", 'info')
        files = scan_folder(folder, self.config, self.log)
        if not files:
            self.log("未找到支持的票据文件", 'warning')
            self.processing = False
            self.start_btn.config(state='normal')
            return
        self.log(f"找到 {len(files)} 个文件", 'success')
        self.log("=" * 60, 'info')
        self.log("阶段1: 批量识别所有票据...", 'info')
        self.partial_btn.config(state='normal')  # 识别阶段开始，激活部分处理按钮

        # 在子线程中执行OCR识别，避免阻塞主线程（UI可响应"部分处理"按钮）
        self._ocr_files = files
        threading.Thread(target=self._ocr_thread, daemon=True).start()

    def _ocr_thread(self):
        """子线程：逐个OCR识别文件，通过 root.after 通知主线程更新UI和结果"""
        files = self._ocr_files
        total = len(files)
        try:
            for i, file_path in enumerate(files):
                if self.cancel_requested or self.partial_stop_requested:
                    # 通知主线程：识别中断
                    reason = "partial" if self.partial_stop_requested else "cancel"
                    self.root.after(0, lambda r=reason, idx=i: self._on_ocr_done(r, idx))
                    return

                # 先用线程安全日志显示当前正在处理哪个文件
                self._log_from_thread(f"[{i+1}/{total}] 正在处理: {os.path.basename(file_path)}")

                info = process_single_file(file_path, self.config, self._log_from_thread)
                # 通知主线程：一张文件识别完成
                self.root.after(0, lambda fi=i, fp=file_path, inf=info: self._on_ocr_file_done(fi, fp, inf))
        except Exception as e:
            self.root.after(0, lambda err=e: self.log(f"识别线程异常: {err}", 'error'))
            self.root.after(0, lambda: self._on_ocr_done("error", 0))
            return

        # 全部识别完成
        self.root.after(0, lambda: self._on_ocr_done("complete", total))

    def _on_ocr_file_done(self, file_index, file_path, info):
        """主线程回调：单个文件OCR识别完成"""
        total = len(self._ocr_files)
        self.progress_var.set(((file_index + 1) / total) * 30)
        self.progress_label.config(text=f"正在识别: {os.path.basename(file_path)} ({file_index+1}/{total})")

        if info:
            self.tickets.append(info)
            temp_name = generate_temp_filename(info)
            self.log(f"  识别结果: {info['cost_category']} - {info['ticket_type']}")
            self.log(f"  预重命名: {temp_name}")

    def _on_ocr_done(self, reason, last_index):
        """主线程回调：OCR识别阶段结束"""
        self.partial_btn.config(state='disabled')  # 识别阶段结束，禁用部分处理按钮
        total = len(self._ocr_files)

        if reason == "cancel":
            self.log("用户取消处理")
            self.finish_processing()
            return

        if reason == "error":
            self.log("识别线程发生错误，处理中止", 'error')
            self.processing = False
            self.start_btn.config(state='normal')
            return

        if reason == "partial":
            remaining = total - last_index
            self.log(f"部分处理：已识别 {len(self.tickets)} 张，跳过剩余 {remaining} 个文件", 'warning')

        if self.cancel_requested:
            self.finish_processing()
            return

        self.log(f"阶段1完成: 已识别 {len(self.tickets)} 张票据", 'success')
        self.log("=" * 60, 'info')
        self.log("阶段2: 逐一确认票据信息...", 'info')
        self.show_next_confirmation()

    def partial_stop(self):
        """阶段1识别中途停止：仅对已识别完的票据继续后续确认流程"""
        if self.processing and not self.partial_stop_requested:
            self.partial_stop_requested = True
            self.partial_btn.config(state='disabled')
            self.log("⏭ 已请求部分处理，正在完成当前文件识别后进入确认阶段...", 'warning')

    def show_next_confirmation(self):
        if self.cancel_requested:
            self.finish_processing()
            return
        
        if self.current_ticket_index >= len(self.tickets):
            self.log("阶段2完成: 所有票据已确认")
            self.finish_processing()
            return
        
        ticket_info = self.tickets[self.current_ticket_index]
        file_path = ticket_info["file_path"]
        ext = os.path.splitext(file_path)[1].lower()
        
        image_data = None
        if ext == '.pdf':
            image_data = pdf_page_to_image(file_path)
        elif ext in {'.png', '.jpg', '.jpeg', '.bmp', '.tiff', '.tif', '.webp', '.heic', '.heif'}:
            image_data = image_to_bytes(file_path)
        
        self.log(f"[{self.current_ticket_index+1}/{len(self.tickets)}] 正在确认: {ticket_info['original_filename']}")
        
        dlg = TicketConfirmDialog(self.root, ticket_info, image_data,
                                  current_index=self.current_ticket_index,
                                  total_count=len(self.tickets))
        self.root.wait_window(dlg.top)
        
        if dlg.result == "CONFIRM_ALL":
            # 用户点击"全部确认"：当前票据已在 ticket_info 中设置好，剩余所有票据用默认值
            self.confirmed_tickets.append(dlg.ticket_info)
            self.log(f"  ✓ 用户已确认（当前）")
            self.current_ticket_index += 1
            
            remaining = len(self.tickets) - self.current_ticket_index
            if remaining > 0:
                self.log(f"✓ 全部确认：剩余 {remaining} 张票据使用默认值，直接进入汇总", 'success')
                today_date = datetime.datetime.now().strftime("%Y-%m-%d")
                # 把剩余所有票据都标记为 confirmed，直接加入 confirmed_tickets
                for i in range(self.current_ticket_index, len(self.tickets)):
                    ticket = self.tickets[i]
                    ticket["confirmed"] = True
                    ticket["skipped"] = False
                    ticket["is_attachment"] = False
                    # 日期为空用今天日期
                    if not ticket.get("date", "").strip():
                        ticket["date"] = today_date
                    # 金额为空或≤0用0.0
                    amount_val = ticket.get("amount", 0.0)
                    if isinstance(amount_val, str):
                        amount_val = float(amount_val.strip()) if amount_val.strip() else 0.0
                    if amount_val <= 0:
                        ticket["amount"] = 0.0
                    # 根据规则清空字段
                    cost_cat = ticket.get("cost_category", "")
                    ticket_type = ticket.get("ticket_type", "")
                    # 名称：车辆使用费模式、交通费、住宿费强制为空
                    if self.config.get('vehicle_usage_mode', False) or cost_cat in ("交通费", "住宿费"):
                        ticket["ticket_desc"] = ""
                    # 出发地：仅火车票非空
                    if ticket_type != "火车票":
                        ticket["departure"] = ""
                    # 目的地：火车票、住宿票非空
                    if ticket_type not in ("火车票", "住宿票"):
                        ticket["destination"] = ""
                    # 车次：仅火车票非空
                    if ticket_type != "火车票":
                        ticket["train_flight"] = ""
                    # 乘车人：仅火车票非空
                    if ticket_type != "火车票":
                        ticket["passenger"] = ""
                    # 备注：全部为空
                    ticket["notes"] = ""
                    self.confirmed_tickets.append(ticket)
                    self.log(f"  ✓ [{i+1}/{len(self.tickets)}] 已确认（默认值）")
            
            self.progress_var.set(60)
            self.progress_label.config(text="汇总已确认票据...")
            self.finish_processing()
            return
        
        if dlg.result == "STOP_EARLY":
            # 用户点击"停止"，对剩余未确认票据不再处理，仅汇总已确认的
            remaining = len(self.tickets) - self.current_ticket_index - 1
            self.log(f"用户停止确认，跳过剩余 {remaining} 张票据", 'warning')
            self.progress_var.set(60)
            self.progress_label.config(text="汇总已确认票据...")
            self.finish_processing()
            return
        
        if dlg.result is None:
            self.cancel_requested = True
            self.log("用户取消全部处理")
            self.finish_processing()
            return
        
        self.confirmed_tickets.append(dlg.result)
        if dlg.result.get("confirmed", False):
            self.log(f"  ✓ 用户已确认")
        else:
            self.log(f"  ~ 跳过")
        
        self.current_ticket_index += 1
        self.progress_var.set(30 + (self.current_ticket_index / len(self.tickets)) * 30)
        self.progress_label.config(text=f"确认进度: {self.current_ticket_index}/{len(self.tickets)}")
        
        self.root.after(50, self.show_next_confirmation)

    def finish_processing(self):
        if self.cancel_requested:
            self.processing = False
            self.start_btn.config(state='normal')
            self.log("处理已取消")
            return

        # 没有任何已确认票据时提示
        if not self.confirmed_tickets:
            self.processing = False
            self.start_btn.config(state='normal')
            self.log("没有已确认的票据，跳过汇总", 'warning')
            return

        self._check_duplicates()

        # 自动推算出差周期（从交通费+住宿费票据日期）
        # 只有在之前没有设置过出差周期时才自动推算，避免覆盖用户设置
        if not self.trip_periods and not self.config.get('vehicle_usage_mode', False):
            self._auto_estimate_trip_period()

        # 打开汇总窗口（由汇总窗口负责首次生成文件）
        ResultSummaryWindow(self.root, self)

    def _check_duplicates(self):
        """阶段3: 疑似重复检测，重置重复状态 → 检测 → 弹对比框（如有）"""
        # 重置已确认且非跳过票据的重复状态
        for ticket in self.confirmed_tickets:
            if ticket.get("confirmed") and not ticket.get("skipped"):
                ticket["is_duplicate"] = False
                ticket["duplicate_of"] = ""

        self.log("=" * 60)
        self.log("阶段3: 疑似重复检测...")

        pairs = find_duplicate_pairs(self.confirmed_tickets)

        if pairs:
            self.log(f"检测到 {len(pairs)} 组疑似重复票据", 'warning')
            # 弹出人工复核窗口
            dlg = DuplicateReviewDialog(self.root, self, pairs)
            self.root.wait_window(dlg.top)
            dup_count = len([t for t in self.confirmed_tickets if t.get("is_duplicate")])
            self.log(f"确认 {dup_count} 张重复票据")
        else:
            self.log("未检测到疑似重复票据", 'success')

    def _auto_estimate_trip_period(self):
        """从交通费+住宿费票据日期自动推算出差周期（首次生成前的兜底逻辑）
        用最早到最晚日期作为一次出差周期，存入 self.trip_periods
        """
        # 收集交通费+住宿费票据的所有有效日期
        check_categories = {"交通费", "住宿费"}
        dates = []
        for t in self.confirmed_tickets:
            if t.get("confirmed") and not t.get("skipped") and not t.get("is_duplicate"):
                if t.get("cost_category", "") in check_categories:
                    date_str = t.get("date", "")
                    if date_str and date_str != "未知日期":
                        try:
                            dates.append(datetime.date.fromisoformat(date_str))
                        except Exception:
                            pass

        if not dates:
            self.log("未找到交通费/住宿费日期，无法自动推算出差周期", 'warning')
            return

        start_date = min(dates)
        end_date = max(dates)
        days = (end_date - start_date).days + 1

        self.trip_periods = [{
            "index": 1,
            "start": start_date.strftime("%Y-%m-%d"),
            "end": end_date.strftime("%Y-%m-%d"),
            "days": days,
        }]
        self.log(f"自动推算出差周期: {start_date.strftime('%Y-%m-%d')} ~ {end_date.strftime('%Y-%m-%d')}，{days}天", 'success')

    def _match_trip_periods_and_check(self, parent_window=None):
        """为票据匹配出差周期，检查未归类票据（需在主线程执行，因为可能弹对话框）
        由 ResultSummaryWindow._regenerate() 在启动后台线程前调用
        
        Args:
            parent_window: 父窗口，用于显示对话框。如果为 None，使用 self.root
        """
        if not self.trip_periods:
            return

        non_duplicate = [t for t in self.confirmed_tickets
                         if not t.get("is_duplicate") and t.get("confirmed")]

        for ticket in self.confirmed_tickets:
            ticket["trip_index"] = 0  # 默认未归类
            date_str = ticket.get("date", "")
            if date_str and date_str != "未知日期":
                try:
                    d = datetime.date.fromisoformat(date_str)
                    for period in self.trip_periods:
                        s = datetime.date.fromisoformat(period["start"])
                        e = datetime.date.fromisoformat(period["end"])
                        if s <= d <= e:
                            ticket["trip_index"] = period["index"]
                            break
                except Exception:
                    pass

        # 匹配完成后，检查是否有未归类的有效票据（仅检查交通费和住宿费）
        check_categories = {"交通费", "住宿费"}
        unclassified = [
            t for t in non_duplicate
            if t.get("trip_index", 0) == 0
            and t.get("cost_category", "") in check_categories
        ]
        if unclassified:
            self.log(f"发现 {len(unclassified)} 张未归类票据，弹出归类向导...", 'warning')
            # 使用传入的父窗口，或默认使用 self.root
            parent = parent_window if parent_window else self.root
            dlg = UnclassifiedTicketsDialog(parent, unclassified, self.trip_periods)
            dlg.top.lift()
            dlg.top.focus_force()
            parent.wait_window(dlg.top)
            # 弹窗关闭后，各 ticket 的 trip_index 已被就地修改

    def _check_file_locks(self, output_dir: str) -> List[str]:
        """检查输出文件是否被占用，返回被占用的文件名列表"""
        locked_files = []
        check_paths = [os.path.join(output_dir, "报销统计表.xlsx")] + \
            [os.path.join(output_dir, f"{cat}票据汇总.pdf") for cat in CATEGORY_TO_TICKET_TYPES]
        for check_path in check_paths:
            if not os.path.exists(check_path):
                continue
            # 方法1：尝试以读写模式打开（比 'a' 更严格）
            try:
                with open(check_path, 'r+b'):
                    pass
            except (PermissionError, OSError):
                locked_files.append(os.path.basename(check_path))
                continue
            # 方法2：尝试重命名（Windows 下被占用的文件通常无法重命名）
            try:
                temp_name = check_path + ".lockcheck"
                os.rename(check_path, temp_name)
                os.rename(temp_name, check_path)
            except (PermissionError, OSError):
                locked_files.append(os.path.basename(check_path))
        return locked_files

    def _generate_output(self):
        """生成输出文件：清理旧目录 → 重命名 → 生成Excel → 合并PDF
        由 ResultSummaryWindow 在后台线程中调用
        注意：出差周期匹配和未归类检查已由 _match_trip_periods_and_check() 在主线程完成
        """
        dup_count = len([t for t in self.confirmed_tickets if t.get("is_duplicate")])
        self.log(f"保留重复判定: {dup_count} 张重复票据")

        # 清理旧的输出目录（重新生成时覆盖）
        folder = self._get_folder()
        output_dir = os.path.join(folder, EXCLUDED_DIR)
        rename_dir = os.path.join(output_dir, "已重命名文件")

        # 检查关键文件是否被占用（Excel/PDF被打开时无法覆盖写入）
        locked_files = self._check_file_locks(output_dir)
        if locked_files:
            raise RuntimeError(
                f"以下文件被占用，请先关闭后再调整：\n" +
                "\n".join(f"  • {f}" for f in locked_files) +
                "\n（Excel/PDF 被其他程序打开时无法覆盖写入）"
            )

        # 清理已重命名文件
        if os.path.exists(rename_dir):
            shutil.rmtree(rename_dir, ignore_errors=True)
        # 清理旧的PDF汇总文件（调整分类后某些类别可能无票据了，需删除旧PDF）
        for cat_name in CATEGORY_TO_TICKET_TYPES:
            old_pdf = os.path.join(output_dir, f"{cat_name}票据汇总.pdf")
            if os.path.exists(old_pdf):
                os.remove(old_pdf)
        # 清理旧的Excel
        old_excel = os.path.join(output_dir, "报销统计表.xlsx")
        if os.path.exists(old_excel):
            os.remove(old_excel)

        self.rename_files()

    def rename_files(self):
        folder = self._get_folder()
        output_dir = os.path.join(folder, EXCLUDED_DIR, "已重命名文件")
        os.makedirs(output_dir, exist_ok=True)
        
        self.log("=" * 60, 'info')
        self.log("阶段4: 文件重命名...", 'info')
        
        for i, ticket in enumerate(self.confirmed_tickets):
            if not ticket.get("confirmed") and not ticket.get("skipped"):
                continue
            
            # 获取名称字段内容（如果为空则使用默认值）
            name = ticket.get("ticket_desc", "") or "未命名"
            
            # 根据状态确定后缀
            if ticket.get("is_duplicate"):
                suffix = "-重复"
            elif ticket.get("is_attachment"):
                suffix = "-附件"
            elif ticket.get("skipped"):
                suffix = "-跳过"
            else:
                suffix = ""
            
            ext = os.path.splitext(ticket['original_filename'])[1]
            
            # 附件或跳过的文件：不含日期和金额
            if ticket.get("is_attachment") or ticket.get("skipped"):
                base_name = f"{ticket['cost_category']}_{name}{suffix}"
                new_name = re.sub(r'[<>:"/\\|?*]', '_', base_name) + ext
            else:
                # 已确认的文件：包含日期和金额
                date_str = ticket["date"].replace("-", "") if ticket["date"] != "未知日期" else "00000000"
                amount_str = f"{ticket['amount']:.2f}"
                
                # 只有火车票才需要路线
                ticket_type = ticket.get("ticket_type", "")
                if ticket_type == "火车票":
                    route = f"_{ticket['departure']}-{ticket['destination']}"
                else:
                    route = ""
                
                base_name = f"{ticket['cost_category']}_{date_str}_{name}{route}_{amount_str}元{suffix}"
                new_name = re.sub(r'[<>:"/\\|?*]', '_', base_name) + ext
            
            dest_path = os.path.join(output_dir, new_name)
            counter = 1
            # 保存原始文件名（不含扩展名），用于生成重复文件命名
            original_name_part = os.path.splitext(new_name)[0]
            while os.path.exists(dest_path):
                # 重复文件：在原始文件名后添加计数器（如 _1, _2, _3）
                ext_part = os.path.splitext(new_name)[1]
                new_name = f"{original_name_part}_{counter}{ext_part}"
                dest_path = os.path.join(output_dir, new_name)
                counter += 1
            
            try:
                shutil.copy2(ticket["file_path"], dest_path)
                ticket["renamed_filename"] = new_name
                tag = " [重复]" if ticket.get("is_duplicate") else (" [附件]" if ticket.get("is_attachment") else (" [跳过]" if ticket.get("skipped") else ""))
                self.log(f"  ✓ {ticket['original_filename']} → {new_name}{tag}", 'success' if not ticket.get("is_duplicate") else 'warning')
            except Exception as e:
                self.log(f"  ✗ {ticket['original_filename']} - {e}", 'error')
        
        self._update_progress_safe(value=80, text="生成报表...")
        
        self.generate_excel()

    def generate_excel(self):
        folder = self._get_folder()
        output_dir = os.path.join(folder, EXCLUDED_DIR)
        excel_path = os.path.join(output_dir, "报销统计表.xlsx")
        
        wb = openpyxl.Workbook()

        # ---- 样式定义 ----
        thin_border = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin'),
        )
        header_fill = PatternFill("solid", fgColor="4472C4")
        header_font = Font(name='Microsoft YaHei UI', bold=True, color="FFFFFF", size=10)
        even_fill = PatternFill("solid", fgColor="E8F0FE")
        normal_font = Font(name='Microsoft YaHei UI', size=10)
        center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
        money_fmt = '#,##0.00'
        summary_header_fill = PatternFill("solid", fgColor="4472C4")
        summary_header_font = Font(name='Microsoft YaHei UI', bold=True, color="FFFFFF", size=11)
        subtotal_fill = PatternFill("solid", fgColor="D6E4F0")
        subtotal_font = Font(name='Microsoft YaHei UI', bold=True, size=10)
        total_fill = PatternFill("solid", fgColor="4472C4")
        total_font = Font(name='Microsoft YaHei UI', bold=True, color="FFFFFF", size=11)
        normal_font_s = Font(name='Microsoft YaHei UI', size=10)
        indent_font = Font(name='Microsoft YaHei UI', size=10)
        duplicate_fill = PatternFill("solid", fgColor="FFE7E6")
        days_header_fill = PatternFill("solid", fgColor="FFD966")
        days_header_font = Font(name='Microsoft YaHei UI', bold=True, size=11)

        non_duplicate = [t for t in self.confirmed_tickets if not t.get("is_duplicate") and t.get("confirmed")]
        non_duplicate.sort(key=lambda x: (TICKET_TYPE_ORDER.get(x.get("ticket_type", ""), 15), x.get("date", "")))

        # 出差周期匹配和未归类检查已由 _match_trip_periods_and_check() 在主线程完成

        # ==== Sheet1: 费用汇总（含出差周期分组） ====
        ws1 = wb.active
        ws1.title = "费用汇总"

        # 表头
        for col_idx, h in enumerate(["费用类别", "票据张数", "合计金额(元)"], start=1):
            cell = ws1.cell(row=1, column=col_idx, value=h)
            cell.fill = summary_header_fill
            cell.font = summary_header_font
            cell.alignment = center_align
            cell.border = thin_border

        transit_sub_types = COST_TICKET_TYPES["交通费"]

        def _write_trip_group(ws, start_row, group_title, group_tickets, period_info=None):
            """写入一个出差周期组的完整数据（通勤费+住宿费+补贴+小计），返回下一行号"""
            row_num = start_row

            # --- 组标题行（蓝色横条） ---
            for c in range(1, 4):
                cell = ws.cell(row=row_num, column=c)
                cell.fill = PatternFill("solid", fgColor="4472C4")
                cell.font = Font(name='Microsoft YaHei UI', bold=True, color="FFFFFF", size=11)
                cell.alignment = center_align
                cell.border = thin_border
            ws.cell(row=row_num, column=1, value=group_title)
            ws.merge_cells(start_row=row_num, start_column=1, end_row=row_num, end_column=3)
            row_num += 1

            # --- 交通费 ---
            transit_total_count = 0
            transit_total_amount = 0.0
            for sub_type in transit_sub_types:
                sub_tickets = [t for t in group_tickets if t.get("ticket_type") == sub_type]
                # 附件票据不计入金额和数量
                sub_tickets_bill = [t for t in sub_tickets if not t.get("is_attachment")]
                cnt = len(sub_tickets_bill)
                amt = sum(t.get("amount", 0) for t in sub_tickets_bill)
                transit_total_count += cnt
                transit_total_amount += amt

            # 只有交通费有数据时才写入
            if transit_total_count > 0 or transit_total_amount > 0:
                ws.cell(row=row_num, column=1, value="交通费").font = Font(name='Microsoft YaHei UI', bold=True, size=10)
                for c in range(1, 4):
                    ws.cell(row=row_num, column=c).fill = subtotal_fill
                    ws.cell(row=row_num, column=c).border = thin_border
                row_num += 1

                for sub_type in transit_sub_types:
                    sub_tickets = [t for t in group_tickets if t.get("ticket_type") == sub_type]
                    # 附件票据不计入金额和数量
                    sub_tickets_bill = [t for t in sub_tickets if not t.get("is_attachment")]
                    cnt = len(sub_tickets_bill)
                    amt = sum(t.get("amount", 0) for t in sub_tickets_bill)
                    # 金额为0的不显示
                    if cnt > 0 or amt > 0:
                        ws.cell(row=row_num, column=1, value=f"  {sub_type}").font = indent_font
                        ws.cell(row=row_num, column=1).alignment = left_align
                        ws.cell(row=row_num, column=2, value=cnt).font = normal_font_s
                        ws.cell(row=row_num, column=2).alignment = center_align
                        ws.cell(row=row_num, column=3, value=amt).font = normal_font_s
                        ws.cell(row=row_num, column=3).alignment = center_align
                        ws.cell(row=row_num, column=3).number_format = money_fmt
                        for col_idx in range(1, 4):
                            ws.cell(row=row_num, column=col_idx).border = thin_border
                            if row_num % 2 == 0:
                                ws.cell(row=row_num, column=col_idx).fill = even_fill
                        row_num += 1

                # 交通费小计
                for col_idx, val in enumerate(["交通费小计", transit_total_count, transit_total_amount], start=1):
                    cell = ws.cell(row=row_num, column=col_idx, value=val)
                    cell.fill = subtotal_fill
                    cell.font = subtotal_font
                    cell.alignment = center_align
                    cell.border = thin_border
                    if col_idx == 3:
                        cell.number_format = money_fmt
                row_num += 1

            # --- 住宿费 ---
            hotel_tickets = [t for t in group_tickets if t.get("cost_category") == "住宿费"]
            hotel_tickets_bill = [t for t in hotel_tickets if not t.get("is_attachment")]
            hotel_count = len(hotel_tickets_bill)
            hotel_amount = sum(t.get("amount", 0) for t in hotel_tickets_bill)
            
            # 只有住宿费有数据时才写入
            if hotel_count > 0 or hotel_amount > 0:
                ws.cell(row=row_num, column=1, value="住宿费").font = Font(name='Microsoft YaHei UI', bold=True, size=10)
                for col_idx in range(1, 4):
                    ws.cell(row=row_num, column=col_idx).fill = subtotal_fill
                    ws.cell(row=row_num, column=col_idx).border = thin_border
                ws.cell(row=row_num, column=2, value=hotel_count).font = normal_font_s
                ws.cell(row=row_num, column=2).alignment = center_align
                ws.cell(row=row_num, column=3, value=hotel_amount).font = normal_font_s
                ws.cell(row=row_num, column=3).alignment = center_align
                ws.cell(row=row_num, column=3).number_format = money_fmt
                row_num += 1

                for col_idx, val in enumerate(["住宿费小计", hotel_count, hotel_amount], start=1):
                    cell = ws.cell(row=row_num, column=col_idx, value=val)
                    cell.fill = subtotal_fill
                    cell.font = subtotal_font
                    cell.alignment = center_align
                    cell.border = thin_border
                    if col_idx == 3:
                        cell.number_format = money_fmt
                row_num += 1

            # --- 出差补贴 ---
            subsidy = 0
            if period_info is not None:
                # 有出差周期信息
                period_subsidy = period_info["days"] * self.config.get("daily_subsidy", 60)
                subsidy = period_subsidy

                # 只有补贴大于0时才写入
                if subsidy > 0:
                    for col_idx, h in enumerate(["项目", "内容", "备注"], start=1):
                        cell = ws.cell(row=row_num, column=col_idx, value=h)
                        cell.fill = days_header_fill
                        cell.font = days_header_font
                        cell.alignment = center_align
                        cell.border = thin_border
                    row_num += 1

                    day_info = [
                        ("出发日期", period_info["start"], ""),
                        ("返回日期", period_info["end"], ""),
                        ("出差天数", period_info["days"], "含出发日和返回日"),
                        ("每日补贴", int(self.config.get("daily_subsidy", 60)), "元/天"),
                        ("出差补贴小计", period_subsidy, ""),
                    ]
                    for label, val, note in day_info:
                        ws.cell(row=row_num, column=1, value=f"  {label}").font = normal_font_s
                        ws.cell(row=row_num, column=1).alignment = left_align
                        ws.cell(row=row_num, column=2, value=val).font = normal_font_s
                        ws.cell(row=row_num, column=2).alignment = center_align
                        ws.cell(row=row_num, column=3, value=note).font = normal_font_s
                        ws.cell(row=row_num, column=3).alignment = left_align
                        if label in ("出差补贴小计", "每日补贴"):
                            ws.cell(row=row_num, column=2).number_format = money_fmt
                        for c in range(1, 4):
                            ws.cell(row=row_num, column=c).border = thin_border
                        row_num += 1
            else:
                # 未归类组：无补贴（不显示）
                pass

            # --- 交通住宿补贴三项合计 ---
            three_sum = transit_total_amount + hotel_amount + subsidy
            for col_idx, val in enumerate(["交通住宿补贴三项合计", "", three_sum], start=1):
                cell = ws.cell(row=row_num, column=col_idx, value=val)
                cell.fill = subtotal_fill
                cell.font = subtotal_font
                cell.alignment = center_align
                cell.border = thin_border
                if col_idx == 3:
                    cell.number_format = money_fmt
            row_num += 1

            # 空行分隔
            row_num += 1

            return row_num, transit_total_amount, hotel_amount, subsidy

        row_num = 2
        grand_transit = 0.0
        grand_hotel = 0.0
        grand_subsidy = 0.0

        if self.trip_periods:
            # 按出差周期分组
            for period in self.trip_periods:
                idx = period["index"]
                period_tickets = [t for t in non_duplicate if t.get("trip_index") == idx]
                row_num, t_amt, h_amt, s_amt = _write_trip_group(
                    ws1, row_num, f"第{idx}次出差（{period['start']} ~ {period['end']}）",
                    period_tickets, period_info=period
                )
                grand_transit += t_amt
                grand_hotel += h_amt
                grand_subsidy += s_amt

            # 未归类组
            unclassified = [t for t in non_duplicate if t.get("trip_index", 0) == 0]
            if unclassified:
                row_num, t_amt, h_amt, s_amt = _write_trip_group(
                    ws1, row_num, "未归类", unclassified, period_info=None
                )
                grand_transit += t_amt
                grand_hotel += h_amt
                grand_subsidy += s_amt
        else:
            # 无出差周期：按原逻辑，整组展示
            vehicle_usage_mode = self.config.get('vehicle_usage_mode', False)
            if vehicle_usage_mode:
                # 车辆使用费模式：不计算出差天数和补贴，只汇总所有票据合计金额
                row_num, grand_transit, grand_hotel, grand_subsidy = _write_trip_group(
                    ws1, row_num, "车辆使用费", non_duplicate, period_info=None
                )
            else:
                # 检查是否有交通费或住宿费票据
                has_transit = any(t.get("cost_category") == "交通费" and not t.get("is_attachment") for t in non_duplicate)
                has_hotel = any(t.get("cost_category") == "住宿费" and not t.get("is_attachment") for t in non_duplicate)
                if not has_transit and not has_hotel:
                    # 无交通费和住宿费，显示友好提示
                    ws1.cell(row=row_num, column=1, value="无交通费和住宿费，无出差记录。").font = Font(name='Microsoft YaHei UI', size=10, italic=True, color="999999")
                    ws1.merge_cells(start_row=row_num, start_column=1, end_row=row_num, end_column=3)
                    ws1.cell(row=row_num, column=1).alignment = center_align
                    row_num += 1
                    # 仍然汇总其他费用，但交通、住宿、补贴为0
                    grand_transit = 0.0
                    grand_hotel = 0.0
                    grand_subsidy = 0.0
                else:
                    total_days, start_date, end_date, _ = self._estimate_subsidy_from_transit_dates(non_duplicate)
                    pseudo_period = {"start": start_date, "end": end_date, "days": total_days}
                    row_num, grand_transit, grand_hotel, grand_subsidy = _write_trip_group(
                        ws1, row_num, "出差费用", non_duplicate, period_info=pseudo_period
                    )

        # 经营费（汇总行，明细在单独Sheet）
        jy_tickets = [t for t in non_duplicate if t.get("cost_category") == "经营费"]
        jy_tickets_bill = [t for t in jy_tickets if not t.get("is_attachment")]
        jy_count = len(jy_tickets_bill)
        jy_amount = sum(t.get("amount", 0) for t in jy_tickets_bill)
        # 金额为0的不显示
        if jy_count > 0 or jy_amount > 0:
            ws1.cell(row=row_num, column=1, value="经营费").font = Font(name='Microsoft YaHei UI', bold=True, size=10)
            ws1.cell(row=row_num, column=1).fill = subtotal_fill
            ws1.cell(row=row_num, column=1).border = thin_border
            ws1.cell(row=row_num, column=2, value=jy_count).font = normal_font_s
            ws1.cell(row=row_num, column=2).fill = subtotal_fill
            ws1.cell(row=row_num, column=2).alignment = center_align
            ws1.cell(row=row_num, column=2).border = thin_border
            ws1.cell(row=row_num, column=3, value=jy_amount).font = normal_font_s
            ws1.cell(row=row_num, column=3).fill = subtotal_fill
            ws1.cell(row=row_num, column=3).alignment = center_align
            ws1.cell(row=row_num, column=3).number_format = money_fmt
            ws1.cell(row=row_num, column=3).border = thin_border
            row_num += 1

        # 办公费（汇总行，明细在单独Sheet）
        bg_tickets = [t for t in non_duplicate if t.get("cost_category") == "办公费"]
        bg_tickets_bill = [t for t in bg_tickets if not t.get("is_attachment")]
        bg_count = len(bg_tickets_bill)
        bg_amount = sum(t.get("amount", 0) for t in bg_tickets_bill)
        # 金额为0的不显示
        if bg_count > 0 or bg_amount > 0:
            ws1.cell(row=row_num, column=1, value="办公费").font = Font(name='Microsoft YaHei UI', bold=True, size=10)
            ws1.cell(row=row_num, column=1).fill = subtotal_fill
            ws1.cell(row=row_num, column=1).border = thin_border
            ws1.cell(row=row_num, column=2, value=bg_count).font = normal_font_s
            ws1.cell(row=row_num, column=2).fill = subtotal_fill
            ws1.cell(row=row_num, column=2).alignment = center_align
            ws1.cell(row=row_num, column=2).border = thin_border
            ws1.cell(row=row_num, column=3, value=bg_amount).font = normal_font_s
            ws1.cell(row=row_num, column=3).fill = subtotal_fill
            ws1.cell(row=row_num, column=3).alignment = center_align
            ws1.cell(row=row_num, column=3).number_format = money_fmt
            ws1.cell(row=row_num, column=3).border = thin_border
            row_num += 1

        # 零星采购（汇总行，明细在单独Sheet）
        lx_tickets = [t for t in non_duplicate if t.get("cost_category") == "零星采购"]
        lx_tickets_bill = [t for t in lx_tickets if not t.get("is_attachment")]
        lx_count = len(lx_tickets_bill)
        lx_amount = sum(t.get("amount", 0) for t in lx_tickets_bill)
        # 金额为0的不显示
        if lx_count > 0 or lx_amount > 0:
            ws1.cell(row=row_num, column=1, value="零星采购").font = Font(name='Microsoft YaHei UI', bold=True, size=10)
            ws1.cell(row=row_num, column=1).fill = subtotal_fill
            ws1.cell(row=row_num, column=1).border = thin_border
            ws1.cell(row=row_num, column=2, value=lx_count).font = normal_font_s
            ws1.cell(row=row_num, column=2).fill = subtotal_fill
            ws1.cell(row=row_num, column=2).alignment = center_align
            ws1.cell(row=row_num, column=2).border = thin_border
            ws1.cell(row=row_num, column=3, value=lx_amount).font = normal_font_s
            ws1.cell(row=row_num, column=3).fill = subtotal_fill
            ws1.cell(row=row_num, column=3).alignment = center_align
            ws1.cell(row=row_num, column=3).number_format = money_fmt
            ws1.cell(row=row_num, column=3).border = thin_border
            row_num += 1

        # 其他费（汇总行，明细在单独Sheet）
        qt_tickets = [t for t in non_duplicate if t.get("cost_category") == "其他费"]
        qt_tickets_bill = [t for t in qt_tickets if not t.get("is_attachment")]
        qt_count = len(qt_tickets_bill)
        qt_amount = sum(t.get("amount", 0) for t in qt_tickets_bill)
        # 金额为0的不显示
        if qt_count > 0 or qt_amount > 0:
            ws1.cell(row=row_num, column=1, value="其他费").font = Font(name='Microsoft YaHei UI', bold=True, size=10)
            ws1.cell(row=row_num, column=1).fill = subtotal_fill
            ws1.cell(row=row_num, column=1).border = thin_border
            ws1.cell(row=row_num, column=2, value=qt_count).font = normal_font_s
            ws1.cell(row=row_num, column=2).fill = subtotal_fill
            ws1.cell(row=row_num, column=2).alignment = center_align
            ws1.cell(row=row_num, column=2).border = thin_border
            ws1.cell(row=row_num, column=3, value=qt_amount).font = normal_font_s
            ws1.cell(row=row_num, column=3).fill = subtotal_fill
            ws1.cell(row=row_num, column=3).alignment = center_align
            ws1.cell(row=row_num, column=3).number_format = money_fmt
            ws1.cell(row=row_num, column=3).border = thin_border
            row_num += 1

        row_num += 1
        grand_sum = grand_transit + grand_hotel + jy_amount + bg_amount + lx_amount + qt_amount + grand_subsidy
        for col_idx, val in enumerate(["费用合计", "", grand_sum], start=1):
            cell = ws1.cell(row=row_num, column=col_idx, value=val)
            cell.font = Font(name='Microsoft YaHei UI', bold=True, size=13, color="FFFFFF")
            cell.alignment = center_align
            cell.border = thin_border
        ws1.merge_cells(start_row=row_num, start_column=1, end_row=row_num, end_column=2)
        for col_idx in range(1, 4):
            ws1.cell(row=row_num, column=col_idx).fill = total_fill
        ws1.cell(row=row_num, column=3).number_format = money_fmt

        ws1.column_dimensions['A'].width = 28
        ws1.column_dimensions['B'].width = 16
        ws1.column_dimensions['C'].width = 22

        # ==== Sheet2: 报销明细 ====
        ws2 = wb.create_sheet("报销明细")

        # 颜色定义：跳过=黄色，重复=红色
        skipped_fill = PatternFill("solid", fgColor="FFF7E6")
        skipped_font_color = Font(name='Microsoft YaHei UI', size=10, color="D48806")

        detail_headers = ["序号", "费用类别", "票据类型", "名称", "日期", "出发地", "目的地",
                          "金额(元)", "车次", "乘车人", "出差周期", "原始文件名", "重命名后文件名", "备注"]
        ws2.append(detail_headers)

        for i, ticket in enumerate(self.confirmed_tickets):
            trip_label = ""
            if self.trip_periods and ticket.get("trip_index", 0) > 0:
                trip_label = f"第{ticket['trip_index']}次"
            elif self.trip_periods and ticket.get("trip_index", 0) == 0:
                trip_label = "未归类"

            row = [
                i + 1,
                ticket.get("cost_category", ""),
                ticket.get("ticket_type", ""),
                ticket.get("ticket_desc", ""),
                ticket.get("date", ""),
                ticket.get("departure", ""),
                ticket.get("destination", ""),
                ticket.get("amount", 0),
                ticket.get("train_flight", ""),
                ticket.get("passenger", ""),
                trip_label,
                ticket.get("original_filename", ""),
                ticket.get("renamed_filename", ""),
                ticket.get("notes", ""),
            ]
            ws2.append(row)
            # 跳过标记=黄色
            if ticket.get("skipped") or not ticket.get("confirmed"):
                for col in range(1, len(detail_headers) + 1):
                    ws2.cell(row=i+2, column=col).fill = skipped_fill
                    ws2.cell(row=i+2, column=col).font = skipped_font_color
            # 重复标记=红色，备注写与哪个文件重复
            elif ticket.get("is_duplicate"):
                for col in range(1, len(detail_headers) + 1):
                    ws2.cell(row=i+2, column=col).fill = duplicate_fill
                # 备注列显示与哪个文件重复
                dup_of = ticket.get("duplicate_of", "")
                if dup_of:
                    ws2.cell(row=i+2, column=14).value = f"与[{dup_of}]重复"
            # 附件标记=浅蓝色底，备注写仅附件不计金额
            elif ticket.get("is_attachment"):
                attach_fill = PatternFill("solid", fgColor="E6F3FF")
                attach_font = Font(name='Microsoft YaHei UI', size=10, color="1677FF")
                for col in range(1, len(detail_headers) + 1):
                    ws2.cell(row=i+2, column=col).fill = attach_fill
                    ws2.cell(row=i+2, column=col).font = attach_font
                cur_note = ws2.cell(row=i+2, column=14).value or ""
                ws2.cell(row=i+2, column=14).value = ("仅附件不计金额" + cur_note).strip()

        ws2.freeze_panes = "A2"

        for row_idx, row in enumerate(ws2.iter_rows(min_row=1, max_row=ws2.max_row, max_col=len(detail_headers)), start=1):
            for cell in row:
                cell.border = thin_border
                if row_idx == 1:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = center_align
                else:
                    cell.font = normal_font
                    if cell.column in [1, 2, 3, 5, 8, 11]:
                        cell.alignment = center_align
                    else:
                        cell.alignment = left_align
                    # 仅对无特殊颜色的行设置交替色
                    if row_idx % 2 == 0:
                        has_fill = ws2.cell(row=row_idx, column=1).fill.start_color.rgb
                        if not has_fill or has_fill in ('00000000', '000000'):
                            for c in row:
                                if c.fill.start_color.rgb in ('00000000', '000000'):
                                    c.fill = even_fill
                    if cell.column == 8 and isinstance(cell.value, (int, float)):
                        cell.number_format = money_fmt

        for col in ws2.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.value:
                    val = str(cell.value)
                    char_len = sum(2 if ord(c) > 127 else 1 for c in val)
                    max_len = max(max_len, char_len)
            adjusted = min(max_len + 2, 60)
            ws2.column_dimensions[col_letter].width = max(adjusted, 6)

        # ==== 独立表单：经营费/办公费/零星采购/其他费 ====
        separate_categories = [(cat, COST_TICKET_TYPES.get(cat, [])) for cat in SEPARATE_SHEET_CATEGORIES]

        for cat_name, _ in separate_categories:
            cat_tickets_all = [t for t in self.confirmed_tickets if t.get("cost_category") == cat_name]
            if not cat_tickets_all:
                continue

            ws_cat = wb.create_sheet(cat_name)

            # --- 明细部分 ---
            detail_h = ["序号", "票据类型", "名称", "日期", "金额(元)", "原始文件名", "备注"]
            for col_idx, h in enumerate(detail_h, start=1):
                cell = ws_cat.cell(row=1, column=col_idx, value=h)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center_align
                cell.border = thin_border

            row_num_cat = 2
            seq = 0
            total_amount = 0.0  # 用于合计金额
            for t in cat_tickets_all:
                # 跳过重复或未确认的票据
                if t.get("is_duplicate") or not t.get("confirmed"):
                    continue
                seq += 1
                note = t.get("notes", "")

                row_data = [
                    seq,
                    t.get("ticket_type", ""),
                    t.get("ticket_desc", ""),
                    t.get("date", ""),
                    t.get("amount", 0),
                    t.get("original_filename", ""),
                    note,
                ]
                # 附件票据不计入金额
                if not t.get("is_attachment"):
                    total_amount += t.get("amount", 0)
                
                for col_idx, val in enumerate(row_data, start=1):
                    cell = ws_cat.cell(row=row_num_cat, column=col_idx, value=val)
                    cell.font = normal_font
                    cell.border = thin_border
                    if col_idx == 5 and isinstance(val, (int, float)):
                        cell.number_format = money_fmt
                    if col_idx in [1, 3, 5]:
                        cell.alignment = center_align
                    else:
                        cell.alignment = left_align

                # 颜色标记
                if t.get("is_attachment"):
                    attach_fill2 = PatternFill("solid", fgColor="E6F3FF")
                    for col in range(1, len(detail_h) + 1):
                        ws_cat.cell(row=row_num_cat, column=col).fill = attach_fill2
                    cur_note2 = ws_cat.cell(row=row_num_cat, column=7).value or ""
                    ws_cat.cell(row=row_num_cat, column=7).value = ("仅附件不计金额" + str(cur_note2)).strip()
                elif seq % 2 == 0:
                    for col in range(1, len(detail_h) + 1):
                        ws_cat.cell(row=row_num_cat, column=col).fill = even_fill

                row_num_cat += 1

            # --- 底部合计行（直接接在最后一行后面，不空行） ---
            for col_idx, val in enumerate(["", "", "", "", total_amount, "", ""], start=1):
                cell = ws_cat.cell(row=row_num_cat, column=col_idx, value=val)
                cell.fill = subtotal_fill
                cell.font = subtotal_font
                cell.alignment = center_align
                cell.border = thin_border
                if col_idx == 5:
                    cell.number_format = money_fmt
            # 设置"合计"文字
            ws_cat.cell(row=row_num_cat, column=1, value="合计").font = subtotal_font
            ws_cat.cell(row=row_num_cat, column=1).fill = subtotal_fill
            ws_cat.cell(row=row_num_cat, column=1).alignment = center_align
            ws_cat.cell(row=row_num_cat, column=1).border = thin_border

            # 列宽自适应
            for col in ws_cat.columns:
                max_len = 0
                col_letter = get_column_letter(col[0].column)
                for cell in col:
                    if cell.value:
                        val = str(cell.value)
                        char_len = sum(2 if ord(c) > 127 else 1 for c in val)
                        max_len = max(max_len, char_len)
                adjusted = min(max_len + 2, 60)
                ws_cat.column_dimensions[col_letter].width = max(adjusted, 6)

        wb.save(excel_path)
        self.log(f"Excel报表已生成: {excel_path}", 'success')
        
        self._update_progress_safe(value=90, text="合并PDF...")
        
        self.merge_pdfs()

    def _estimate_subsidy_from_transit_dates(self, tickets_list):
        """根据交通票日期推算出差天数和补贴（无出差周期时的兜底逻辑）
        
        返回 (total_days, start_date_str, end_date_str, subsidy)
        """
        transit_tickets = [t for t in tickets_list
                           if not t.get("is_duplicate") and t.get("confirmed")
                           and t.get("ticket_type") in ["飞机票", "火车票", "汽车票"]]
        dates = []
        for t in transit_tickets:
            if t.get("date") and t.get("date") != "未知日期":
                try:
                    dates.append(datetime.date.fromisoformat(t["date"]))
                except:
                    pass
        if len(dates) >= 2:
            total_days = (max(dates) - min(dates)).days + 1
            start_date = min(dates).strftime("%Y-%m-%d")
            end_date = max(dates).strftime("%Y-%m-%d")
        elif len(dates) == 1:
            total_days = 1
            start_date = dates[0].strftime("%Y-%m-%d")
            end_date = start_date
        else:
            total_days = 0
            start_date = "未知"
            end_date = "未知"
        daily_subsidy = self.config.get("daily_subsidy", 60)
        subsidy = total_days * daily_subsidy
        return total_days, start_date, end_date, subsidy

    def merge_pdfs(self):
        folder = self._get_folder()
        output_dir = os.path.join(folder, EXCLUDED_DIR)
        
        # PDF合并：包含确认+附件，排除重复和跳过
        non_duplicate = [t for t in self.confirmed_tickets
                         if not t.get("is_duplicate") and t.get("confirmed") and not t.get("skipped")]
        
        if not non_duplicate:
            self.log("没有确认的票据，跳过PDF合并", 'warning')
            self._update_progress_safe(value=100, text="处理完成!")
            return
        
        rename_dir = os.path.join(output_dir, "已重命名文件")
        
        non_duplicate.sort(key=lambda x: (TICKET_TYPE_ORDER.get(x.get("ticket_type", ""), 13), x.get("date", "")))

        # 费用类别 → 票据类型映射
        category_map = CATEGORY_TO_TICKET_TYPES
        
        def append_to_doc(doc, src_path, max_dpi=300):
            """将单个票据文件追加到现有fitz文档末尾，支持DPI压缩"""
            ext = os.path.splitext(src_path)[1].lower()
            if ext == '.pdf':
                src_doc = fitz.open(src_path)
                doc.insert_pdf(src_doc)
                src_doc.close()
            elif ext in {'.png', '.jpg', '.jpeg', '.bmp', '.tiff', '.tif', '.webp', '.heic', '.heif'}:
                # PyMuPDF 1.27+: 用空PDF + insert_image(stream=...) 替代 open(image)+new_page
                img = Image.open(src_path)
                
                # DPI压缩：如果DPI大于max_dpi，按比例缩小
                dpi = img.info.get('dpi', (72, 72))
                current_dpi = max(dpi)
                if current_dpi > max_dpi:
                    scale = max_dpi / current_dpi
                    new_width = int(img.width * scale)
                    new_height = int(img.height * scale)
                    img = img.resize((new_width, new_height), Image.Resampling.LANCZOS)
                
                if img.mode != 'RGB':
                    img = img.convert('RGB')
                buf = io.BytesIO()
                # 使用JPEG格式并设置质量为80（1-100），平衡质量和文件大小
                img.save(buf, format='JPEG', quality=80)
                buf.seek(0)
                a4_w, a4_h = fitz.paper_size("a4")
                img_page = doc.new_page(width=a4_w, height=a4_h)
                img_page.insert_image(img_page.rect, stream=buf.getvalue())
        
        for cat_name, cat_ticket_types in category_map.items():
            cat_tickets = [t for t in non_duplicate if t.get("cost_category") == cat_name]
            if not cat_tickets:
                self.log(f"  [{cat_name}] 无票据，跳过", 'info')
                continue
            
            # 按确认票据和附件分开合并
            confirmed_tickets = [t for t in cat_tickets if not t.get("is_attachment")]
            attachment_tickets = [t for t in cat_tickets if t.get("is_attachment")]
            
            # 生成确认票据PDF
            if confirmed_tickets:
                doc = fitz.open()
                for ticket in confirmed_tickets:
                    src_path = os.path.join(rename_dir, ticket.get("renamed_filename", ""))
                    if not os.path.exists(src_path):
                        continue
                    try:
                        append_to_doc(doc, src_path)
                    except Exception as e:
                        self.log(f"PDF合并失败: {ticket.get('renamed_filename', '')} - {e}", 'error')
                
                cat_pdf_path = os.path.join(output_dir, f"{cat_name}票据汇总.pdf")
                doc.save(cat_pdf_path)
                doc.close()
                self.log(f"  [{cat_name}] 已生成确认票据: {cat_pdf_path} ({len(confirmed_tickets)}张)", 'success')
            
            # 生成附件票据PDF
            if attachment_tickets:
                doc = fitz.open()
                for ticket in attachment_tickets:
                    src_path = os.path.join(rename_dir, ticket.get("renamed_filename", ""))
                    if not os.path.exists(src_path):
                        continue
                    try:
                        append_to_doc(doc, src_path)
                    except Exception as e:
                        self.log(f"PDF合并失败: {ticket.get('renamed_filename', '')} - {e}", 'error')
                
                attachment_pdf_path = os.path.join(output_dir, f"{cat_name}票据附件汇总.pdf")
                doc.save(attachment_pdf_path)
                doc.close()
                self.log(f"  [{cat_name}] 已生成附件票据: {attachment_pdf_path} ({len(attachment_tickets)}张)", 'success')
        
        self.log("按类别PDF合并完成!", 'success')
        
        self._update_progress_safe(value=100, text="处理完成!")
        
        # 统计数据（与Excel使用完全相同的计算逻辑）
        # 金额：所有非重复、已确认、非附件票据的金额之和
        total_amount = sum(
            t.get("amount", 0) for t in self.confirmed_tickets
            if not t.get("is_duplicate") and t.get("confirmed") and not t.get("is_attachment")
        )
        duplicate_count = len([t for t in self.confirmed_tickets if t.get("is_duplicate")])
        
        # 出差天数与补贴：与Excel逻辑一致
        daily_subsidy = self.config.get("daily_subsidy", 60)
        if self.trip_periods:
            total_days = sum(p.get("days", 0) for p in self.trip_periods)
            subsidy = total_days * daily_subsidy
        else:
            total_days, _, _, subsidy = self._estimate_subsidy_from_transit_dates(self.confirmed_tickets)
        
        grand_total = total_amount + subsidy
        
        self.log("=" * 60, 'info')
        self.log(f"✅ 处理完成!", 'success')
        self.log(f"费用合计: ¥{total_amount:,.2f}", 'success')
        self.log(f"出差天数: {total_days}天，补贴: ¥{subsidy:,.2f}", 'info')
        self.log(f"总计: ¥{grand_total:,.2f}", 'success')
        if duplicate_count > 0:
            self.log(f"⚠ 重复票据: {duplicate_count}张(已排除)", 'warning')

        self._update_progress_safe(
            result_text=f"✅ 处理完成  费用合计: ¥{total_amount:,.2f}  总计: ¥{grand_total:,.2f}  重复: {duplicate_count}张",
            processing=False,
            start_btn_state='normal'
        )

    def open_output_dir(self):
        folder = self.folder_path.get().strip()
        output_dir = os.path.join(folder, EXCLUDED_DIR)
        if os.path.exists(output_dir):
            os.startfile(output_dir)

    def view_excel(self):
        folder = self.folder_path.get().strip()
        excel_path = os.path.join(folder, EXCLUDED_DIR, "报销统计表.xlsx")
        if os.path.exists(excel_path):
            os.startfile(excel_path)

    def show_help(self):
        """显示使用说明窗口，强制写入 DATA_DIR/help.html（每次都根据最新内嵌模板重写，确保是最新版本）"""
        ensure_data_dir()
        help_path = os.path.join(DATA_DIR, HELP_FILE)
        
        help_html = '''
<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<title>差旅报销助手 - 使用说明</title>
<style>
    body { font-family: "Microsoft YaHei UI", Arial, sans-serif; line-height: 1.8; color: #333; max-width: 960px; margin: 40px auto; padding: 0 20px; background: #f5f6f8; }
    .container { background: white; padding: 40px; border-radius: 8px; box-shadow: 0 2px 8px rgba(0,0,0,0.1); }
    h1 { color: #1677ff; text-align: center; border-bottom: 3px solid #1677ff; padding-bottom: 15px; }
    h2 { color: #1677ff; margin-top: 30px; border-left: 4px solid #1677ff; padding-left: 12px; }
    h3 { color: #333; margin-top: 20px; }
    .section { margin-bottom: 25px; }
    .step { background: #f8f9fa; border-left: 4px solid #52c41a; padding: 15px 20px; margin: 10px 0; border-radius: 4px; }
    .step-title { font-weight: bold; color: #52c41a; font-size: 16px; }
    .note { background: #fff7e6; border: 1px solid #faad14; padding: 12px 16px; border-radius: 4px; margin: 15px 0; }
    .note-title { color: #d48806; font-weight: bold; }
    .warning { background: #fff1f0; border: 1px solid #ff4d4f; padding: 12px 16px; border-radius: 4px; margin: 15px 0; }
    .warning-title { color: #ff4d4f; font-weight: bold; }
    ul, ol { margin-left: 20px; }
    li { margin: 8px 0; }
    code { background: #f0f0f0; padding: 2px 6px; border-radius: 3px; font-family: Consolas, monospace; }
    .keyboard { background: #e8f4ff; border: 1px solid #1677ff; padding: 2px 8px; border-radius: 4px; font-family: Consolas, monospace; font-size: 14px; }
    .table { width: 100%; border-collapse: collapse; margin: 15px 0; }
    .table th, .table td { border: 1px solid #e0e0e0; padding: 10px 15px; text-align: left; }
    .table th { background: #1677ff; color: white; font-weight: bold; }
    .table tr:nth-child(even) { background: #f8f9fa; }
    .highlight { color: #1677ff; font-weight: bold; }
    .badge { display: inline-block; padding: 1px 8px; border-radius: 10px; font-size: 12px; color: white; margin-right: 6px; }
    .b-new { background: #52c41a; }
    .b-imp { background: #1677ff; }
    .b-tip { background: #faad14; }
</style>
</head>
<body>
<div class="container">
    <h1>📋 差旅报销助手 - 使用说明</h1>

    <div class="section">
        <h2>一、软件简介</h2>
        <p>差旅报销助手是一款专业的票据处理工具，支持自动识别、分类、整理各类差旅 / 经营 / 办公 / 采购票据，自动生成 Excel 报表和按类别合并 PDF，大幅提升报销效率。</p>
        <ul>
            <li>🔍 自动 OCR 识别票据信息（日期、金额、票据类型、乘车人、出发地 / 目的地等）</li>
            <li>📚 智能记忆库（内置 149 个关键词，可导入 / 导出 / 一键训练扩充）</li>
            <li>🎯 一键训练（左右分栏看 PDF / 图片预览，批量录入新关键词）</li>
            <li>📁 批量规范化重命名票据文件</li>
            <li>📊 自动生成 Excel 报销统计表（多 Sheet 费用汇总 + 明细）</li>
            <li>📄 按费用类别合并 PDF 文件（交通 / 住宿 / 经营 / 办公 / 零星采购 / 其他）</li>
            <li>⚡ 智能匹配出差周期，自动计算出差天数与每日补贴</li>
            <li>🔁 重复票据自动检测，左右对比人工复核</li>
            <li>🚗 车辆使用费报销模式（统一归为交通费/其他，不计算出差天数，只汇总金额）</li>
        </ul>
    </div>

    <div class="section">
        <h2>二、使用前准备</h2>

        <div class="step">
            <div class="step-title">1. 准备票据文件</div>
            <p>把所有需要报销的票据文件放到同一个文件夹内（可带子文件夹，软件会自动递归扫描），支持以下格式：</p>
            <ul>
                <li><code>.pdf</code> - PDF 文档</li>
                <li><code>.png</code>、<code>.jpg</code>、<code>.jpeg</code> - 常见图片格式</li>
                <li><code>.bmp</code>、<code>.tiff</code>、<code>.tif</code>、<code>.webp</code> - 其他图片格式</li>
                <li><code>.heic</code>、<code>.heif</code> - iPhone 照片格式</li>
            </ul>
            <div class="note">
                <div class="note-title">扫描规则</div>
                <p>选择文件夹时软件会自动递归子目录；但会自动跳过已经生成过的「<code>报销整理结果</code>」目录，避免重复处理输出文件。</p>
            </div>
        </div>

        <div class="step">
            <div class="step-title">2. 配置 OCR（可选但推荐）</div>
            <p>点击主界面「⚙ 设置」按钮，配置百度智能云 OCR API，可以显著提高字段识别准确率。软件已内置多层 OCR 质量优化，即使 API 偶尔识别错误也能自动纠错：</p>
            <ol>
                <li>访问百度智能云官网 <a href="https://cloud.baidu.com" target="_blank">https://cloud.baidu.com</a></li>
                <li>在控制台新建「文字识别 OCR」应用，获取 <code>API Key</code> 和 <code>Secret Key</code></li>
                <li>回到软件「设置」填入并保存</li>
            </ol>
            <div class="note">
                <div class="note-title">💡 不配置 OCR 也能用</div>
                <p>不配置 OCR 时，软件仍然可以读取 PDF 自带文本、提取文件名 / 大小 / 日期等信息，只是需要手动补全字段。</p>
            </div>
            <div class="note">
                <div class="note-title">🏁 内建 OCR 质量优化</div>
                <ul>
                    <li><strong>图像预处理</strong>：自动尝试对比度增强、锐化、二值化、灰度、降噪等多种模式，挑识别字数最多的结果</li>
                    <li><strong>多倍率重试</strong>：1× / 1.5× / 2× 放大倍数 × 多种预处理组合，自动对比取最优</li>
                    <li><strong>字形纠错</strong>：自动修正常见 OCR 错误（如 发祟→发票、佥额→金额、车欠→次 等）</li>
                    <li><strong>多页 PDF</strong>：先读内嵌文字 → 内嵌不足时将每一页渲染为高 DPI 图分别 OCR，自动合并所有页的识别结果</li>
                    <li><strong>主界面选项</strong>：「强制使用 OCR 识别」可根据发票质量自由切换</li>
                </ul>
            </div>
            <div class="note">
                <div class="note-title">🚗 车辆使用费报销模式</div>
                <p>如果您的报销是<strong>车辆使用费</strong>（如私车公用、汽车租赁等），可在「⚙ 设置」中勾选「车辆使用费报销模式」。开启后：</p>
                <ul>
                    <li>所有票据统一归为「交通费 / 其他」，不进行智能分类</li>
                    <li>Excel 报表不计算出差天数和补贴，只汇总所有票据的合计金额</li>
                    <li>默认不开启，仅在车辆使用费报销场景下使用</li>
                </ul>
            </div>
        </div>

        <div class="step">
            <div class="step-title">3. 记忆库说明</div>
            <p>软件内置了 <span class="highlight">149 个常见票据关键词</span>，覆盖 6 大费用类别、12 种票据类型：</p>
            <table class="table">
                <tr><th>费用类别</th><th>票据类型</th><th>关键词数量</th></tr>
                <tr><td>交通费</td><td>飞机票、火车票、汽车票、出租车票、公交地铁票、其他</td><td>79</td></tr>
                <tr><td>住宿费</td><td>住宿票</td><td>14</td></tr>
                <tr><td>经营费</td><td>餐饮票、香烟、酒水、茶叶</td><td>47</td></tr>
                <tr><td>办公费 / 零星采购 / 其他费</td><td>可在设置中自定义</td><td>-</td></tr>
            </table>
            <p>如果需要增加自己公司常见的关键词，有 3 种方式：</p>
            <ol>
                <li>在「📚 记忆库」管理界面手动逐条添加</li>
                <li>在「📚 记忆库」中点「一键训练」，边看票据边批量录入（推荐）</li>
                <li>导出 JSON 后用编辑器批量编辑，再从「记忆库 → 导入」批量加载</li>
            </ol>
        </div>
    </div>

    <div class="section">
        <h2>三、完整操作流程</h2>

        <h3>步骤 1：选择票据文件夹</h3>
        <ol>
            <li>点击主界面「浏览...」，选择包含票据的根目录</li>
            <li>也可以直接在输入框粘贴文件夹路径</li>
        </ol>

        <h3>步骤 2：开始处理</h3>
        <ol>
            <li>点击「<strong>▶ 开始处理</strong>」，软件会自动扫描 → OCR → 记忆库匹配 → 提取字段 → 规范化重命名 → 逐个弹出确认窗口</li>
            <li>进度条实时显示当前进度，日志区打印每一张票据的结果</li>
            <li>
                <span class="badge b-imp">部分处理</span>处理过程中若想中途截止，点击「<strong>⏭ 部分处理</strong>」即可停止识别，按已经确认 / 待确认的票据继续走后续报表流程。
            </li>
        </ol>

        <div class="step">
            <div class="step-title">步骤 3：票据确认（逐个核对）</div>
            <p>识别完成后逐个弹出票据确认窗口，左侧是票据 PDF / 图片预览（<span class="keyboard">Ctrl</span> + 滚轮缩放、鼠标拖拽平移），右侧是可编辑的全部字段。</p>

            <h3>上排 4 个操作按钮</h3>
            <table class="table">
                <tr><th>按钮</th><th>功能</th><th>对报表的影响</th></tr>
                <tr><td>✓ 确认</td><td>把当前票据纳入报销金额</td><td>进入金额合计 + 合并 PDF</td></tr>
                <tr><td>📎 附件</td><td>把当前票据作为附件</td><td>合并进 PDF，但不计入报销金额合计</td></tr>
                <tr><td>→ 跳过</td><td>跳过此票据</td><td>不进入金额合计，也不进入合并 PDF</td></tr>
                <tr><td>■ 停止</td><td>终止整批确认</td><td>仅把已经点击过「确认 / 附件」的票据纳入后续流程</td></tr>
            </table>

            <h3>下排 3 个按钮</h3>
            <table class="table">
                <tr><th>按钮</th><th>功能</th></tr>
                <tr><td>✓ 全部确认</td><td>剩余所有票据 <strong>一次性全部标记为「确认」</strong></td></tr>
                <tr><td>清除数值</td><td>清空名称、出发地、目的地、车次、乘车人、备注字段（保留日期和金额）</td></tr>
                <tr><td>📚 记忆库</td><td>直接打开记忆库管理，查看 / 新增 / 删除关键词并立即生效</td></tr>
            </table>

            <div class="note">
                <div class="note-title">📚 记忆库联动</div>
                <p>点「记忆库」新增的关键词，回到当前确认窗口再点「全部确认」时会立即生效，票据类型识别准确率会随着记忆库扩充越用越高。</p>
            </div>

            <div class="note">
                <div class="note-title">🚆 字段显示规则</div>
                <p>不同票据类型的字段显示规则如下：</p>
                <table class="table">
                    <tr><th>字段</th><th>火车票</th><th>住宿票</th><th>其他所有类型</th></tr>
                    <tr><td>名称</td><td>OCR 识别</td><td>OCR 识别</td><td>OCR 识别</td></tr>
                    <tr><td>出发地</td><td>✅ OCR 提取</td><td>❌ 空</td><td>❌ 空</td></tr>
                    <tr><td>目的地</td><td>✅ OCR 提取</td><td>✅ OCR 提取</td><td>❌ 空</td></tr>
                    <tr><td>车次</td><td>✅ OCR 提取</td><td>❌ 空</td><td>❌ 空</td></tr>
                    <tr><td>乘车人</td><td>✅ OCR 提取</td><td>❌ 空</td><td>❌ 空</td></tr>
                    <tr><td>备注</td><td>❌ 空</td><td>❌ 空</td><td>❌ 空</td></tr>
                </table>
                <p>车辆使用费模式下，名称也会强制为空。备注字段所有票据类型均默认为空，用户可手动填写。</p>
            </div>
        </div>

        <div class="step">
            <div class="step-title">步骤 4：重复票据检测</div>
            <p>全部「单张确认」结束后，软件会自动比对票据信息，检测疑似重复：</p>
            <ul>
                <li>发现重复时弹出左右对比窗口，并排显示两张票据</li>
                <li>使用 <span class="keyboard">Ctrl</span> + 滚轮同步缩放查看细节</li>
                <li>选择「确定重复」→ 重复票据自动丢弃不计金额；「不是重复」→ 两张都保留</li>
            </ul>
        </div>

        <div class="step">
            <div class="step-title">步骤 5：设置出差周期</div>
            <p>在汇总窗口设置出差周期（用于：① 划分天数 ② 乘以每日补贴 ③ 把票据归类到相应周期）：</p>
            <ul>
                <li>点击「📅 设置出差周期」</li>
                <li>软件会根据交通费 / 住宿费日期自动推算开始/结束日期（可手动改）</li>
                <li>「➕ 添加」可追加多条出差周期</li>
                <li>结束日期不能早于开始日期；不连续的出差周期分别统计</li>
            </ul>
        </div>

        <div class="step">
            <div class="step-title">步骤 6：未归类票据处理</div>
            <p>如果有票据日期不在任何出差周期内（例如出差前后的办公费），软件会询问：</p>
            <ul>
                <li>选择「单独统计」→ 不归类，汇总到报表顶部的「未分类」小计中</li>
                <li>选择具体周期编号 → 手动归入该周期</li>
            </ul>
        </div>

        <div class="step">
            <div class="step-title">步骤 7：查看结果 / 二次调整</div>
            <p>生成完报表后，汇总窗口会出现 4 个快捷按钮：</p>
            <ul>
                <li><strong>📂 打开结果文件夹</strong>：定位到票据目录下的 <code>报销整理结果</code> 文件夹</li>
                <li><strong>📊 打开 Excel</strong>：直接打开 <code>报销统计表.xlsx</code></li>
                <li><strong>📅 修改出差周期</strong>：改周期 → 自动重算补贴、重生成所有报表</li>
                <li><strong>✏️ 调整分类</strong>：打开表格编辑视图，直接改费用类别 / 票据类型 / 金额 / 日期，点「确认修改」自动重生成报表</li>
            </ul>
        </div>
    </div>

    <div class="section">
        <h2>四、📚 记忆库管理与一键训练</h2>

        <div class="step">
            <div class="step-title">记忆库管理主界面</div>
            <p>从主界面或票据确认窗口点「📚 记忆库」打开。功能按钮：</p>
            <table class="table">
                <tr><th>按钮</th><th>功能</th><th>说明</th></tr>
                <tr><td>➕ 添加</td><td>手动新增关键词</td><td>一个关键词可以映射「费用类别 + 票据类型」</td></tr>
                <tr><td>🗑 删除</td><td>删除选中的关键词</td><td>仅删除用户自定义的；内置的 149 个系统关键词不会被真正删掉</td></tr>
                <tr><td>🔃 刷新</td><td>重新从磁盘加载记忆库</td><td>调试或修改 JSON 文件后使用</td></tr>
                <tr><td>📥 导入</td><td>从 JSON 文件批量导入关键词</td><td>支持 3 种合并模式；支持带 <code>//</code>、<code>/* */</code> 注释的 JSON</td></tr>
                <tr><td>📤 导出</td><td>导出用户自定义关键词</td><td>只会导出「用户新增/修改」的部分，不会把系统内置的 149 个词重复导出</td></tr>
                <tr><td>🎯 一键训练</td><td>打开批量训练窗口</td><td>见下一节</td></tr>
            </table>
        </div>

        <div class="step">
            <div class="step-title">一键训练（批量录入关键词）</div>
            <p>适用于「公司常见发票种类很多，想一次性把识别规则喂进去」的场景。窗口打开默认最大化：</p>
            <ol>
                <li>点击「🎯 一键训练」→ 选择存放原始票据的文件夹</li>
                <li>软件自动扫描该目录（自动跳过「报销整理结果」），按文件名顺序逐个处理</li>
                <li>左右分栏预览：<strong>左侧 PDF / 图片预览、右侧 OCR 文本 + 分类 / 票据类型 / 关键词</strong></li>
                <li>软件会 <strong>智能预填</strong>：先用内置 149 词和现有自定义词匹配，自动建议分类、票据类型</li>
                <li>
                    <strong>候选关键词（最多 4 个，按置信度排序）</strong>：
                    <ul>
                        <li>从「销售方名称、货物或应税劳务/服务名称、备注」等结构化字段优先提取，高置信关键词会自动加 <code class="highlight">★</code> 前缀</li>
                        <li>自动过滤<strong>已在记忆库</strong>的关键词、<strong>判断词</strong>、<strong>停用词</strong>，只展示你真正需要训练的新词</li>
                        <li>长度偏置 + 保序去重：长词优先、先出现的优先</li>
                    </ul>
                </li>
                <li>关键词输入框支持用中文顿号「、」或逗号「，」分隔一次录入多个关键词；保存入库时会自动去掉 ★ 前缀</li>
                <li>底部 <strong>3 个按钮</strong>：保存并下一个 (Enter)、跳过 (→)、完成 (Esc)</li>
            </ol>
            <div class="note">
                <div class="note-title">⌨️ 一键训练快捷键</div>
                <ul>
                    <li><span class="keyboard">Enter</span>：保存并下一个</li>
                    <li><span class="keyboard">→</span>：跳过当前文件</li>
                    <li><span class="keyboard">Esc</span>：结束训练</li>
                </ul>
            </div>
            <div class="note">
                <div class="note-title">💡 ★ 前缀的含义</div>
                <p>带 <code class="highlight">★</code> 的候选表示这个词是从发票的「销售方名称」「货物或服务名称」等权威结构化字段直接提取的，置信度非常高，建议<strong>优先勾选</strong>。★ 前缀仅用于在训练界面提示优先级，保存到记忆库时会自动去除。</p>
            </div>
        </div>
    </div>

    <div class="section">
        <h2>五、输出文件说明</h2>
        <p>所有输出保存在票据目录下的「<span class="highlight">报销整理结果</span>」子目录中：</p>

        <table class="table">
            <tr><th>文件名 / 子目录</th><th>说明</th></tr>
            <tr><td>报销统计表.xlsx</td><td>Excel 多 Sheet：费用汇总 + 报销明细 + 每个非交通费类别的独立明细 Sheet</td></tr>
            <tr><td>交通费票据汇总.pdf</td><td>交通费（飞机 / 火车 / 汽车 / 出租 / 公交地铁）合并的 PDF</td></tr>
            <tr><td>住宿费票据汇总.pdf</td><td>住宿费合并的 PDF</td></tr>
            <tr><td>经营费票据汇总.pdf</td><td>经营费（餐饮票 / 香烟 / 酒水 / 茶叶）合并的 PDF</td></tr>
            <tr><td>办公费票据汇总.pdf</td><td>办公费合并的 PDF</td></tr>
            <tr><td>零星采购票据汇总.pdf</td><td>零星采购合并的 PDF</td></tr>
            <tr><td>其他费票据汇总.pdf</td><td>其他费合并的 PDF</td></tr>
            <tr><td>重命名后的票据</td><td>按「<code>类别_票据类型_YYYYMMDD_名称_金额</code>」命名的原始文件副本</td></tr>
        </table>

        <h3>Excel 报表内容</h3>
        <ul>
            <li><strong>费用汇总</strong>：按出差周期横向统计（交通费 / 住宿费 / 餐饮票 / 香烟 / 酒水 / 茶叶 / 办公费 / 零星采购 / 其他 / 补贴 / 合计）</li>
            <li><strong>报销明细</strong>：所有票据的长表（含周期、费用类别、票据类型、名称、日期、金额、出发地 / 目的地、车次、乘车人、备注等）</li>
            <li><strong>各分类独立明细</strong>：经营费 / 办公费 / 零星采购 / 其他费各自独立的明细 Sheet，末尾有合计行</li>
            <li><strong>车辆使用费模式</strong>：开启后不计算出差天数和补贴，所有票据统一归为「交通费 / 其他」，报表只汇总合计金额</li>
        </ul>
    </div>

    <div class="section">
        <h2>六、费用类别与票据类型</h2>
        <table class="table">
            <tr><th>费用类别</th><th>票据类型</th><th>说明</th></tr>
            <tr><td rowspan="5">交通费</td><td>飞机票</td><td>机票、航班号、登机牌、行程单等</td></tr>
            <tr><td>火车票</td><td>中国铁路、高铁、动车、城际列车、直达/特快/快速/普通列车等</td></tr>
            <tr><td>汽车票</td><td>长途汽车、大巴、客运站等</td></tr>
            <tr><td>出租车票</td><td>出租车、打车、滴滴、网约车等</td></tr>
            <tr><td>公交地铁票</td><td>公交、地铁、轨道交通、BRT 等</td></tr>
            <tr><td>住宿费</td><td>住宿票</td><td>酒店、宾馆、旅馆、民宿等</td></tr>
            <tr><td rowspan="4">经营费</td><td>餐饮票</td><td>餐厅、饭店、快餐等</td></tr>
            <tr><td>香烟</td><td>烟草、卷烟、雪茄等</td></tr>
            <tr><td>酒水</td><td>白酒、红酒、啤酒等</td></tr>
            <tr><td>茶叶</td><td>茶叶、绿茶、红茶等</td></tr>
            <tr><td>办公费</td><td>可自定义</td><td>在「⚙ 设置」中自定义包含的票据类型</td></tr>
            <tr><td>零星采购</td><td>可自定义</td><td>在「⚙ 设置」中配置</td></tr>
            <tr><td>其他费</td><td>可自定义</td><td>在「⚙ 设置」中配置</td></tr>
        </table>
    </div>

    <div class="section">
        <h2>七、快捷键</h2>
        <table class="table">
            <tr><th>场景</th><th>快捷键</th><th>功能</th></tr>
            <tr><td rowspan="4">票据预览 / 重复对比区</td><td><span class="keyboard">Ctrl</span> + <span class="keyboard">滚轮</span></td><td>缩放票据 PDF / 图片</td></tr>
            <tr><td>鼠标左键拖拽</td><td>平移放大后的预览图</td></tr>
            <tr><td><span class="keyboard">滚轮</span></td><td>上下滚动预览区</td></tr>
            <tr><td><span class="keyboard">Shift</span> + <span class="keyboard">滚轮</span></td><td>左右滚动预览区</td></tr>
            <tr><td rowspan="3">一键训练窗口</td><td><span class="keyboard">Enter</span></td><td>保存并下一个</td></tr>
            <tr><td><span class="keyboard">→</span></td><td>跳过当前文件</td></tr>
            <tr><td><span class="keyboard">Esc</span></td><td>结束训练</td></tr>
        </table>
    </div>

    <div class="warning">
        <div class="warning-title">⚠️ 注意事项</div>
        <ul>
            <li>生成报表或重生成前，请确认 Excel 和已输出的 PDF 没有被 WPS / Excel / PDF 阅读器打开，否则文件被锁定无法覆盖保存</li>
            <li>「📎 附件」的票据会合并到对应类别的 PDF，但不计入报销金额合计；「→ 跳过」的票据不会出现在最终报表中</li>
            <li>自动检测到的「重复票据」，只要你在对比窗口没手动选择「确定重复」，就不会被丢弃</li>
            <li>一键训练和导入记忆库时，都会自动跳过已经存在的关键词组合，不会重复写库</li>
            <li>「导出记忆库」只导出用户自定义内容；系统内置的 149 个关键词跟随程序内置</li>
            <li>导入 JSON 支持 <code>// 行注释</code> 和 <code>/* 块注释 */</code>，便于手工编辑</li>
            <li>OCR 过程中如果遇到特别模糊的发票，软件已尝试多种组合对比取最优；如果仍然不准，请直接在确认窗口改字段或加入记忆库</li>
        </ul>
    </div>

    <div class="note">
        <div class="note-title">💡 使用提示</div>
        <ul>
            <li>建议先备份原始票据文件夹</li>
            <li>票据图片清晰度越高（≥300 DPI），OCR 识别效果越好</li>
            <li>识别不准的地方直接在确认窗口改字段；经常出现识别错误的场景请加一条记忆库关键词</li>
            <li><strong>建议定期一键训练</strong>：每拿到一批新的发票就训练一遍，把供应商/酒店品牌记忆下来</li>
            <li>出差周期和分类可以反复修改；每次点击「确认修改」后报表会全自动重新生成并覆盖</li>
            <li>「⚙ 设置 → 每日补贴标准」是按人天计</li>
            <li><strong>图像型 PDF 推荐开「强制使用 OCR」</strong></li>
        </ul>
    </div>

    <div class="section">
        <h2>八、常见问题 FAQ</h2>
        <h3>Q1：识别的信息不准确怎么办？</h3>
        <p>A：在票据确认窗口中直接修改右侧字段；如果同类型票据经常识别错，在「📚 记忆库」里增加对应关键词，后续同类票据会自动识别正确。</p>

        <h3>Q2：如何添加新的出差周期？</h3>
        <p>A：在出差周期设置窗口点击「➕ 添加」按钮，即可追加一行开始/结束日期输入。</p>

        <h3>Q3：不想让某些票据计入金额怎么办？</h3>
        <p>A：确认时点「📎 附件」即可。附件会合并到对应类别的 PDF，方便财务查验，但不计入报销金额合计。</p>

        <h3>Q4：出差天数和补贴是怎么计算的？</h3>
        <p>A：按每个出差周期的「结束日期 − 开始日期 + 1」得到天数；然后乘以「⚙ 设置」里配置的每日补贴标准；多个出差周期分别计算后累加。</p>

        <h3>Q5：「一键训练」和手动添加关键词有什么区别？</h3>
        <p>A：手动添加适合 1–2 个词应急；「一键训练」可以批量看完整个文件夹的 PDF / 图片，每张票据上多个关键词一次录入，还会自动预填分类与票据类型，效率更高。</p>

        <h3>Q6：记忆库的关键词存在哪里？发给同事能用吗？</h3>
        <p>A：记忆库 JSON 文件存放在 <code>C:\\TravelReimbursement\\</code> 目录下（<code>custom_keywords.json</code>），仅保存用户自定义的增量关键词。系统内置的 149 个关键词跟随程序内置，同事直接双击 EXE 即可使用。如需共享自定义关键词，可在「记忆库」界面导出后发给对方导入。</p>

        <h3>Q7：导入记忆库时报「JSON 格式错误」？</h3>
        <p>A：请确认文件是 UTF-8 编码。本软件已兼容常见的 <code>//</code> 行注释和 <code>/* */</code> 块注释；如果仍然失败，尝试用编辑器把 JSON 校验一遍再导入。</p>

        <h3>Q8：什么时候用「强制使用 OCR」？什么时候关闭？</h3>
        <p>A：<strong>关闭（默认）</strong>：正规电子发票 PDF，内嵌文本完整准确，优先读内嵌文字速度快。<strong>开启</strong>：① PDF 是图片扫描件 ② 内嵌文字乱码或缺字段 ③ 增值税发票图片版 ④ 多页 PDF 需要逐页识别。</p>

        <h3>Q9：一键训练时出现带 ★ 的候选，我要不要改它？</h3>
        <p>A：通常不用改。★ 表示这个词是从发票的「销售方名称」「货物或应税劳务、服务名称」等权威结构化字段直接提取的，出错率极低。你只需要确认分类和票据类型是否正确即可。</p>

        <h3>Q10：什么是「车辆使用费报销模式」？</h3>
        <p>A：这是一种特殊的报销模式，适用于<strong>车辆使用费（如私车公用、汽车租赁等）</strong>的场景。开启后所有票据统一归为「交通费 / 其他」，不计算出差天数和补贴，只汇总金额。在「⚙ 设置」中勾选即可开启。</p>

        <h3>Q11：「清除数值」按钮会清空哪些字段？</h3>
        <p>A：会清空名称、出发地、目的地、车次、乘车人、备注字段，但<strong>保留日期和金额</strong>。这样可以重新识别票据的其他信息，同时避免重复输入日期和金额。</p>
    </div>

    <hr>
    <p style="text-align: center; color: #999; margin-top: 30px;">
        如有问题，请查看说明或添加13951689621微信获取技术支持。
    </p>
</div>
</body>
</html>
        '''
        with open(help_path, 'w', encoding='utf-8') as f:
            f.write(help_html)
        os.startfile(help_path)



def main():
    # 初始化记忆库
    init_memory_db()
    
    root = tk.Tk()
    app = TravelReimbursementApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
