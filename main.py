import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime, timedelta
import json
import os
import shutil

# 数据文件路径
DATA_FILE = "recycle_data.json"
BACKUP_DIR = "backups"

# 旧物类型列表（按常用程度排序）
ITEM_TYPES = ["电子产品", "衣物", "家具", "书籍", "塑料制品", "金属制品", "纸制品", "玻璃制品", "其他"]

# 确保备份目录存在
if not os.path.exists(BACKUP_DIR):
    os.makedirs(BACKUP_DIR)

def load_data():
    """加载数据"""
    if not os.path.exists(DATA_FILE):
        return {"records": [], "next_id": 1, "indexes": {"by_type": {}, "by_date": {}}}
    try:
        with open(DATA_FILE, 'r', encoding='utf-8') as f:
            data = json.load(f)
            # 兼容旧格式
            if isinstance(data, list):
                converted_data = {
                    "records": data,
                    "next_id": len(data) + 1,
                    "indexes": {"by_type": {}, "by_date": {}}
                }
                rebuild_indexes(converted_data)
                return converted_data
            # 确保索引存在
            if "indexes" not in data:
                data["indexes"] = {"by_type": {}, "by_date": {}}
                rebuild_indexes(data)
            return data
    except Exception as e:
        print(f"加载数据错误: {e}")
        return {"records": [], "next_id": 1, "indexes": {"by_type": {}, "by_date": {}}}

def save_data(data):
    """保存数据（带备份机制）"""
    try:
        # 先创建备份
        if os.path.exists(DATA_FILE):
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_path = os.path.join(BACKUP_DIR, f"recycle_data_{timestamp}.json")
            shutil.copy2(DATA_FILE, backup_path)
            
            # 只保留最近10个备份
            backups = sorted([f for f in os.listdir(BACKUP_DIR) if f.startswith("recycle_data_")], reverse=True)
            for old_backup in backups[10:]:
                try:
                    os.remove(os.path.join(BACKUP_DIR, old_backup))
                except:
                    pass
        
        # 保存新数据
        with open(DATA_FILE, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        return True
    except Exception as e:
        print(f"保存数据错误: {e}")
        messagebox.showerror("错误", f"保存数据失败：{str(e)}")
        return False

def rebuild_indexes(data):
    """重建索引"""
    indexes = {"by_type": {}, "by_date": {}}
    
    for idx, record in enumerate(data["records"]):
        # 按类型索引
        item_type = record["type"]
        if item_type not in indexes["by_type"]:
            indexes["by_type"][item_type] = []
        indexes["by_type"][item_type].append(idx)
        
        # 按日期索引（只取年月日）
        if "recycle_time" in record:
            try:
                date_part = record["recycle_time"].split()[0]
                if date_part not in indexes["by_date"]:
                    indexes["by_date"][date_part] = []
                indexes["by_date"][date_part].append(idx)
            except:
                pass
    
    data["indexes"] = indexes

def add_record(data, record):
    """添加记录并更新索引"""
    idx = len(data["records"])
    data["records"].append(record)
    
    # 更新索引
    item_type = record["type"]
    if item_type not in data["indexes"]["by_type"]:
        data["indexes"]["by_type"][item_type] = []
    data["indexes"]["by_type"][item_type].append(idx)
    
    # 按日期索引
    try:
        date_part = record["recycle_time"].split()[0]
        if date_part not in data["indexes"]["by_date"]:
            data["indexes"]["by_date"][date_part] = []
        data["indexes"]["by_date"][date_part].append(idx)
    except:
        pass

def export_to_excel(records, filepath):
    """导出数据到Excel"""
    try:
        # 尝试使用openpyxl
        from openpyxl import Workbook
        from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
        
        wb = Workbook()
        ws = wb.active
        ws.title = "旧物回收记录"
        
        # 标题样式
        header_font = Font(bold=True, size=12)
        header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        header_font_white = Font(bold=True, size=12, color="FFFFFF")
        center_alignment = Alignment(horizontal="center", vertical="center")
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # 写入标题行
        headers = ["编号", "旧物类型", "数量", "单价(元)", "总价(元)", "回收时间"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = header_font_white
            cell.fill = header_fill
            cell.alignment = center_alignment
            cell.border = thin_border
        
        # 写入数据
        for row_idx, record in enumerate(records, 2):
            ws.cell(row=row_idx, column=1, value=record.get("id", "")).border = thin_border
            ws.cell(row=row_idx, column=2, value=record.get("type", "")).border = thin_border
            ws.cell(row=row_idx, column=3, value=record.get("quantity", 0)).border = thin_border
            ws.cell(row=row_idx, column=4, value=record.get("price", 0)).border = thin_border
            ws.cell(row=row_idx, column=5, value=record.get("total_price", 0)).border = thin_border
            ws.cell(row=row_idx, column=6, value=record.get("recycle_time", "")).border = thin_border
        
        # 调整列宽
        ws.column_dimensions['A'].width = 8
        ws.column_dimensions['B'].width = 15
        ws.column_dimensions['C'].width = 10
        ws.column_dimensions['D'].width = 12
        ws.column_dimensions['E'].width = 12
        ws.column_dimensions['F'].width = 20
        
        wb.save(filepath)
        return True
        
    except ImportError:
        # 如果没有openpyxl，使用csv格式
        try:
            import csv
            with open(filepath, 'w', newline='', encoding='utf-8-sig') as f:
                writer = csv.writer(f)
                writer.writerow(["编号", "旧物类型", "数量", "单价(元)", "总价(元)", "回收时间"])
                for record in records:
                    writer.writerow([
                        record.get("id", ""),
                        record.get("type", ""),
                        record.get("quantity", 0),
                        record.get("price", 0),
                        record.get("total_price", 0),
                        record.get("recycle_time", "")
                    ])
            return True
        except Exception as e:
            print(f"导出CSV错误: {e}")
            return False
    except Exception as e:
        print(f"导出Excel错误: {e}")
        return False

class RecycleSystem:
    def __init__(self, root):
        self.root = root
        self.root.title("旧物回收信息登记与统计系统 v2.0")
        self.root.geometry("900x700")
        self.root.resizable(True, True)
        
        # 加载数据
        self.data = load_data()
        
        # 创建界面
        self.create_widgets()
        
        # 绑定快捷键
        self.root.bind('<Return>', self.handle_enter_key)
    
    def create_widgets(self):
        # 创建标签页
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # 登记页面
        self.register_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.register_frame, text="旧物信息登记")
        self.create_register_page()
        
        # 查询页面
        self.query_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.query_frame, text="回收记录查询")
        self.create_query_page()
        
        # 统计页面
        self.stats_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.stats_frame, text="回收统计")
        self.create_stats_page()
        
        # 状态栏
        self.status_bar = ttk.Label(self.root, text="就绪", relief=tk.SUNKEN, anchor=tk.W)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)
        self.update_status()
    
    def update_status(self):
        """更新状态栏"""
        total_records = len(self.data["records"])
        self.status_bar.config(text=f"当前记录数：{total_records} 条")
    
    def handle_enter_key(self, event):
        """处理回车键"""
        current_tab = self.notebook.index(self.notebook.select())
        if current_tab == 0:  # 登记页面
            # 检查当前焦点在哪个输入框
            focus_widget = self.root.focus_get()
            if focus_widget == self.quantity_entry:
                # 数量输入完成，焦点移到价格
                self.price_entry.focus_set()
            elif focus_widget == self.price_entry:
                # 价格输入完成，自动提交
                self.submit_register()
    
    def create_register_page(self):
        # 标题
        title_label = ttk.Label(self.register_frame, text="旧物回收信息登记", font=("Arial", 18, "bold"))
        title_label.pack(pady=15)
        
        # 快捷选择区域
        quick_frame = ttk.LabelFrame(self.register_frame, text="快捷选择（点击快速录入类型）", padding=10)
        quick_frame.pack(pady=10, padx=20, fill=tk.X)
        
        # 创建类型快捷按钮
        self.quick_buttons = []
        btn_frame1 = ttk.Frame(quick_frame)
        btn_frame1.pack(fill=tk.X, pady=5)
        
        for i, item_type in enumerate(ITEM_TYPES[:5]):
            btn = ttk.Button(btn_frame1, text=item_type, 
                            command=lambda t=item_type: self.select_type(t),
                            width=12)
            btn.pack(side=tk.LEFT, padx=8)
            self.quick_buttons.append(btn)
        
        btn_frame2 = ttk.Frame(quick_frame)
        btn_frame2.pack(fill=tk.X, pady=5)
        
        for i, item_type in enumerate(ITEM_TYPES[5:]):
            btn = ttk.Button(btn_frame2, text=item_type, 
                            command=lambda t=item_type: self.select_type(t),
                            width=12)
            btn.pack(side=tk.LEFT, padx=8)
            self.quick_buttons.append(btn)
        
        # 表单容器
        form_frame = ttk.LabelFrame(self.register_frame, text="详细信息", padding=20)
        form_frame.pack(pady=10, padx=20, fill=tk.X)
        
        # 旧物类型
        type_frame = ttk.Frame(form_frame)
        type_frame.pack(fill=tk.X, pady=10)
        
        ttk.Label(type_frame, text="旧物类型：", font=("Arial", 12)).pack(side=tk.LEFT)
        self.type_var = tk.StringVar()
        self.type_combo = ttk.Combobox(type_frame, textvariable=self.type_var, values=ITEM_TYPES, 
                                        font=("Arial", 12), width=20, state="readonly")
        self.type_combo.pack(side=tk.LEFT, padx=10)
        self.type_combo.set("请选择或点击上方快捷按钮")
        
        # 数量
        qty_frame = ttk.Frame(form_frame)
        qty_frame.pack(fill=tk.X, pady=10)
        
        ttk.Label(qty_frame, text="数量：", font=("Arial", 12)).pack(side=tk.LEFT)
        self.quantity_var = tk.StringVar()
        self.quantity_entry = ttk.Entry(qty_frame, textvariable=self.quantity_var, font=("Arial", 12), width=22)
        self.quantity_entry.pack(side=tk.LEFT, padx=10)
        ttk.Label(qty_frame, text="件", font=("Arial", 12)).pack(side=tk.LEFT)
        
        # 快捷数量按钮
        qty_btn_frame = ttk.Frame(qty_frame)
        qty_btn_frame.pack(side=tk.LEFT, padx=20)
        
        for qty in [1, 2, 3, 5, 10]:
            ttk.Button(qty_btn_frame, text=str(qty), 
                      command=lambda q=qty: self.set_quantity(q),
                      width=3).pack(side=tk.LEFT, padx=3)
        
        # 回收价格
        price_frame = ttk.Frame(form_frame)
        price_frame.pack(fill=tk.X, pady=10)
        
        ttk.Label(price_frame, text="回收价格：", font=("Arial", 12)).pack(side=tk.LEFT)
        self.price_var = tk.StringVar()
        self.price_entry = ttk.Entry(price_frame, textvariable=self.price_var, font=("Arial", 12), width=22)
        self.price_entry.pack(side=tk.LEFT, padx=10)
        ttk.Label(price_frame, text="元/件", font=("Arial", 12)).pack(side=tk.LEFT)
        
        # 总价预估
        self.total_preview_var = tk.StringVar()
        self.total_preview_var.set("预估总价：0.00 元")
        total_preview_label = ttk.Label(price_frame, textvariable=self.total_preview_var, 
                                        font=("Arial", 12, "bold"), foreground="green")
        total_preview_label.pack(side=tk.LEFT, padx=30)
        
        # 实时更新总价预览
        self.quantity_var.trace('w', self.update_total_preview)
        self.price_var.trace('w', self.update_total_preview)
        
        # 回收时间
        time_frame = ttk.Frame(form_frame)
        time_frame.pack(fill=tk.X, pady=10)
        
        ttk.Label(time_frame, text="回收时间：", font=("Arial", 12)).pack(side=tk.LEFT)
        self.time_var = tk.StringVar()
        self.time_var.set(datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        time_label = ttk.Label(time_frame, textvariable=self.time_var, font=("Arial", 12), foreground="blue")
        time_label.pack(side=tk.LEFT, padx=10)
        
        refresh_btn = ttk.Button(time_frame, text="刷新时间", command=self.refresh_time, width=10)
        refresh_btn.pack(side=tk.LEFT, padx=20)
        
        # 提交按钮区域
        button_frame = ttk.Frame(self.register_frame)
        button_frame.pack(pady=20)
        
        submit_btn = ttk.Button(button_frame, text="提交登记 (Enter)", command=self.submit_register, width=18)
        submit_btn.pack(side=tk.LEFT, padx=15)
        
        clear_btn = ttk.Button(button_frame, text="清空表单", command=self.clear_form, width=18)
        clear_btn.pack(side=tk.LEFT, padx=15)
        
        # 最近登记记录预览
        recent_frame = ttk.LabelFrame(self.register_frame, text="最近5条登记记录", padding=10)
        recent_frame.pack(pady=10, padx=20, fill=tk.BOTH, expand=True)
        
        columns = ("id", "type", "quantity", "total_price", "recycle_time")
        self.recent_tree = ttk.Treeview(recent_frame, columns=columns, show="headings", height=5)
        
        self.recent_tree.heading("id", text="编号")
        self.recent_tree.heading("type", text="旧物类型")
        self.recent_tree.heading("quantity", text="数量")
        self.recent_tree.heading("total_price", text="总价(元)")
        self.recent_tree.heading("recycle_time", text="回收时间")
        
        self.recent_tree.column("id", width=50, anchor=tk.CENTER)
        self.recent_tree.column("type", width=120, anchor=tk.CENTER)
        self.recent_tree.column("quantity", width=80, anchor=tk.CENTER)
        self.recent_tree.column("total_price", width=100, anchor=tk.CENTER)
        self.recent_tree.column("recycle_time", width=180, anchor=tk.CENTER)
        
        self.recent_tree.pack(fill=tk.BOTH, expand=True)
        
        # 初始加载最近记录
        self.refresh_recent_records()
    
    def select_type(self, item_type):
        """选择类型后自动聚焦到数量输入框"""
        self.type_var.set(item_type)
        self.quantity_entry.focus_set()
    
    def set_quantity(self, qty):
        """设置数量"""
        self.quantity_var.set(str(qty))
        self.price_entry.focus_set()
    
    def update_total_preview(self, *args):
        """更新总价预览"""
        try:
            qty = int(self.quantity_var.get()) if self.quantity_var.get().isdigit() else 0
            price = float(self.price_var.get()) if self.price_var.get() else 0
            total = qty * price
            self.total_preview_var.set(f"预估总价：{total:.2f} 元")
        except:
            self.total_preview_var.set("预估总价：0.00 元")
    
    def submit_register(self):
        """提交登记"""
        item_type = self.type_var.get()
        quantity = self.quantity_var.get().strip()
        price = self.price_var.get().strip()
        recycle_time = self.time_var.get()
        
        # 验证输入
        if item_type == "请选择或点击上方快捷按钮":
            messagebox.showerror("错误", "请选择旧物类型！\n提示：可点击上方快捷按钮快速选择")
            return
        
        if not quantity:
            messagebox.showerror("错误", "请输入数量！\n提示：可点击数量快捷按钮快速输入")
            self.quantity_entry.focus_set()
            return
        
        if not quantity.isdigit() or int(quantity) <= 0:
            messagebox.showerror("错误", "请输入有效的数量（正整数）！")
            self.quantity_entry.focus_set()
            self.quantity_entry.select_range(0, tk.END)
            return
        
        if not price:
            messagebox.showerror("错误", "请输入回收价格！")
            self.price_entry.focus_set()
            return
        
        try:
            price = float(price)
            if price < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("错误", "请输入有效的回收价格（非负数）！")
            self.price_entry.focus_set()
            self.price_entry.select_range(0, tk.END)
            return
        
        # 创建记录
        record = {
            "id": self.data["next_id"],
            "type": item_type,
            "quantity": int(quantity),
            "price": float(price),
            "total_price": int(quantity) * float(price),
            "recycle_time": recycle_time
        }
        
        # 添加到数据
        add_record(self.data, record)
        self.data["next_id"] += 1
        
        # 保存数据
        if save_data(self.data):
            # 显示成功信息
            messagebox.showinfo("成功", 
                f"旧物回收信息登记成功！\n\n"
                f"编号：{record['id']}\n"
                f"类型：{item_type}\n"
                f"数量：{quantity} 件\n"
                f"单价：{price:.2f} 元/件\n"
                f"总价：{record['total_price']:.2f} 元\n"
                f"回收时间：{recycle_time}")
            
            # 清空表单
            self.clear_form()
            
            # 更新状态栏和最近记录
            self.update_status()
            self.refresh_recent_records()
            
            # 自动聚焦到类型选择，方便连续录入
            self.type_combo.focus_set()
    
    def clear_form(self):
        """清空表单"""
        self.type_combo.set("请选择或点击上方快捷按钮")
        self.quantity_var.set("")
        self.price_var.set("")
        self.refresh_time()
    
    def refresh_time(self):
        """刷新时间"""
        self.time_var.set(datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    
    def refresh_recent_records(self):
        """刷新最近记录"""
        # 清空表格
        for item in self.recent_tree.get_children():
            self.recent_tree.delete(item)
        
        # 获取最近5条记录
        recent_records = self.data["records"][-5:] if len(self.data["records"]) > 0 else []
        
        # 填充表格
        for record in recent_records:
            self.recent_tree.insert("", tk.END, values=(
                record["id"],
                record["type"],
                record["quantity"],
                f"{record['total_price']:.2f}",
                record["recycle_time"]
            ))
    
    def create_query_page(self):
        """创建查询页面"""
        # 标题
        title_label = ttk.Label(self.query_frame, text="回收记录查询", font=("Arial", 18, "bold"))
        title_label.pack(pady=10)
        
        # 查询条件区域
        query_frame = ttk.LabelFrame(self.query_frame, text="查询条件", padding=10)
        query_frame.pack(pady=10, padx=20, fill=tk.X)
        
        # 第一行：类型和时间段
        row1 = ttk.Frame(query_frame)
        row1.pack(fill=tk.X, pady=5)
        
        # 旧物类型
        ttk.Label(row1, text="旧物类型：", font=("Arial", 11)).pack(side=tk.LEFT, padx=5)
        self.query_type_var = tk.StringVar()
        query_types = ["全部"] + ITEM_TYPES
        self.query_type_combo = ttk.Combobox(row1, textvariable=self.query_type_var, values=query_types, 
                                               font=("Arial", 11), width=15, state="readonly")
        self.query_type_combo.pack(side=tk.LEFT, padx=5)
        self.query_type_combo.set("全部")
        
        # 时间段选择
        ttk.Label(row1, text="时间段：", font=("Arial", 11)).pack(side=tk.LEFT, padx=15)
        
        # 预设时间段按钮
        time_presets = [
            ("今日", 0),
            ("昨日", 1),
            ("近7天", 7),
            ("近30天", 30),
            ("全部", -1)
        ]
        
        for text, days in time_presets:
            btn = ttk.Button(row1, text=text, 
                           command=lambda d=days: self.set_time_preset(d),
                           width=6)
            btn.pack(side=tk.LEFT, padx=3)
        
        # 第二行：自定义日期范围
        row2 = ttk.Frame(query_frame)
        row2.pack(fill=tk.X, pady=5)
        
        ttk.Label(row2, text="开始日期：", font=("Arial", 11)).pack(side=tk.LEFT, padx=5)
        self.start_date_var = tk.StringVar()
        self.start_date_entry = ttk.Entry(row2, textvariable=self.start_date_var, font=("Arial", 11), width=12)
        self.start_date_entry.pack(side=tk.LEFT, padx=5)
        ttk.Label(row2, text="(格式：YYYY-MM-DD)", font=("Arial", 9), foreground="gray").pack(side=tk.LEFT, padx=2)
        
        ttk.Label(row2, text="结束日期：", font=("Arial", 11)).pack(side=tk.LEFT, padx=15)
        self.end_date_var = tk.StringVar()
        self.end_date_entry = ttk.Entry(row2, textvariable=self.end_date_var, font=("Arial", 11), width=12)
        self.end_date_entry.pack(side=tk.LEFT, padx=5)
        ttk.Label(row2, text="(格式：YYYY-MM-DD)", font=("Arial", 9), foreground="gray").pack(side=tk.LEFT, padx=2)
        
        # 查询按钮
        btn_row = ttk.Frame(query_frame)
        btn_row.pack(fill=tk.X, pady=10)
        
        query_btn = ttk.Button(btn_row, text="查询", command=self.query_records, width=12)
        query_btn.pack(side=tk.LEFT, padx=10)
        
        refresh_btn = ttk.Button(btn_row, text="刷新全部", command=self.refresh_query, width=12)
        refresh_btn.pack(side=tk.LEFT, padx=10)
        
        export_btn = ttk.Button(btn_row, text="导出当前结果", command=self.export_current_results, width=15)
        export_btn.pack(side=tk.LEFT, padx=10)
        
        export_all_btn = ttk.Button(btn_row, text="导出全部数据", command=self.export_all_data, width=15)
        export_all_btn.pack(side=tk.LEFT, padx=10)
        
        # 表格
        tree_frame = ttk.LabelFrame(self.query_frame, text="查询结果", padding=10)
        tree_frame.pack(fill=tk.BOTH, expand=True, pady=10, padx=20)
        
        # 创建表格
        columns = ("id", "type", "quantity", "price", "total_price", "recycle_time")
        self.query_tree = ttk.Treeview(tree_frame, columns=columns, show="headings", height=15)
        
        # 设置列标题
        self.query_tree.heading("id", text="编号")
        self.query_tree.heading("type", text="旧物类型")
        self.query_tree.heading("quantity", text="数量")
        self.query_tree.heading("price", text="单价(元)")
        self.query_tree.heading("total_price", text="总价(元)")
        self.query_tree.heading("recycle_time", text="回收时间")
        
        # 设置列宽
        self.query_tree.column("id", width=60, anchor=tk.CENTER)
        self.query_tree.column("type", width=120, anchor=tk.CENTER)
        self.query_tree.column("quantity", width=80, anchor=tk.CENTER)
        self.query_tree.column("price", width=100, anchor=tk.CENTER)
        self.query_tree.column("total_price", width=100, anchor=tk.CENTER)
        self.query_tree.column("recycle_time", width=180, anchor=tk.CENTER)
        
        # 添加滚动条
        scrollbar_y = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.query_tree.yview)
        scrollbar_x = ttk.Scrollbar(tree_frame, orient=tk.HORIZONTAL, command=self.query_tree.xview)
        self.query_tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)
        
        self.query_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar_y.pack(side=tk.RIGHT, fill=tk.Y)
        scrollbar_x.pack(side=tk.BOTTOM, fill=tk.X)
        
        # 统计信息
        self.query_stats_label = ttk.Label(self.query_frame, text="", font=("Arial", 12, "bold"), foreground="green")
        self.query_stats_label.pack(pady=10)
        
        # 保存当前查询结果
        self.current_query_results = []
        
        # 初始加载数据
        self.refresh_query()
    
    def set_time_preset(self, days):
        """设置预设时间段"""
        today = datetime.now().date()
        
        if days == -1:  # 全部
            self.start_date_var.set("")
            self.end_date_var.set("")
        elif days == 0:  # 今日
            self.start_date_var.set(today.strftime("%Y-%m-%d"))
            self.end_date_var.set(today.strftime("%Y-%m-%d"))
        elif days == 1:  # 昨日
            yesterday = today - timedelta(days=1)
            self.start_date_var.set(yesterday.strftime("%Y-%m-%d"))
            self.end_date_var.set(yesterday.strftime("%Y-%m-%d"))
        else:  # 近N天
            start_date = today - timedelta(days=days-1)
            self.start_date_var.set(start_date.strftime("%Y-%m-%d"))
            self.end_date_var.set(today.strftime("%Y-%m-%d"))
        
        # 自动查询
        self.query_records()
    
    def query_records(self):
        """查询记录"""
        query_type = self.query_type_var.get()
        start_date = self.start_date_var.get().strip()
        end_date = self.end_date_var.get().strip()
        
        # 清空表格
        for item in self.query_tree.get_children():
            self.query_tree.delete(item)
        
        # 过滤数据
        filtered_data = self.data["records"]
        
        # 按类型过滤
        if query_type != "全部":
            # 使用索引快速查询
            if query_type in self.data["indexes"]["by_type"]:
                filtered_data = [self.data["records"][idx] for idx in self.data["indexes"]["by_type"][query_type]]
            else:
                filtered_data = []
        
        # 按日期过滤
        if start_date or end_date:
            filtered_data = self.filter_by_date(filtered_data, start_date, end_date)
        
        # 保存当前查询结果
        self.current_query_results = filtered_data
        
        # 填充表格
        total_quantity = 0
        total_price = 0
        for record in filtered_data:
            self.query_tree.insert("", tk.END, values=(
                record["id"],
                record["type"],
                record["quantity"],
                f"{record['price']:.2f}",
                f"{record['total_price']:.2f}",
                record["recycle_time"]
            ))
            total_quantity += record["quantity"]
            total_price += record["total_price"]
        
        # 更新统计信息
        date_range = ""
        if start_date and end_date:
            if start_date == end_date:
                date_range = f"（{start_date}）"
            else:
                date_range = f"（{start_date} 至 {end_date}）"
        elif start_date:
            date_range = f"（从 {start_date} 开始）"
        elif end_date:
            date_range = f"（截止到 {end_date}）"
        
        if query_type == "全部":
            self.query_stats_label.config(
                text=f"查询结果{date_range}：{len(filtered_data)} 条记录，总数量：{total_quantity} 件，总金额：{total_price:.2f} 元"
            )
        else:
            self.query_stats_label.config(
                text=f"【{query_type}】{date_range}：{len(filtered_data)} 条记录，总数量：{total_quantity} 件，总金额：{total_price:.2f} 元"
            )
    
    def filter_by_date(self, records, start_date, end_date):
        """按日期过滤记录"""
        filtered = []
        
        for record in records:
            try:
                record_date = record["recycle_time"].split()[0]
                
                # 检查开始日期
                if start_date:
                    if record_date < start_date:
                        continue
                
                # 检查结束日期
                if end_date:
                    if record_date > end_date:
                        continue
                
                filtered.append(record)
            except:
                continue
        
        return filtered
    
    def refresh_query(self):
        """刷新查询"""
        self.query_type_combo.set("全部")
        self.start_date_var.set("")
        self.end_date_var.set("")
        self.query_records()
    
    def export_current_results(self):
        """导出当前查询结果"""
        if not self.current_query_results:
            messagebox.showwarning("提示", "当前没有可导出的数据！")
            return
        
        self.export_records(self.current_query_results, "查询结果")
    
    def export_all_data(self):
        """导出全部数据"""
        if not self.data["records"]:
            messagebox.showwarning("提示", "没有可导出的数据！")
            return
        
        self.export_records(self.data["records"], "全部数据")
    
    def export_records(self, records, data_type):
        """导出记录到Excel"""
        try:
            # 选择保存路径
            default_name = f"旧物回收记录_{data_type}_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
            
            # 尝试使用openpyxl
            try:
                import openpyxl
                filetypes = [("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
                defaultextension = ".xlsx"
            except ImportError:
                filetypes = [("CSV文件", "*.csv"), ("所有文件", "*.*")]
                defaultextension = ".csv"
            
            filepath = filedialog.asksaveasfilename(
                title="保存文件",
                initialfile=default_name,
                filetypes=filetypes,
                defaultextension=defaultextension
            )
            
            if not filepath:
                return
            
            # 导出
            if export_to_excel(records, filepath):
                messagebox.showinfo("成功", f"数据已成功导出到：\n{filepath}\n\n共导出 {len(records)} 条记录")
            else:
                messagebox.showerror("错误", "导出失败！")
                
        except Exception as e:
            messagebox.showerror("错误", f"导出过程中发生错误：{str(e)}")
    
    def create_stats_page(self):
        """创建统计页面"""
        # 标题
        title_label = ttk.Label(self.stats_frame, text="回收统计", font=("Arial", 18, "bold"))
        title_label.pack(pady=10)
        
        # 统计条件区域
        stats_frame = ttk.LabelFrame(self.stats_frame, text="统计条件", padding=10)
        stats_frame.pack(pady=10, padx=20, fill=tk.X)
        
        # 第一行：类型和时间段
        row1 = ttk.Frame(stats_frame)
        row1.pack(fill=tk.X, pady=5)
        
        # 旧物类型
        ttk.Label(row1, text="旧物类型：", font=("Arial", 11)).pack(side=tk.LEFT, padx=5)
        self.stats_type_var = tk.StringVar()
        stats_types = ["全部类型"] + ITEM_TYPES
        self.stats_type_combo = ttk.Combobox(row1, textvariable=self.stats_type_var, values=stats_types, 
                                                font=("Arial", 11), width=15, state="readonly")
        self.stats_type_combo.pack(side=tk.LEFT, padx=5)
        self.stats_type_combo.set("全部类型")
        
        # 时间段选择
        ttk.Label(row1, text="时间段：", font=("Arial", 11)).pack(side=tk.LEFT, padx=15)
        
        # 预设时间段按钮
        time_presets = [
            ("今日", 0),
            ("昨日", 1),
            ("近7天", 7),
            ("近30天", 30),
            ("本月", "month"),
            ("上月", "last_month"),
            ("全部", -1)
        ]
        
        for text, value in time_presets:
            btn = ttk.Button(row1, text=text, 
                           command=lambda v=value: self.set_stats_time_preset(v),
                           width=5)
            btn.pack(side=tk.LEFT, padx=2)
        
        # 第二行：自定义日期范围
        row2 = ttk.Frame(stats_frame)
        row2.pack(fill=tk.X, pady=5)
        
        ttk.Label(row2, text="开始日期：", font=("Arial", 11)).pack(side=tk.LEFT, padx=5)
        self.stats_start_date_var = tk.StringVar()
        self.stats_start_date_entry = ttk.Entry(row2, textvariable=self.stats_start_date_var, font=("Arial", 11), width=12)
        self.stats_start_date_entry.pack(side=tk.LEFT, padx=5)
        
        ttk.Label(row2, text="结束日期：", font=("Arial", 11)).pack(side=tk.LEFT, padx=15)
        self.stats_end_date_var = tk.StringVar()
        self.stats_end_date_entry = ttk.Entry(row2, textvariable=self.stats_end_date_var, font=("Arial", 11), width=12)
        self.stats_end_date_entry.pack(side=tk.LEFT, padx=5)
        
        # 统计按钮
        btn_row = ttk.Frame(stats_frame)
        btn_row.pack(fill=tk.X, pady=10)
        
        stats_btn = ttk.Button(btn_row, text="开始统计", command=self.calculate_stats, width=15)
        stats_btn.pack(side=tk.LEFT, padx=10)
        
        refresh_btn = ttk.Button(btn_row, text="统计全部", command=self.refresh_stats, width=15)
        refresh_btn.pack(side=tk.LEFT, padx=10)
        
        export_stats_btn = ttk.Button(btn_row, text="导出统计结果", command=self.export_stats, width=15)
        export_stats_btn.pack(side=tk.LEFT, padx=10)
        
        # 统计结果表格
        tree_frame = ttk.LabelFrame(self.stats_frame, text="统计结果（按类型）", padding=10)
        tree_frame.pack(fill=tk.BOTH, expand=True, pady=10, padx=20)
        
        # 创建表格
        columns = ("type", "record_count", "quantity", "total_price", "percentage")
        self.stats_tree = ttk.Treeview(tree_frame, columns=columns, show="headings", height=15)
        
        # 设置列标题
        self.stats_tree.heading("type", text="旧物类型")
        self.stats_tree.heading("record_count", text="记录条数")
        self.stats_tree.heading("quantity", text="回收数量")
        self.stats_tree.heading("total_price", text="回收金额(元)")
        self.stats_tree.heading("percentage", text="数量占比")
        
        # 设置列宽
        self.stats_tree.column("type", width=150, anchor=tk.CENTER)
        self.stats_tree.column("record_count", width=100, anchor=tk.CENTER)
        self.stats_tree.column("quantity", width=120, anchor=tk.CENTER)
        self.stats_tree.column("total_price", width=150, anchor=tk.CENTER)
        self.stats_tree.column("percentage", width=100, anchor=tk.CENTER)
        
        # 添加滚动条
        scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.stats_tree.yview)
        self.stats_tree.configure(yscrollcommand=scrollbar.set)
        
        self.stats_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 总计信息
        self.total_stats_label = ttk.Label(self.stats_frame, text="", font=("Arial", 14, "bold"), foreground="blue")
        self.total_stats_label.pack(pady=15)
        
        # 保存统计结果
        self.stats_results = []
        self.stats_summary = {}
        
        # 初始统计
        self.refresh_stats()
    
    def set_stats_time_preset(self, value):
        """设置统计预设时间段"""
        today = datetime.now().date()
        
        if value == -1:  # 全部
            self.stats_start_date_var.set("")
            self.stats_end_date_var.set("")
        elif value == 0:  # 今日
            self.stats_start_date_var.set(today.strftime("%Y-%m-%d"))
            self.stats_end_date_var.set(today.strftime("%Y-%m-%d"))
        elif value == 1:  # 昨日
            yesterday = today - timedelta(days=1)
            self.stats_start_date_var.set(yesterday.strftime("%Y-%m-%d"))
            self.stats_end_date_var.set(yesterday.strftime("%Y-%m-%d"))
        elif value == "month":  # 本月
            first_day = today.replace(day=1)
            self.stats_start_date_var.set(first_day.strftime("%Y-%m-%d"))
            self.stats_end_date_var.set(today.strftime("%Y-%m-%d"))
        elif value == "last_month":  # 上月
            if today.month == 1:
                last_month = today.replace(year=today.year-1, month=12, day=1)
            else:
                last_month = today.replace(month=today.month-1, day=1)
            # 获取上月最后一天
            if last_month.month == 12:
                last_day = last_month.replace(day=31)
            else:
                last_day = last_month.replace(month=last_month.month+1, day=1) - timedelta(days=1)
            self.stats_start_date_var.set(last_month.strftime("%Y-%m-%d"))
            self.stats_end_date_var.set(last_day.strftime("%Y-%m-%d"))
        else:  # 近N天
            start_date = today - timedelta(days=value-1)
            self.stats_start_date_var.set(start_date.strftime("%Y-%m-%d"))
            self.stats_end_date_var.set(today.strftime("%Y-%m-%d"))
        
        # 自动统计
        self.calculate_stats()
    
    def calculate_stats(self):
        """计算统计"""
        # 清空表格
        for item in self.stats_tree.get_children():
            self.stats_tree.delete(item)
        
        # 获取统计条件
        stats_type = self.stats_type_var.get()
        start_date = self.stats_start_date_var.get().strip()
        end_date = self.stats_end_date_var.get().strip()
        
        # 过滤数据
        filtered_data = self.data["records"]
        
        # 按类型过滤
        if stats_type != "全部类型":
            if stats_type in self.data["indexes"]["by_type"]:
                filtered_data = [self.data["records"][idx] for idx in self.data["indexes"]["by_type"][stats_type]]
            else:
                filtered_data = []
        
        # 按日期过滤
        if start_date or end_date:
            filtered_data = self.filter_by_date(filtered_data, start_date, end_date)
        
        if not filtered_data:
            self.total_stats_label.config(text="暂无数据")
            self.stats_results = []
            self.stats_summary = {}
            return
        
        # 按类型统计
        type_stats = {}
        total_quantity = 0
        total_price = 0
        total_records = len(filtered_data)
        
        for record in filtered_data:
            item_type = record["type"]
            quantity = record["quantity"]
            price = record["total_price"]
            
            if item_type not in type_stats:
                type_stats[item_type] = {
                    "record_count": 0,
                    "quantity": 0,
                    "total_price": 0
                }
            
            type_stats[item_type]["record_count"] += 1
            type_stats[item_type]["quantity"] += quantity
            type_stats[item_type]["total_price"] += price
            
            total_quantity += quantity
            total_price += price
        
        # 保存统计结果
        self.stats_results = []
        for item_type, stats in type_stats.items():
            percentage = (stats["quantity"] / total_quantity * 100) if total_quantity > 0 else 0
            result = {
                "type": item_type,
                "record_count": stats["record_count"],
                "quantity": stats["quantity"],
                "total_price": stats["total_price"],
                "percentage": percentage
            }
            self.stats_results.append(result)
            
            self.stats_tree.insert("", tk.END, values=(
                item_type,
                stats["record_count"],
                stats["quantity"],
                f"{stats['total_price']:.2f}",
                f"{percentage:.2f}%"
            ))
        
        # 保存摘要
        self.stats_summary = {
            "total_records": total_records,
            "total_quantity": total_quantity,
            "total_price": total_price,
            "date_range": self.get_date_range_text(start_date, end_date),
            "type_filter": stats_type
        }
        
        # 更新总计信息
        date_text = self.get_date_range_text(start_date, end_date)
        type_text = f"【{stats_type}】" if stats_type != "全部类型" else ""
        
        self.total_stats_label.config(
            text=f"{type_text}{date_text}统计结果：共 {total_records} 条记录，{total_quantity} 件旧物，总金额：{total_price:.2f} 元"
        )
    
    def get_date_range_text(self, start_date, end_date):
        """获取日期范围文本"""
        if start_date and end_date:
            if start_date == end_date:
                return f"（{start_date}）"
            else:
                return f"（{start_date} 至 {end_date}）"
        elif start_date:
            return f"（从 {start_date} 开始）"
        elif end_date:
            return f"（截止到 {end_date}）"
        else:
            return "（全部时间）"
    
    def refresh_stats(self):
        """刷新统计"""
        self.stats_type_combo.set("全部类型")
        self.stats_start_date_var.set("")
        self.stats_end_date_var.set("")
        self.calculate_stats()
    
    def export_stats(self):
        """导出统计结果"""
        if not self.stats_results:
            messagebox.showwarning("提示", "当前没有可导出的统计结果！")
            return
        
        try:
            # 选择保存路径
            default_name = f"回收统计结果_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
            
            # 尝试使用openpyxl
            try:
                import openpyxl
                filetypes = [("Excel文件", "*.xlsx"), ("所有文件", "*.*")]
                defaultextension = ".xlsx"
            except ImportError:
                filetypes = [("CSV文件", "*.csv"), ("所有文件", "*.*")]
                defaultextension = ".csv"
            
            filepath = filedialog.asksaveasfilename(
                title="保存文件",
                initialfile=default_name,
                filetypes=filetypes,
                defaultextension=defaultextension
            )
            
            if not filepath:
                return
            
            # 导出
            if self.export_stats_to_file(filepath):
                messagebox.showinfo("成功", f"统计结果已成功导出到：\n{filepath}")
            else:
                messagebox.showerror("错误", "导出失败！")
                
        except Exception as e:
            messagebox.showerror("错误", f"导出过程中发生错误：{str(e)}")
    
    def export_stats_to_file(self, filepath):
        """导出统计结果到文件"""
        try:
            # 尝试使用openpyxl
            from openpyxl import Workbook
            from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
            
            wb = Workbook()
            ws = wb.active
            ws.title = "统计结果"
            
            # 标题样式
            header_font = Font(bold=True, size=12, color="FFFFFF")
            header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            center_alignment = Alignment(horizontal="center", vertical="center")
            thin_border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
            
            # 写入摘要信息
            ws.cell(row=1, column=1, value="旧物回收统计结果")
            ws.cell(row=1, column=1).font = Font(bold=True, size=16)
            ws.merge_cells('A1:E1')
            
            row_idx = 3
            if self.stats_summary:
                ws.cell(row=row_idx, column=1, value=f"类型筛选：{self.stats_summary.get('type_filter', '全部类型')}")
                row_idx += 1
                ws.cell(row=row_idx, column=1, value=f"时间范围：{self.stats_summary.get('date_range', '全部时间')}")
                row_idx += 1
                ws.cell(row=row_idx, column=1, value=f"总记录数：{self.stats_summary.get('total_records', 0)}")
                row_idx += 1
                ws.cell(row=row_idx, column=1, value=f"总数量：{self.stats_summary.get('total_quantity', 0)} 件")
                row_idx += 1
                ws.cell(row=row_idx, column=1, value=f"总金额：{self.stats_summary.get('total_price', 0):.2f} 元")
                row_idx += 2
            
            # 写入标题行
            headers = ["旧物类型", "记录条数", "回收数量", "回收金额(元)", "数量占比"]
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=row_idx, column=col, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = center_alignment
                cell.border = thin_border
            row_idx += 1
            
            # 写入数据
            for result in self.stats_results:
                ws.cell(row=row_idx, column=1, value=result["type"]).border = thin_border
                ws.cell(row=row_idx, column=2, value=result["record_count"]).border = thin_border
                ws.cell(row=row_idx, column=3, value=result["quantity"]).border = thin_border
                ws.cell(row=row_idx, column=4, value=result["total_price"]).border = thin_border
                ws.cell(row=row_idx, column=5, value=f"{result['percentage']:.2f}%").border = thin_border
                row_idx += 1
            
            # 调整列宽
            ws.column_dimensions['A'].width = 15
            ws.column_dimensions['B'].width = 12
            ws.column_dimensions['C'].width = 12
            ws.column_dimensions['D'].width = 18
            ws.column_dimensions['E'].width = 12
            
            wb.save(filepath)
            return True
            
        except ImportError:
            # 如果没有openpyxl，使用csv格式
            try:
                import csv
                with open(filepath, 'w', newline='', encoding='utf-8-sig') as f:
                    writer = csv.writer(f)
                    
                    # 写入摘要
                    if self.stats_summary:
                        writer.writerow(["旧物回收统计结果"])
                        writer.writerow([])
                        writer.writerow(["类型筛选", self.stats_summary.get('type_filter', '全部类型')])
                        writer.writerow(["时间范围", self.stats_summary.get('date_range', '全部时间')])
                        writer.writerow(["总记录数", self.stats_summary.get('total_records', 0)])
                        writer.writerow(["总数量", f"{self.stats_summary.get('total_quantity', 0)} 件"])
                        writer.writerow(["总金额", f"{self.stats_summary.get('total_price', 0):.2f} 元"])
                        writer.writerow([])
                    
                    # 写入标题
                    writer.writerow(["旧物类型", "记录条数", "回收数量", "回收金额(元)", "数量占比"])
                    
                    # 写入数据
                    for result in self.stats_results:
                        writer.writerow([
                            result["type"],
                            result["record_count"],
                            result["quantity"],
                            result["total_price"],
                            f"{result['percentage']:.2f}%"
                        ])
                return True
            except Exception as e:
                print(f"导出CSV错误: {e}")
                return False
        except Exception as e:
            print(f"导出Excel错误: {e}")
            return False

def main():
    root = tk.Tk()
    app = RecycleSystem(root)
    root.mainloop()

if __name__ == "__main__":
    main()
