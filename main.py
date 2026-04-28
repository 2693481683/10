import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
import json
import os

# 数据文件路径
DATA_FILE = "recycle_data.json"

# 旧物类型列表
ITEM_TYPES = ["电子产品", "家具", "衣物", "书籍", "塑料制品", "金属制品", "纸制品", "玻璃制品", "其他"]

def load_data():
    """加载数据"""
    if not os.path.exists(DATA_FILE):
        return []
    try:
        with open(DATA_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    except:
        return []

def save_data(data):
    """保存数据"""
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

class RecycleSystem:
    def __init__(self, root):
        self.root = root
        self.root.title("旧物回收信息登记与统计系统")
        self.root.geometry("800x600")
        self.root.resizable(True, True)
        
        # 加载数据
        self.data = load_data()
        
        # 创建界面
        self.create_widgets()
    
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
    
    def create_register_page(self):
        # 标题
        title_label = ttk.Label(self.register_frame, text="旧物回收信息登记", font=("Arial", 16, "bold"))
        title_label.pack(pady=20)
        
        # 表单容器
        form_frame = ttk.Frame(self.register_frame)
        form_frame.pack(pady=10)
        
        # 旧物类型
        ttk.Label(form_frame, text="旧物类型：", font=("Arial", 12)).grid(row=0, column=0, sticky=tk.W, pady=10)
        self.type_var = tk.StringVar()
        self.type_combo = ttk.Combobox(form_frame, textvariable=self.type_var, values=ITEM_TYPES, font=("Arial", 12), width=28, state="readonly")
        self.type_combo.grid(row=0, column=1, pady=10, padx=10)
        self.type_combo.set("请选择旧物类型")
        
        # 数量
        ttk.Label(form_frame, text="数量：", font=("Arial", 12)).grid(row=1, column=0, sticky=tk.W, pady=10)
        self.quantity_var = tk.StringVar()
        ttk.Entry(form_frame, textvariable=self.quantity_var, font=("Arial", 12), width=30).grid(row=1, column=1, pady=10, padx=10)
        
        # 回收价格
        ttk.Label(form_frame, text="回收价格（元）：", font=("Arial", 12)).grid(row=2, column=0, sticky=tk.W, pady=10)
        self.price_var = tk.StringVar()
        ttk.Entry(form_frame, textvariable=self.price_var, font=("Arial", 12), width=30).grid(row=2, column=1, pady=10, padx=10)
        
        # 回收时间
        ttk.Label(form_frame, text="回收时间：", font=("Arial", 12)).grid(row=3, column=0, sticky=tk.W, pady=10)
        self.time_var = tk.StringVar()
        self.time_var.set(datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        time_label = ttk.Label(form_frame, textvariable=self.time_var, font=("Arial", 12), foreground="blue")
        time_label.grid(row=3, column=1, pady=10, padx=10, sticky=tk.W)
        
        # 提交按钮
        button_frame = ttk.Frame(self.register_frame)
        button_frame.pack(pady=20)
        
        submit_btn = ttk.Button(button_frame, text="提交登记", command=self.submit_register, width=15)
        submit_btn.pack(side=tk.LEFT, padx=20)
        
        clear_btn = ttk.Button(button_frame, text="清空表单", command=self.clear_form, width=15)
        clear_btn.pack(side=tk.LEFT, padx=20)
        
        # 刷新时间按钮
        refresh_btn = ttk.Button(button_frame, text="刷新时间", command=self.refresh_time, width=15)
        refresh_btn.pack(side=tk.LEFT, padx=20)
    
    def submit_register(self):
        """提交登记"""
        item_type = self.type_var.get()
        quantity = self.quantity_var.get().strip()
        price = self.price_var.get().strip()
        recycle_time = self.time_var.get()
        
        # 验证输入
        if item_type == "请选择旧物类型":
            messagebox.showerror("错误", "请选择旧物类型！")
            return
        
        if not quantity or not quantity.isdigit() or int(quantity) <= 0:
            messagebox.showerror("错误", "请输入有效的数量（正整数）！")
            return
        
        if not price:
            messagebox.showerror("错误", "请输入回收价格！")
            return
        
        try:
            price = float(price)
            if price < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("错误", "请输入有效的回收价格（非负数）！")
            return
        
        # 创建记录
        record = {
            "id": len(self.data) + 1,
            "type": item_type,
            "quantity": int(quantity),
            "price": float(price),
            "total_price": int(quantity) * float(price),
            "recycle_time": recycle_time
        }
        
        # 添加到数据列表
        self.data.append(record)
        
        # 保存数据
        save_data(self.data)
        
        # 显示成功信息
        messagebox.showinfo("成功", f"旧物回收信息登记成功！\n\n类型：{item_type}\n数量：{quantity}\n单价：{price}元\n总价：{record['total_price']}元\n回收时间：{recycle_time}")
        
        # 清空表单
        self.clear_form()
    
    def clear_form(self):
        """清空表单"""
        self.type_combo.set("请选择旧物类型")
        self.quantity_var.set("")
        self.price_var.set("")
        self.refresh_time()
    
    def refresh_time(self):
        """刷新时间"""
        self.time_var.set(datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    
    def create_query_page(self):
        """创建查询页面"""
        # 标题
        title_label = ttk.Label(self.query_frame, text="回收记录查询", font=("Arial", 16, "bold"))
        title_label.pack(pady=10)
        
        # 查询条件
        query_frame = ttk.Frame(self.query_frame)
        query_frame.pack(pady=10, fill=tk.X)
        
        ttk.Label(query_frame, text="旧物类型：", font=("Arial", 12)).pack(side=tk.LEFT, padx=10)
        self.query_type_var = tk.StringVar()
        query_types = ["全部"] + ITEM_TYPES
        self.query_type_combo = ttk.Combobox(query_frame, textvariable=self.query_type_var, values=query_types, font=("Arial", 12), width=20, state="readonly")
        self.query_type_combo.pack(side=tk.LEFT, padx=10)
        self.query_type_combo.set("全部")
        
        query_btn = ttk.Button(query_frame, text="查询", command=self.query_records, width=10)
        query_btn.pack(side=tk.LEFT, padx=20)
        
        refresh_btn = ttk.Button(query_frame, text="刷新全部", command=self.refresh_query, width=10)
        refresh_btn.pack(side=tk.LEFT, padx=10)
        
        # 表格
        tree_frame = ttk.Frame(self.query_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True, pady=10, padx=10)
        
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
        self.query_tree.column("id", width=50, anchor=tk.CENTER)
        self.query_tree.column("type", width=120, anchor=tk.CENTER)
        self.query_tree.column("quantity", width=80, anchor=tk.CENTER)
        self.query_tree.column("price", width=100, anchor=tk.CENTER)
        self.query_tree.column("total_price", width=100, anchor=tk.CENTER)
        self.query_tree.column("recycle_time", width=180, anchor=tk.CENTER)
        
        # 添加滚动条
        scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.query_tree.yview)
        self.query_tree.configure(yscrollcommand=scrollbar.set)
        
        self.query_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 统计信息
        self.query_stats_label = ttk.Label(self.query_frame, text="", font=("Arial", 12), foreground="green")
        self.query_stats_label.pack(pady=10)
        
        # 初始加载数据
        self.refresh_query()
    
    def query_records(self):
        """查询记录"""
        query_type = self.query_type_var.get()
        
        # 清空表格
        for item in self.query_tree.get_children():
            self.query_tree.delete(item)
        
        # 过滤数据
        if query_type == "全部":
            filtered_data = self.data
        else:
            filtered_data = [record for record in self.data if record["type"] == query_type]
        
        # 填充表格
        total_quantity = 0
        total_price = 0
        for record in filtered_data:
            self.query_tree.insert("", tk.END, values=(
                record["id"],
                record["type"],
                record["quantity"],
                record["price"],
                record["total_price"],
                record["recycle_time"]
            ))
            total_quantity += record["quantity"]
            total_price += record["total_price"]
        
        # 更新统计信息
        if query_type == "全部":
            self.query_stats_label.config(text=f"共计 {len(filtered_data)} 条记录，总数量：{total_quantity} 件，总金额：{total_price:.2f} 元")
        else:
            self.query_stats_label.config(text=f"【{query_type}】共计 {len(filtered_data)} 条记录，总数量：{total_quantity} 件，总金额：{total_price:.2f} 元")
    
    def refresh_query(self):
        """刷新查询"""
        self.query_type_combo.set("全部")
        self.query_records()
    
    def create_stats_page(self):
        """创建统计页面"""
        # 标题
        title_label = ttk.Label(self.stats_frame, text="回收统计", font=("Arial", 16, "bold"))
        title_label.pack(pady=10)
        
        # 统计按钮
        stats_btn = ttk.Button(self.stats_frame, text="统计回收数量", command=self.calculate_stats, width=20)
        stats_btn.pack(pady=10)
        
        # 统计结果表格
        tree_frame = ttk.Frame(self.stats_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True, pady=10, padx=10)
        
        # 创建表格
        columns = ("type", "quantity", "total_price", "percentage")
        self.stats_tree = ttk.Treeview(tree_frame, columns=columns, show="headings", height=15)
        
        # 设置列标题
        self.stats_tree.heading("type", text="旧物类型")
        self.stats_tree.heading("quantity", text="回收数量")
        self.stats_tree.heading("total_price", text="回收金额(元)")
        self.stats_tree.heading("percentage", text="数量占比")
        
        # 设置列宽
        self.stats_tree.column("type", width=150, anchor=tk.CENTER)
        self.stats_tree.column("quantity", width=150, anchor=tk.CENTER)
        self.stats_tree.column("total_price", width=180, anchor=tk.CENTER)
        self.stats_tree.column("percentage", width=150, anchor=tk.CENTER)
        
        # 添加滚动条
        scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.stats_tree.yview)
        self.stats_tree.configure(yscrollcommand=scrollbar.set)
        
        self.stats_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # 总计信息
        self.total_stats_label = ttk.Label(self.stats_frame, text="", font=("Arial", 12, "bold"), foreground="blue")
        self.total_stats_label.pack(pady=10)
        
        # 初始统计
        self.calculate_stats()
    
    def calculate_stats(self):
        """计算统计"""
        # 清空表格
        for item in self.stats_tree.get_children():
            self.stats_tree.delete(item)
        
        if not self.data:
            self.total_stats_label.config(text="暂无数据")
            messagebox.showinfo("提示", "暂无回收记录！")
            return
        
        # 按类型统计
        type_stats = {}
        total_quantity = 0
        total_price = 0
        
        for record in self.data:
            item_type = record["type"]
            quantity = record["quantity"]
            price = record["total_price"]
            
            if item_type not in type_stats:
                type_stats[item_type] = {
                    "quantity": 0,
                    "total_price": 0
                }
            
            type_stats[item_type]["quantity"] += quantity
            type_stats[item_type]["total_price"] += price
            
            total_quantity += quantity
            total_price += price
        
        # 填充表格
        for item_type, stats in type_stats.items():
            percentage = (stats["quantity"] / total_quantity * 100) if total_quantity > 0 else 0
            self.stats_tree.insert("", tk.END, values=(
                item_type,
                stats["quantity"],
                f"{stats['total_price']:.2f}",
                f"{percentage:.2f}%"
            ))
        
        # 更新总计信息
        self.total_stats_label.config(text=f"总计：{total_quantity} 件旧物，总回收金额：{total_price:.2f} 元")
        
        messagebox.showinfo("统计完成", f"统计完成！\n\n总计回收 {total_quantity} 件旧物\n总回收金额：{total_price:.2f} 元")

def main():
    root = tk.Tk()
    app = RecycleSystem(root)
    root.mainloop()

if __name__ == "__main__":
    main()
