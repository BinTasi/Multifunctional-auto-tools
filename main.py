import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import pyautogui
import keyboard
import openpyxl
import pandas as pd
import threading
import json
import time
import logging
import os
import datetime

# 设置日志
logging.basicConfig(level=logging.INFO,
                    format='%(asctime)s - %(levelname)s - %(message)s',
                    filename='auto_tool.log')

class AutoToolApp:
    def __init__(self, root):
        self.root = root
        self.root.title("多功能自动化工具 V1.0")
        self.root.geometry("1000x600")
        self.root.resizable(True, True)
        
        # 数据存储
        self.coordinates = []  # 存储坐标和操作信息
        self.excel_data = None  # 存储Excel数据
        self.current_row = 0  # 当前处理的数据行
        self.is_running = False  # 任务运行状态
        self.is_selecting = False  # 坐标选择状态
        self.stop_event = threading.Event()  # 停止事件
        self.hotkey_thread = None  # 快捷键监听线程
        
        # 配置文件路径
        self.config_file = "config.json"
        
        # 创建界面
        self.create_widgets()
        
        # 加载配置
        self.load_config()
    
    def create_widgets(self):
        # 创建主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 左侧功能区
        left_frame = ttk.LabelFrame(main_frame, text="功能操作", padding="10")
        left_frame.pack(side=tk.LEFT, fill=tk.Y, padx=5, pady=5)
        
        # Excel导入按钮
        ttk.Button(left_frame, text="导入数据", command=self.import_excel).pack(fill=tk.X, pady=5)
        
        # 坐标选择按钮
        ttk.Button(left_frame, text="选择坐标", command=self.start_coordinate_selection).pack(fill=tk.X, pady=5)
        
        # 删除选中坐标
        ttk.Button(left_frame, text="删除选中坐标", command=self.delete_selected_coordinate).pack(fill=tk.X, pady=5)
        
        # 清空坐标
        ttk.Button(left_frame, text="清空全部任务", command=self.clear_all_coordinates).pack(fill=tk.X, pady=5)
        
        # 任务设置区
        task_frame = ttk.LabelFrame(left_frame, text="任务设置", padding="10")
        task_frame.pack(fill=tk.X, pady=10)
        
        # 循环次数设置
        ttk.Label(task_frame, text="循环次数:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.loop_count_var = tk.StringVar(value="1")
        ttk.Entry(task_frame, textvariable=self.loop_count_var, width=10).grid(row=0, column=1, pady=5)
        
        # 定时设置区
        time_frame = ttk.LabelFrame(left_frame, text="定时执行设置", padding="10")
        time_frame.pack(fill=tk.X, pady=10)
        
        # 小时
        ttk.Label(time_frame, text="时:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.hour_var = tk.StringVar(value="00")
        ttk.Combobox(time_frame, textvariable=self.hour_var, values=[f"{i:02d}" for i in range(24)], width=5).grid(row=0, column=1, pady=5)
        
        # 分钟
        ttk.Label(time_frame, text="分:").grid(row=0, column=2, sticky=tk.W, pady=5)
        self.minute_var = tk.StringVar(value="00")
        ttk.Combobox(time_frame, textvariable=self.minute_var, values=[f"{i:02d}" for i in range(60)], width=5).grid(row=0, column=3, pady=5)
        
        # 秒
        ttk.Label(time_frame, text="秒:").grid(row=0, column=4, sticky=tk.W, pady=5)
        self.second_var = tk.StringVar(value="00")
        ttk.Combobox(time_frame, textvariable=self.second_var, values=[f"{i:02d}" for i in range(60)], width=5).grid(row=0, column=5, pady=5)
        
        # 执行按钮区
        exec_frame = ttk.Frame(left_frame)
        exec_frame.pack(fill=tk.X, pady=10)
        
        # 立即执行按钮
        ttk.Button(exec_frame, text="立即执行", command=self.start_task).pack(side=tk.LEFT, padx=5, expand=True, fill=tk.X)
        
        # 定时执行按钮
        ttk.Button(exec_frame, text="定时执行", command=self.start_scheduled_task).pack(side=tk.LEFT, padx=5, expand=True, fill=tk.X)
        
        # 停止执行按钮
        ttk.Button(exec_frame, text="停止执行", command=self.stop_task).pack(side=tk.LEFT, padx=5, expand=True, fill=tk.X)
        
        # 右侧坐标列表区
        right_frame = ttk.LabelFrame(main_frame, text="坐标任务列表", padding="10")
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # 创建表格
        columns = ("index", "x", "y", "action", "content", "delay")
        self.tree = ttk.Treeview(right_frame, columns=columns, show="headings", selectmode="extended")
        
        # 设置列标题
        self.tree.heading("index", text="序号")
        self.tree.heading("x", text="X坐标")
        self.tree.heading("y", text="Y坐标")
        self.tree.heading("action", text="操作类型")
        self.tree.heading("content", text="输入内容")
        self.tree.heading("delay", text="延迟(秒)")
        
        # 设置列宽
        self.tree.column("index", width=50, anchor=tk.CENTER)
        self.tree.column("x", width=80, anchor=tk.CENTER)
        self.tree.column("y", width=80, anchor=tk.CENTER)
        self.tree.column("action", width=120, anchor=tk.CENTER)
        self.tree.column("content", width=200, anchor=tk.W)
        self.tree.column("delay", width=80, anchor=tk.CENTER)
        
        # 添加滚动条
        scrollbar = ttk.Scrollbar(right_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(fill=tk.BOTH, expand=True)
        
        # 绑定双击事件
        self.tree.bind("<Double-1>", self.edit_coordinate)
        
        # 状态栏
        self.status_var = tk.StringVar(value="就绪")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)
    
    def import_excel(self):
        """导入Excel数据"""
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel files", "*.xlsx;*.xls")]
        )
        
        if not file_path:
            return
        
        try:
            # 读取Excel文件
            self.excel_data = pd.read_excel(file_path)
            self.status_var.set(f"已导入Excel数据，共 {len(self.excel_data)} 行")
            messagebox.showinfo("成功", f"Excel数据导入成功！共 {len(self.excel_data)} 行数据")
            logging.info(f"导入Excel文件: {file_path}, 数据行数: {len(self.excel_data)}")
        except Exception as e:
            self.status_var.set(f"Excel导入失败: {str(e)}")
            messagebox.showerror("错误", f"Excel导入失败: {str(e)}")
            logging.error(f"Excel导入失败: {str(e)}")
    
    def start_coordinate_selection(self):
        """开始坐标选择"""
        if self.is_selecting:
            return
        
        self.is_selecting = True
        self.status_var.set("正在选择坐标... 按空格键记录，按Esc键结束")
        
        # 创建一个新窗口显示提示信息
        info_window = tk.Toplevel(self.root)
        info_window.title("坐标选择")
        info_window.geometry("300x100")
        info_window.attributes('-topmost', True)
        
        ttk.Label(info_window, text="将鼠标移动到目标位置，按空格键记录坐标\n按Esc键结束选择").pack(padx=20, pady=20)
        
        # 监听键盘事件
        def on_space(event):
            # 获取当前鼠标位置
            x, y = pyautogui.position()
            
            # 添加默认坐标信息
            coordinate_info = {
                "x": x,
                "y": y,
                "action": "click",
                "content": "",
                "delay": 1
            }
            
            self.coordinates.append(coordinate_info)
            self.update_coordinate_list()
            self.save_config()
            
            self.status_var.set(f"已记录坐标: ({x}, {y})")
            logging.info(f"记录坐标: ({x}, {y})")
        
        def on_esc(event):
            nonlocal info_window
            keyboard.unhook_all()
            self.is_selecting = False
            self.status_var.set("坐标选择已结束")
            info_window.destroy()
            logging.info("坐标选择结束")
        
        # 绑定空格键和Esc键
        keyboard.on_press_key("space", on_space)
        keyboard.on_press_key("esc", on_esc)
    
    def update_coordinate_list(self):
        """更新坐标列表显示"""
        # 清空现有数据
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # 添加新数据
        for i, coord in enumerate(self.coordinates):
            self.tree.insert("", tk.END, values=(
                i + 1,
                coord["x"],
                coord["y"],
                coord["action"],
                coord["content"],
                coord["delay"]
            ))
    
    def edit_coordinate(self, event):
        """编辑坐标信息"""
        # 获取选中项
        selected_items = self.tree.selection()
        if not selected_items:
            return
        
        item = selected_items[0]
        index = int(self.tree.item(item, "values")[0]) - 1
        
        if 0 <= index < len(self.coordinates):
            coord = self.coordinates[index]
            
            # 创建编辑窗口
            edit_window = tk.Toplevel(self.root)
            edit_window.title("编辑坐标")
            edit_window.geometry("350x250")
            edit_window.resizable(False, False)
            
            # 操作类型选择
            ttk.Label(edit_window, text="操作类型:").grid(row=0, column=0, sticky=tk.W, padx=20, pady=10)
            action_var = tk.StringVar(value=coord["action"])
            action_frame = ttk.Frame(edit_window)
            action_frame.grid(row=0, column=1, sticky=tk.W, pady=10)
            
            actions = ["click", "double click", "right click", "input"]
            ttk.Combobox(action_frame, textvariable=action_var, values=actions, width=15).pack()
            
            # 输入内容
            ttk.Label(edit_window, text="输入内容:").grid(row=1, column=0, sticky=tk.W, padx=20, pady=10)
            content_var = tk.StringVar(value=coord["content"])
            content_entry = ttk.Entry(edit_window, textvariable=content_var, width=20)
            content_entry.grid(row=1, column=1, sticky=tk.W, pady=10)
            
            # 延迟时间
            ttk.Label(edit_window, text="延迟时间(秒):").grid(row=2, column=0, sticky=tk.W, padx=20, pady=10)
            delay_var = tk.StringVar(value=str(coord["delay"]))
            delay_entry = ttk.Entry(edit_window, textvariable=delay_var, width=10)
            delay_entry.grid(row=2, column=1, sticky=tk.W, pady=10)
            
            # 保存按钮
            def save_changes():
                coord["action"] = action_var.get()
                coord["content"] = content_var.get()
                try:
                    coord["delay"] = float(delay_var.get())
                except ValueError:
                    messagebox.showerror("错误", "请输入有效的延迟时间")
                    return
                
                self.update_coordinate_list()
                self.save_config()
                edit_window.destroy()
                self.status_var.set(f"已更新坐标 ({coord['x']}, {coord['y']}) 的设置")
            
            ttk.Button(edit_window, text="保存", command=save_changes).grid(row=3, column=0, columnspan=2, pady=20)
    
    def delete_selected_coordinate(self):
        """删除选中的坐标"""
        selected_items = self.tree.selection()
        if not selected_items:
            messagebox.showinfo("提示", "请先选择要删除的坐标")
            return
        
        if messagebox.askyesno("确认", "确定要删除选中的坐标吗？"):
            # 获取要删除的索引
            indices_to_delete = []
            for item in selected_items:
                index = int(self.tree.item(item, "values")[0]) - 1
                indices_to_delete.append(index)
            
            # 按降序排序，避免索引变化问题
            indices_to_delete.sort(reverse=True)
            
            # 删除坐标
            for index in indices_to_delete:
                if 0 <= index < len(self.coordinates):
                    self.coordinates.pop(index)
            
            self.update_coordinate_list()
            self.save_config()
            self.status_var.set(f"已删除 {len(indices_to_delete)} 个坐标")
            logging.info(f"删除了 {len(indices_to_delete)} 个坐标")
    
    def clear_all_coordinates(self):
        """清空所有坐标"""
        if not self.coordinates:
            messagebox.showinfo("提示", "坐标列表已经为空")
            return
        
        if messagebox.askyesno("确认", "确定要清空所有坐标吗？"):
            self.coordinates = []
            self.update_coordinate_list()
            self.save_config()
            self.status_var.set("已清空所有坐标")
            logging.info("清空了所有坐标")
    
    def start_task(self):
        """立即执行任务"""
        if self.is_running:
            # 如果任务已经在运行，不显示弹窗，避免快捷键触发时的干扰
            return
        
        if not self.coordinates:
            # 如果没有任务，通过消息框提示
            self.root.after(0, lambda: messagebox.showinfo("提示", "请先添加坐标任务"))
            return
        
        # 重置停止事件
        self.stop_event.clear()
        
        # 启动任务线程
        self.is_running = True
        self.current_row = 0
        self.status_var.set("任务正在执行...")
        
        try:
            loop_count = int(self.loop_count_var.get())
            if loop_count < 1:
                loop_count = 1
        except ValueError:
            loop_count = 1
        
        task_thread = threading.Thread(target=self.execute_task, args=(loop_count,))
        task_thread.daemon = True
        task_thread.start()
    
    def start_scheduled_task(self):
        """定时执行任务"""
        try:
            hour = int(self.hour_var.get())
            minute = int(self.minute_var.get())
            second = int(self.second_var.get())
        except ValueError:
            messagebox.showerror("错误", "请输入有效的时间")
            return
        
        if not self.coordinates:
            messagebox.showinfo("提示", "请先添加坐标任务")
            return
        
        # 计算等待时间
        now = datetime.datetime.now()
        target_time = now.replace(hour=hour, minute=minute, second=second, microsecond=0)
        
        # 如果目标时间已过，设置为明天
        if target_time <= now:
            target_time += datetime.timedelta(days=1)
        
        wait_seconds = (target_time - now).total_seconds()
        
        self.status_var.set(f"任务已调度，将在 {hour:02d}:{minute:02d}:{second:02d} 执行")
        messagebox.showinfo("调度成功", f"任务将在 {hour:02d}:{minute:02d}:{second:02d} 自动执行")
        
        # 启动调度线程
        scheduler_thread = threading.Thread(target=self.schedule_task, args=(wait_seconds,))
        scheduler_thread.daemon = True
        scheduler_thread.start()
    
    def schedule_task(self, wait_seconds):
        """等待指定时间后执行任务"""
        time.sleep(wait_seconds)
        self.start_task()
    
    def execute_task(self, loop_count):
        """执行自动化任务"""
        try:
            for loop in range(loop_count):
                if self.stop_event.is_set():
                    break
                
                self.status_var.set(f"执行循环 {loop + 1}/{loop_count}")
                
                for i, coord in enumerate(self.coordinates):
                    if self.stop_event.is_set():
                        break
                    
                    # 更新状态
                    progress = f"循环 {loop + 1}/{loop_count} - 任务 {i + 1}/{len(self.coordinates)}"
                    self.status_var.set(progress)
                    
                    # 移动鼠标到指定位置
                    pyautogui.moveTo(coord["x"], coord["y"])
                    time.sleep(0.5)  # 等待鼠标移动完成
                    
                    # 执行操作
                    action = coord["action"]
                    
                    if action == "click":
                        pyautogui.click()
                    elif action == "double click":
                        pyautogui.doubleClick()
                    elif action == "right click":
                        pyautogui.rightClick()
                    elif action == "input":
                        # 如果有Excel数据且内容为空，尝试从Excel获取数据
                        content = coord["content"]
                        if content == "" and self.excel_data is not None and not self.excel_data.empty:
                            # 循环使用Excel数据
                            row_index = self.current_row % len(self.excel_data)
                            # 尝试使用第一列数据
                            if len(self.excel_data.columns) > 0:
                                col_name = self.excel_data.columns[0]
                                content = str(self.excel_data.iloc[row_index][col_name])
                                self.current_row += 1
                        
                        if content:
                            pyautogui.typewrite(content)
                    
                    # 等待延迟
                    time.sleep(coord["delay"])
            
            if not self.stop_event.is_set():
                self.status_var.set("任务执行完成")
                logging.info("任务执行完成")
        except Exception as e:
            self.status_var.set(f"任务执行出错: {str(e)}")
            logging.error(f"任务执行出错: {str(e)}")
        finally:
            self.is_running = False
    
    def stop_task(self):
        """停止任务执行"""
        if not self.is_running:
            # 如果没有运行的任务，通过消息框提示
            self.root.after(0, lambda: messagebox.showinfo("提示", "没有正在执行的任务"))
            return
        
        # 设置停止事件
        self.stop_event.set()
        self.status_var.set("正在停止任务...")
    
    def save_config(self):
        """保存配置到文件"""
        config = {
            "coordinates": self.coordinates,
            "loop_count": self.loop_count_var.get(),
            "schedule_time": {
                "hour": self.hour_var.get(),
                "minute": self.minute_var.get(),
                "second": self.second_var.get()
            }
        }
        
        try:
            with open(self.config_file, "w", encoding="utf-8") as f:
                json.dump(config, f, ensure_ascii=False, indent=2)
            logging.info("配置已保存")
        except Exception as e:
            logging.error(f"保存配置失败: {str(e)}")
    
    def load_config(self):
        """从文件加载配置"""
        if not os.path.exists(self.config_file):
            return
        
        try:
            with open(self.config_file, "r", encoding="utf-8") as f:
                config = json.load(f)
            
            # 加载坐标数据
            if "coordinates" in config:
                self.coordinates = config["coordinates"]
                self.update_coordinate_list()
            
            # 加载循环次数
            if "loop_count" in config:
                self.loop_count_var.set(config["loop_count"])
            
            # 加载定时设置
            if "schedule_time" in config:
                time_config = config["schedule_time"]
                if "hour" in time_config:
                    self.hour_var.set(time_config["hour"])
                if "minute" in time_config:
                    self.minute_var.set(time_config["minute"])
                if "second" in time_config:
                    self.second_var.set(time_config["second"])
            
            self.status_var.set("配置已加载")
            logging.info("配置已加载")
        except Exception as e:
            logging.error(f"加载配置失败: {str(e)}")
    
    def start_hotkey_listener(self):
        """启动全局快捷键监听"""
        def hotkey_listener():
            while True:
                # 监听F5键执行任务
                if keyboard.is_pressed('f5'):
                    # 使用root.after确保在GUI线程中执行
                    self.root.after(0, self.start_task)
                    # 防止重复触发
                    time.sleep(0.5)
                
                # 监听F6键停止任务
                if keyboard.is_pressed('f6'):
                    self.root.after(0, self.stop_task)
                    # 防止重复触发
                    time.sleep(0.5)
                
                # 监听F7键选择坐标
                if keyboard.is_pressed('f7'):
                    self.root.after(0, self.start_coordinate_selection)
                    # 防止重复触发
                    time.sleep(0.5)
                
                # 短暂休眠，减少CPU占用
                time.sleep(0.1)
        
        # 创建并启动快捷键监听线程
        self.hotkey_thread = threading.Thread(target=hotkey_listener, daemon=True)
        self.hotkey_thread.start()
        self.status_var.set("快捷键已启用: F5执行, F6停止, F7选坐标")
        logging.info("全局快捷键监听已启动")

if __name__ == "__main__":
    # 设置中文字体支持
    root = tk.Tk()
    
    # 创建并运行应用
    app = AutoToolApp(root)
    
    # 启动全局快捷键监听
    app.start_hotkey_listener()
    
    # 绑定全局Esc键停止任务
    def on_global_esc(event):
        if app.is_running:
            app.stop_task()
    
    root.bind("<Escape>", on_global_esc)
    
    # 程序退出时保存配置
    def on_closing():
        app.save_config()
        root.destroy()
    
    root.protocol("WM_DELETE_WINDOW", on_closing)
    
    # 运行主循环
    root.mainloop()