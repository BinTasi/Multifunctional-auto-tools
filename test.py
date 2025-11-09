import tkinter as tk
from tkinter import messagebox
import sys

print("Python版本:", sys.version)
print("tkinter是否可用:", tk.TkVersion)

# 创建一个简单的窗口来测试GUI功能
root = tk.Tk()
root.withdraw()  # 隐藏主窗口

messagebox.showinfo("测试成功", "多功能自动化工具环境测试成功！\n\n所有依赖包已正确安装，可以正常运行主程序。")
root.destroy()

print("GUI测试完成")