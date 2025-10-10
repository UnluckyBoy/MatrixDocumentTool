"""
@Project : MatrixDocumentTool
@File    : Start.py
@Author  : matrix
@Date    : 2025/10/8
@Desc    : 
"""
import os
import threading
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox

import pystray
from PIL import Image,ImageDraw

from Scripts.View.PDFtoPPTConverter import PDFtoPPTConverter
from Scripts.View.PDFtoWordConverter import PDFtoWordConverter

class MainApplication:
    def __init__(self, root):
        self.tray_thread = None
        self.tray_icon = None
        self.content_frame = None
        self.root = root
        self.root.title("Matrix工具助手")
        # self.root.geometry("800x600")
        self.root.resizable(True, True)

        self.current_frame = None # 防止初始报错
        # 设置应用图标
        self.set_application_icon()
        # 居中显示窗口
        window_width = 800
        window_height = 600
        self.center_window(window_width, window_height)
        # 创建主界面框架
        self.setup_main_ui()

        # 存储当前显示的页面
        self.current_frame = None

        # 托盘图标相关
        self.tray_icon = None
        self.tray_thread = None
        # 设置窗口关闭事件
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        # 创建托盘图标
        self.create_tray_icon()

    def center_window(self, width, height):
        """将窗口居中显示在屏幕上"""
        # 获取屏幕尺寸
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        # 计算窗口位置
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        # 设置窗口位置和大小
        self.root.geometry(f"{width}x{height}+{x}+{y}")

    def set_application_icon(self):
        """设置应用程序图标"""
        base_ico_path="../Assets/Img/head_64x64_normal.ico"
        try:
            # 尝试使用相对路径
            icon_paths = [base_ico_path,
                "../head_64x64_normal.ico",
                "../Assets/Img/head_64x64_normal.ico"
            ]
            for icon_path in icon_paths:
                if os.path.exists(icon_path):
                    self.root.iconbitmap(icon_path)
                    print(f"图标加载成功: {icon_path}")
                    return
            print("警告: 未找到图标文件，使用默认图标")
        except Exception as e:
            print(f"设置图标时出错: {e}")

    def setup_main_ui(self):
        # 创建主容器
        main_container = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        main_container.pack(fill=tk.BOTH, expand=True)

        # 创建左侧边栏
        self.create_sidebar(main_container)

        # 创建右侧内容区域
        self.content_frame = ttk.Frame(main_container, padding="10")
        main_container.add(self.content_frame, weight=1)

        # 显示欢迎界面
        self.show_welcome_screen()

    def create_sidebar(self, parent):
        """创建左侧边栏"""
        sidebar_frame = ttk.Frame(parent, width=150, relief=tk.RAISED)
        parent.add(sidebar_frame, weight=0)

        # 应用标题
        title_label = tk.Label(
            sidebar_frame,
            text="Matrix万能助手",
            font=("Arial", 12, "bold"),
            bg="#2c3e50",
            fg="white",
            pady=10
        )
        title_label.pack(fill=tk.X)

        # 功能列表
        functions_frame = ttk.Frame(sidebar_frame)
        functions_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=10)

        self.converter_types = {
            "word": {
                "class": PDFtoWordConverter,
                "title": "PDF转Word工具"
            },
            "powerpoint": {
                "class": PDFtoPPTConverter,
                "title": "PDF转PPT工具"
            }
        }

        # PDF转换工具按钮
        word_button = tk.Button(
            functions_frame,
            text="PDF转Word",
            # command=self.show_pdf_word_converter,
            command=lambda: self.show_converter("word"),
            bg="#3498db",
            fg="white",
            font=("Arial", 10),
            width=15,
            pady=8
        )
        word_button.pack(pady=5)

        powerpoint_button = tk.Button(
            functions_frame,
            text="PDF转PPT",
            # command=self.show_pdf_powerpoint_converter,
            command=lambda: self.show_converter("powerpoint"),
            bg="#FF8247",
            fg="white",
            font=("Arial", 10),
            width=15,
            pady=8
        )
        powerpoint_button.pack(pady=5)

        # 可以添加更多工具按钮
        placeholder_button = tk.Button(
            functions_frame,
            text="其他工具",
            command=self.placeholder_function,
            bg="#7f8c8d",
            fg="white",
            font=("Arial", 10),
            width=15,
            pady=8
            # state=tk.DISABLED
        )
        placeholder_button.pack(pady=5)

        # 底部信息
        info_frame = ttk.Frame(sidebar_frame)
        info_frame.pack(side=tk.BOTTOM, fill=tk.X, padx=5, pady=10)

        version_label = tk.Label(
            info_frame,
            text="版本 1.0",
            font=("Arial", 8),
            fg="#7f8c8d"
        )
        version_label.pack()

    def show_welcome_screen(self):
        """显示欢迎界面"""
        self.clear_content()

        welcome_frame = ttk.Frame(self.content_frame)
        welcome_frame.pack(fill=tk.BOTH, expand=True)

        # 欢迎标题
        welcome_label = tk.Label(
            welcome_frame,
            text="欢迎使用Matrix工具助手",
            font=("Arial", 20, "bold"),
            fg="#2c3e50"
        )
        welcome_label.pack(pady=50)

        self.current_frame = welcome_frame
    def show_converter(self,converter_type):
        self.clear_content()

        # 创建容器框架
        container_frame = ttk.Frame(self.content_frame)
        container_frame.pack(fill=tk.BOTH, expand=True)

        # 使用grid布局管理器实现居中
        container_frame.grid_rowconfigure(0, weight=1)
        container_frame.grid_rowconfigure(2, weight=1)
        container_frame.grid_columnconfigure(0, weight=1)
        container_frame.grid_columnconfigure(2, weight=1)

        # 创建转换器工具的容器
        converter_container = ttk.Frame(container_frame)
        converter_container.grid(row=1, column=1, sticky="nsew")

        # 获取转换器类型的信息
        converter_info = self.converter_types.get(converter_type)
        if not converter_info:
            self.show_error(converter_container, f"未知的转换器类型: {converter_type}")
            return

        # 创建转换器工具的实例
        try:
            converter_class = converter_info["class"]
            converter_instance = converter_class(converter_container)
            # 如果需要，可以设置标题
            # title = converter_info["title"]
            # 你可以在转换器内部设置标题，或者在这里创建一个标题标签
        except Exception as e:
            self.show_error(converter_container, f"加载{converter_info['title']}时出错: {str(e)}")

        self.current_frame = container_frame
        pass

    @staticmethod
    def show_error(parent, message):
        error_label = tk.Label(
            parent,
            text=message,
            font=("Arial", 10),
            fg="#e74c3c"
        )
        error_label.pack(pady=20)
        pass

    @staticmethod
    def placeholder_function():
        """占位函数，用于未来添加的功能"""
        # self.clear_content()
        messagebox.showinfo("提示", "此功能正在开发中...")

    def clear_content(self):
        """清除内容区域"""
        if self.current_frame:
            self.current_frame.destroy()
        self.current_frame = None

    def create_tray_icon(self):
        """创建系统托盘图标"""
        try:
            # 尝试加载自定义图标
            icon_paths = [
                "../Assets/Img/head_64x64_normal.ico",
                "../head_64x64_normal.ico",
                "./Assets/Img/head_64x64_normal.ico"
            ]

            for icon_path in icon_paths:
                if os.path.exists(icon_path):
                    # 使用PIL打开图标文件
                    image = Image.open(icon_path)
                    print("加载托盘图标成功~")
                    break
            else:
                # 如果没有找到图标文件，创建默认图标
                image = Image.new('RGB', (64, 64), color='#3498db')
                dc = ImageDraw.Draw(image)
                dc.rectangle([16, 16, 48, 48], fill='#2c3e50')
        except Exception as e:
            print(f"加载托盘图标时出错: {e}")
            # 创建默认图标作为备用
            image = Image.new('RGB', (64, 64), color='#3498db')
            dc = ImageDraw.Draw(image)
            dc.rectangle([16, 16, 48, 48], fill='#2c3e50')

            # 创建托盘菜单
        menu = pystray.Menu(
            pystray.MenuItem("显示/隐藏", self.toggle_window),
            pystray.MenuItem("退出", self.quit_application)
        )

        # 创建托盘图标
        self.tray_icon = pystray.Icon("matrix_tool", image, "Matrix工具助手", menu)

        # 在单独的线程中运行托盘图标
        self.tray_thread = threading.Thread(target=self.tray_icon.run, daemon=True)
        self.tray_thread.start()

    def toggle_window(self, icon, item):
        """切换窗口显示/隐藏状态"""
        if self.root.state() == 'withdrawn' or not self.root.winfo_viewable():
            self.root.deiconify()
            self.root.lift()
            self.root.focus_force()
        else:
            self.root.withdraw()

    def quit_application(self, icon, item):
        """退出应用程序"""
        if self.tray_icon:
            self.tray_icon.stop()
        self.root.quit()
        self.root.destroy()

    # def on_closing(self):
    #     """处理窗口关闭事件"""
    #     # 隐藏窗口而不是关闭
    #     self.root.withdraw()
    # pass

    def on_closing(self):
        """处理窗口关闭事件 - 询问用户选择"""
        # 创建自定义对话框
        choice_dialog = tk.Toplevel(self.root)
        choice_dialog.title("Matrix工具助手")
        choice_dialog.geometry("300x150")
        choice_dialog.resizable(False, False)
        choice_dialog.transient(self.root)  # 设置为父窗口的临时窗口
        choice_dialog.grab_set()  # 模态对话框

        # 居中显示对话框
        choice_dialog.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() - choice_dialog.winfo_width()) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - choice_dialog.winfo_height()) // 2
        choice_dialog.geometry(f"+{x}+{y}")

        # 设置对话框图标（如果可能）
        try:
            choice_dialog.iconbitmap("Assets/Img/head_64x64_normal.ico")
        except:
            pass

        # 对话框内容
        message_label = tk.Label(
            choice_dialog,
            text="温馨提示",
            font=("Arial", 12, "bold"),
            pady=10
        )
        message_label.pack()

        info_label = tk.Label(
            choice_dialog,
            text="关闭程序将完全退出，\n隐藏到托盘程序会继续在后台运行。",
            font=("Arial", 10),
            fg="#7f8c8d",
            pady=5
        )
        info_label.pack()

        # 按钮框架
        button_frame = tk.Frame(choice_dialog)
        button_frame.pack(pady=15)

        # 隐藏到托盘按钮
        hide_button = tk.Button(
            button_frame,
            text="隐藏到托盘",
            command=lambda: self.hide_and_close_dialog(choice_dialog),
            bg="#3498db",
            fg="white",
            font=("Arial", 10),
            width=12
        )
        hide_button.pack(side=tk.LEFT, padx=5)

        # 关闭程序按钮
        quit_button = tk.Button(
            button_frame,
            text="关闭程序",
            command=lambda: self.quit_and_close_dialog(choice_dialog),
            bg="#e74c3c",
            fg="white",
            font=("Arial", 10),
            width=12
        )
        quit_button.pack(side=tk.LEFT, padx=5)

        # 取消按钮
        cancel_button = tk.Button(
            button_frame,
            text="取消",
            command=choice_dialog.destroy,
            bg="#7f8c8d",
            fg="white",
            font=("Arial", 10),
            width=8
        )
        cancel_button.pack(side=tk.LEFT, padx=5)

    def hide_and_close_dialog(self, dialog):
        """隐藏到托盘并关闭对话框"""
        dialog.destroy()
        self.root.withdraw()

    def quit_and_close_dialog(self, dialog):
        """退出程序并关闭对话框"""
        dialog.destroy()
        self.root.quit()
        self.root.destroy()


def main():
    root = tk.Tk()
    app = MainApplication(root)
    root.mainloop()

if __name__ == "__main__":
    main()