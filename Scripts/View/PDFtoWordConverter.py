"""
@Project : MatrixDocumentTool
@File    : PDFtoWordConverter.py
@Author  : matrix
@Date    : 2025/10/8
@Desc    : 
"""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
from pdf2docx import Converter
import threading

class PDFtoWordConverter:
    def __init__(self, parent):
        # 不再创建根窗口，而是使用传入的父容器
        self.parent = parent

        # 初始化变量
        self.pdf_path = tk.StringVar()
        self.word_path = tk.StringVar()
        self.conversion_in_progress = False

        self.setup_ui()

    def setup_ui(self):
        # 主框架 - 使用固定大小
        main_frame = ttk.Frame(self.parent)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 标题
        title_label = tk.Label(
            main_frame,
            text="PDF转Word工具",
            font=("Arial", 16, "bold"),
            fg="#2c3e50"
        )
        title_label.pack(pady=10)

        # PDF文件选择区域
        pdf_frame = ttk.Frame(main_frame)
        pdf_frame.pack(fill=tk.X, pady=5)

        tk.Label(pdf_frame, text="选择PDF文件:",
                 font=("Arial", 10)).grid(row=0, column=0, sticky="w")

        pdf_entry = tk.Entry(pdf_frame, textvariable=self.pdf_path,
                             width=40, state="readonly", font=("Arial", 10))
        pdf_entry.grid(row=1, column=0, padx=(0, 5), sticky="ew")

        browse_pdf_btn = tk.Button(pdf_frame, text="浏览",
                                   command=self.browse_pdf,
                                   bg="#3498db", fg="white",
                                   font=("Arial", 10),
                                   width=8)
        browse_pdf_btn.grid(row=1, column=1)

        # Word文件保存区域
        word_frame = ttk.Frame(main_frame)
        word_frame.pack(fill=tk.X, pady=5)

        tk.Label(word_frame, text="保存Word文件:",
                 font=("Arial", 9)).grid(row=0, column=0, sticky="w")

        word_entry = tk.Entry(word_frame, textvariable=self.word_path,
                              width=40, state="readonly", font=("Arial", 10))
        word_entry.grid(row=1, column=0, padx=(0, 5), sticky="ew")

        browse_word_btn = tk.Button(word_frame, text="浏览",
                                    command=self.browse_word,
                                    bg="#3498db", fg="white",
                                    font=("Arial", 10),
                                    width=8)
        browse_word_btn.grid(row=1, column=1)

        # 转换按钮
        self.convert_btn = tk.Button(main_frame, text="开始转换",
                                     command=self.start_conversion,
                                     bg="#2ecc71", fg="white",
                                     font=("Arial", 10, "bold"),
                                     width=15, height=1)
        self.convert_btn.pack(pady=10)

        # 进度条
        self.progress = ttk.Progressbar(main_frame, orient="horizontal",
                                        length=350, mode="determinate")
        self.progress.pack(pady=5)

        # 状态标签
        self.status_label = tk.Label(main_frame, text="准备就绪",
                                     font=("Arial", 10), fg="#7f8c8d")
        self.status_label.pack(pady=5)

        # 日志区域
        log_frame = ttk.Frame(main_frame)
        log_frame.pack(fill=tk.BOTH, expand=True, pady=5)

        tk.Label(log_frame, text="转换日志:",
                 font=("Arial", 10)).pack(anchor="w")

        self.log_text = tk.Text(log_frame, height=6, font=("Arial", 10))
        self.log_text.pack(fill=tk.BOTH, expand=True, pady=(2, 0))

        # 添加滚动条
        scrollbar = tk.Scrollbar(self.log_text)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.config(yscrollcommand=scrollbar.set)
        scrollbar.config(command=self.log_text.yview)

        # 配置网格权重使输入框可扩展
        pdf_frame.columnconfigure(0, weight=1)
        word_frame.columnconfigure(0, weight=1)

    def browse_pdf(self):
        file_path = filedialog.askopenfilename(
            title="选择PDF文件",
            filetypes=[("PDF文件", "*.pdf"), ("所有文件", "*.*")]
        )
        if file_path:
            self.pdf_path.set(file_path)
            # 自动设置Word文件路径
            word_path = os.path.splitext(file_path)[0] + ".docx"
            self.word_path.set(word_path)
            self.log("已选择PDF文件: " + file_path)

    def browse_word(self):
        file_path = filedialog.asksaveasfilename(
            title="保存Word文件",
            defaultextension=".docx",
            filetypes=[("Word文档", "*.docx"), ("所有文件", "*.*")]
        )
        if file_path:
            self.word_path.set(file_path)
            self.log("设置保存路径: " + file_path)

    def start_conversion(self):
        if not self.pdf_path.get():
            messagebox.showerror("错误", "请先选择PDF文件")
            return

        if not self.word_path.get():
            messagebox.showerror("错误", "请设置Word文件保存路径")
            return

        if self.conversion_in_progress:
            return

        self.conversion_in_progress = True
        self.convert_btn.config(state="disabled", text="转换中...")
        self.progress["value"] = 0
        self.status_label.config(text="正在转换...", fg="#e67e22")

        # 在新线程中执行转换
        thread = threading.Thread(target=self.convert_pdf_to_word)
        thread.daemon = True
        thread.start()

    def convert_pdf_to_word(self):
        try:
            self.log("开始转换PDF到Word...")

            # 初始化转换器
            cv = Converter(self.pdf_path.get())

            # 转换文件
            cv.convert(self.word_path.get(), start=0, end=None)

            # 关闭转换器
            cv.close()

            self.log("转换完成!")
            self.progress["value"] = 100
            self.status_label.config(text="转换完成!", fg="#27ae60")

            messagebox.showinfo("成功", f"PDF文件已成功转换为Word文档!\n保存位置: {self.word_path.get()}")

        except Exception as e:
            self.log(f"转换出错: {str(e)}")
            self.status_label.config(text="转换失败", fg="#e74c3c")
            messagebox.showerror("错误", f"转换过程中出现错误:\n{str(e)}")

        finally:
            self.conversion_in_progress = False
            self.convert_btn.config(state="normal", text="开始转换")

    def log(self, message):
        self.log_text.insert(tk.END, f"{message}\n")
        self.log_text.see(tk.END)
        # 使用父容器的更新方法
        self.parent.update_idletasks()