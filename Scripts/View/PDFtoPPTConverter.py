"""
@Project : MatrixDocumentTool
@File    : PDFtoPPTConverter.py
@Author  : matrix
@Date    : 2025/10/8
@Desc    : 
"""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import threading
from pdf2image import convert_from_path
from pptx import Presentation
from pptx.util import Inches
import tempfile


class PDFtoPPTConverter:
    def __init__(self, parent):
        # 保存父容器引用
        self.parent = parent

        # 初始化变量
        self.pdf_path = tk.StringVar()
        self.ppt_path = tk.StringVar()
        self.conversion_in_progress = False

        self.setup_ui()

    def setup_ui(self):
        # 主框架
        main_frame = ttk.Frame(self.parent)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 标题
        title_label = tk.Label(
            main_frame,
            text="PDF转PPT工具",
            font=("Arial", 16, "bold"),
            fg="#2c3e50"
        )
        title_label.pack(pady=10)

        # PDF文件选择区域
        pdf_frame = ttk.Frame(main_frame)
        pdf_frame.pack(fill=tk.X, pady=5)

        tk.Label(pdf_frame, text="选择PDF文件:",
                 font=("Arial", 9)).grid(row=0, column=0, sticky="w")

        pdf_entry = tk.Entry(pdf_frame, textvariable=self.pdf_path,
                             width=30, state="readonly", font=("Arial", 9))
        pdf_entry.grid(row=1, column=0, padx=(0, 5), sticky="ew")

        browse_pdf_btn = tk.Button(pdf_frame, text="浏览",
                                   command=self.browse_pdf,
                                   bg="#3498db", fg="white",
                                   font=("Arial", 9),
                                   width=8)
        browse_pdf_btn.grid(row=1, column=1)

        # PPT文件保存区域
        ppt_frame = ttk.Frame(main_frame)
        ppt_frame.pack(fill=tk.X, pady=5)

        tk.Label(ppt_frame, text="保存PPT文件:",
                 font=("Arial", 9)).grid(row=0, column=0, sticky="w")

        ppt_entry = tk.Entry(ppt_frame, textvariable=self.ppt_path,
                             width=30, state="readonly", font=("Arial", 9))
        ppt_entry.grid(row=1, column=0, padx=(0, 5), sticky="ew")

        browse_ppt_btn = tk.Button(ppt_frame, text="浏览",
                                   command=self.browse_ppt,
                                   bg="#3498db", fg="white",
                                   font=("Arial", 9),
                                   width=8)
        browse_ppt_btn.grid(row=1, column=1)

        # 转换按钮
        self.convert_btn = tk.Button(main_frame, text="开始转换",
                                     command=self.start_conversion,
                                     bg="#e67e22", fg="white",
                                     font=("Arial", 10, "bold"),
                                     width=15, height=1)
        self.convert_btn.pack(pady=10)

        # 进度条
        self.progress = ttk.Progressbar(main_frame, orient="horizontal",
                                        length=350, mode="determinate")
        self.progress.pack(pady=5)

        # 状态标签
        self.status_label = tk.Label(main_frame, text="准备就绪",
                                     font=("Arial", 9), fg="#7f8c8d")
        self.status_label.pack(pady=5)

        # 选项框架
        options_frame = ttk.LabelFrame(main_frame, text="转换选项", padding=5)
        options_frame.pack(fill=tk.X, pady=5)

        # 图像质量选项
        self.quality_var = tk.StringVar(value="medium")
        quality_label = tk.Label(options_frame, text="图像质量:", font=("Arial", 9))
        quality_label.grid(row=0, column=0, sticky="w", padx=5)

        quality_low = ttk.Radiobutton(options_frame, text="低", variable=self.quality_var, value="low")
        quality_low.grid(row=0, column=1, sticky="w", padx=5)

        quality_medium = ttk.Radiobutton(options_frame, text="中", variable=self.quality_var, value="medium")
        quality_medium.grid(row=0, column=2, sticky="w", padx=5)

        quality_high = ttk.Radiobutton(options_frame, text="高", variable=self.quality_var, value="high")
        quality_high.grid(row=0, column=3, sticky="w", padx=5)

        # 日志区域
        log_frame = ttk.Frame(main_frame)
        log_frame.pack(fill=tk.BOTH, expand=True, pady=5)

        tk.Label(log_frame, text="转换日志:",
                 font=("Arial", 9)).pack(anchor="w")

        self.log_text = tk.Text(log_frame, height=6, font=("Arial", 9))
        self.log_text.pack(fill=tk.BOTH, expand=True, pady=(2, 0))

        # 添加滚动条
        scrollbar = tk.Scrollbar(self.log_text)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.config(yscrollcommand=scrollbar.set)
        scrollbar.config(command=self.log_text.yview)

        # 配置网格权重使输入框可扩展
        pdf_frame.columnconfigure(0, weight=1)
        ppt_frame.columnconfigure(0, weight=1)

    def browse_pdf(self):
        file_path = filedialog.askopenfilename(
            title="选择PDF文件",
            filetypes=[("PDF文件", "*.pdf"), ("所有文件", "*.*")]
        )
        if file_path:
            self.pdf_path.set(file_path)
            # 自动设置PPT文件路径
            ppt_path = os.path.splitext(file_path)[0] + ".pptx"
            self.ppt_path.set(ppt_path)
            self.log("已选择PDF文件: " + file_path)

    def browse_ppt(self):
        file_path = filedialog.asksaveasfilename(
            title="保存PPT文件",
            defaultextension=".pptx",
            filetypes=[("PowerPoint文档", "*.pptx"), ("所有文件", "*.*")]
        )
        if file_path:
            self.ppt_path.set(file_path)
            self.log("设置保存路径: " + file_path)

    def start_conversion(self):
        if not self.pdf_path.get():
            messagebox.showerror("错误", "请先选择PDF文件")
            return

        if not self.ppt_path.get():
            messagebox.showerror("错误", "请设置PPT文件保存路径")
            return

        if self.conversion_in_progress:
            return

        self.conversion_in_progress = True
        self.convert_btn.config(state="disabled", text="转换中...")
        self.progress["value"] = 0
        self.status_label.config(text="正在转换...", fg="#e67e22")

        # 在新线程中执行转换
        thread = threading.Thread(target=self.convert_pdf_to_ppt)
        thread.daemon = True
        thread.start()

    def convert_pdf_to_ppt(self):
        try:
            self.log("开始转换PDF到PPT...")

            # 获取质量设置
            quality_map = {
                "low": 100,
                "medium": 200,
                "high": 300
            }
            dpi = quality_map.get(self.quality_var.get(), 200)

            # 转换PDF为图像
            self.log(f"正在将PDF页面转换为图像 (DPI: {dpi})...")
            images = convert_from_path(self.pdf_path.get(), dpi=dpi)

            # 创建PPT
            self.log("正在创建PPT文档...")
            prs = Presentation()

            # 设置PPT尺寸为宽屏16:9
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)

            # 添加每页PDF作为PPT幻灯片
            total_pages = len(images)
            for i, image in enumerate(images):
                # 更新进度
                progress = (i + 1) / total_pages * 100
                self.progress["value"] = progress
                self.status_label.config(text=f"正在处理第 {i + 1}/{total_pages} 页...")

                # 创建新幻灯片
                slide_layout = prs.slide_layouts[6]  # 空白布局
                slide = prs.slides.add_slide(slide_layout)

                # 将图像保存为临时文件
                with tempfile.NamedTemporaryFile(delete=False, suffix='.png') as tmp_file:
                    image.save(tmp_file.name, 'PNG')

                    # 添加图像到幻灯片
                    left = top = Inches(0)
                    pic = slide.shapes.add_picture(tmp_file.name, left, top,
                                                   width=prs.slide_width,
                                                   height=prs.slide_height)

                # 删除临时文件
                os.unlink(tmp_file.name)

                self.log(f"已处理第 {i + 1} 页")

                # 更新界面
                self.parent.update_idletasks()

            # 保存PPT
            self.log("正在保存PPT文件...")
            prs.save(self.ppt_path.get())

            self.log("转换完成!")
            self.progress["value"] = 100
            self.status_label.config(text="转换完成!", fg="#27ae60")

            messagebox.showinfo("成功", f"PDF文件已成功转换为PPT文档!\n保存位置: {self.ppt_path.get()}")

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