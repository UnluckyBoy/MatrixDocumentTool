"""
@Project : MatrixDocumentTool
@File    : PDFtoPPTConverter.py
@Author  : matrix
@Date    : 2025/10/8
@Desc    : 
"""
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
import sys
import threading
from pdf2image import convert_from_path
from pptx import Presentation
from pptx.util import Inches
import tempfile


class PDFtoPPTConverter:
    def __init__(self, parent):
        # 保存父容器引用
        self.parent = parent

        # 设置 poppler 路径
        self.setup_poppler_path()

        # 初始化变量
        self.pdf_path = tk.StringVar()
        self.ppt_path = tk.StringVar()
        self.conversion_in_progress = False

        self.setup_ui()

    def setup_poppler_path(self):
        """设置 poppler 路径"""
        # 可能的 poppler 路径
        possible_paths = [
            # 项目内的 poppler 目录
            os.path.join(os.path.dirname(__file__), "..", "..", "poppler", "Library", "bin"),
            os.path.join(os.path.dirname(__file__), "..", "..", "poppler", "bin"),
            os.path.join(os.path.dirname(__file__), "..", "poppler", "Library", "bin"),
            os.path.join(os.path.dirname(__file__), "..", "poppler", "bin"),
            os.path.join(os.path.dirname(__file__), "poppler", "Library", "bin"),
            os.path.join(os.path.dirname(__file__), "poppler", "bin"),
            # 系统常见安装路径
            r"C:\poppler\Library\bin",
            r"C:\poppler\bin",
            r"C:\Program Files\poppler\Library\bin",
            r"C:\Program Files\poppler\bin",
            r"C:\Program Files (x86)\poppler\Library\bin",
            r"C:\Program Files (x86)\poppler\bin",
        ]

        # 检查并添加 poppler 路径
        for path in possible_paths:
            abs_path = os.path.abspath(path)
            if os.path.exists(abs_path):
                os.environ["PATH"] = abs_path + os.pathsep + os.environ["PATH"]
                print(f"找到 poppler 路径: {abs_path}")
                self.poppler_path = abs_path
                break
        else:
            print("警告: 未找到 poppler，PDF转PPT功能可能无法正常工作")
            self.poppler_path = None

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

            # 首先尝试使用 pdf2image + poppler
            images = self.convert_pdf_to_images(self.pdf_path.get(), dpi)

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

            # 如果是 poppler 相关的错误，显示更友好的提示
            if "poppler" in str(e).lower() or "page count" in str(e).lower():
                error_msg = (
                    f"转换失败: {str(e)}\n\n"
                    "PDF转PPT功能需要 poppler 工具支持。\n"
                    "请下载 poppler 并解压到项目目录下的 poppler 文件夹中。\n\n"
                    "下载地址: http://blog.alivate.com.au/poppler-windows/\n\n"
                    "或者您可以尝试安装 PyMuPDF 作为替代方案:\n"
                    "pip install PyMuPDF"
                )
                messagebox.showerror("错误", error_msg)
            else:
                messagebox.showerror("错误", f"转换过程中出现错误:\n{str(e)}")

        finally:
            self.conversion_in_progress = False
            self.convert_btn.config(state="normal", text="开始转换")

    def convert_pdf_to_images(self, pdf_path, dpi=200):
        """将PDF转换为图像，支持多种方法"""
        # 方法1: 尝试使用 pdf2image + poppler
        try:
            if self.poppler_path:
                self.log(f"使用 pdf2image + poppler (路径: {self.poppler_path})")
                return convert_from_path(pdf_path, dpi=dpi, poppler_path=self.poppler_path)
            else:
                self.log("使用 pdf2image (系统路径)")
                return convert_from_path(pdf_path, dpi=dpi)
        except Exception as e:
            self.log(f"pdf2image 失败: {str(e)}")

            # 方法2: 尝试使用 PyMuPDF (fitz)
            try:
                self.log("尝试使用 PyMuPDF (fitz)...")
                return self.convert_pdf_to_images_with_fitz(pdf_path, dpi)
            except ImportError:
                self.log("PyMuPDF 未安装")
                raise Exception("无法转换PDF: 请安装 poppler 或 PyMuPDF")
            except Exception as e2:
                self.log(f"PyMuPDF 也失败: {str(e2)}")
                raise Exception(f"所有PDF转换方法都失败: {str(e)}; {str(e2)}")

    def convert_pdf_to_images_with_fitz(self, pdf_path, dpi=200):
        """使用 PyMuPDF (fitz) 将 PDF 转换为图像"""
        import fitz  # PyMuPDF
        from PIL import Image
        import io

        self.log(f"使用 PyMuPDF 转换PDF (DPI: {dpi})")

        doc = fitz.open(pdf_path)
        images = []

        for page_num in range(len(doc)):
            page = doc.load_page(page_num)
            # 计算缩放因子
            zoom = dpi / 72  # 72是默认DPI
            mat = fitz.Matrix(zoom, zoom)
            pix = page.get_pixmap(matrix=mat)
            img_data = pix.tobytes("png")

            # 将字节数据转换为 PIL 图像
            img = Image.open(io.BytesIO(img_data))
            images.append(img)

            # 更新进度显示
            progress = (page_num + 1) / len(doc) * 50  # 这部分占50%的进度
            self.progress["value"] = progress
            self.status_label.config(text=f"PyMuPDF处理第 {page_num + 1}/{len(doc)} 页...")
            self.parent.update_idletasks()

        doc.close()
        return images

    def log(self, message):
        self.log_text.insert(tk.END, f"{message}\n")
        self.log_text.see(tk.END)
        # 使用父容器的更新方法
        self.parent.update_idletasks()