"""
@Project : MatrixDocumentTool
@File    : Build.py
@Author  : matrix
@Date    : 2025/10/8
@Desc    : 
"""
import PyInstaller.__main__
import os

# 获取当前目录
current_dir = os.path.dirname(os.path.abspath(__file__))

# 资源文件路径
assets_dir = os.path.join(current_dir, 'Assets')
scripts_dir = os.path.join(current_dir, 'Scripts')

# 资源文件列表，用于添加到打包中
add_data = [
    (assets_dir, 'Assets'),
    (scripts_dir, 'Scripts')
]

# 将资源文件列表转换为命令行参数
data_args = []
for src, dst in add_data:
    data_args.append('--add-data')
    data_args.append(f'{src}{os.pathsep}{dst}')

# PyInstaller命令行参数
args = [
    scripts_dir+'/Start.py',
    '--onefile',
    '--windowed',
    '--icon', os.path.join(assets_dir, 'Img', 'head_64x64_normal.ico'),
    '--name', 'Matrix工具助手',
    '--clean',
    '--noconfirm',
] + data_args

# 运行打包
PyInstaller.__main__.run(args)