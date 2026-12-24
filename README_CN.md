# doc2docx

[![PyPI](https://img.shields.io/pypi/v/doc2docx)](https://pypi.org/project/doc2docx/)

[English](README.md)

直接在 Windows 或 macOS 上使用 Microsoft Word（**必须已安装**）将 `doc` 文件转换为 `docx` 格式。

在 Windows 上，该工具通过 [`win32com`](https://pypi.org/project/pywin32/) 实现；在 macOS 上，则通过 [JXA](https://github.com/JXA-Cookbook/JXA-Cookbook)（JavaScript for Automation，即用 JavaScript 编写的 AppleScript）实现。

## 安装

通过 brew：

```bash
brew install cosmojg/tap/doc2docx
```



通过 [pipx](https://pipxproject.github.io/pipx/)：

```bash
pipx install doc2docx
```

通过 pip：

```bash
pip install doc2docx
```



## 命令行界面（CLI）

```context
用法：doc2docx [-h] [--keep-active] [--version] input [output]
示例用法：
原位转换单个 doc 文件，从 myfile.doc 转换为 myfile.docx：
 doc2docx myfile.doc
批量转换文件夹内的 doc 文件（原位转换）。输出的 docx 文件将保存在同一文件夹中：
 doc2docx myfolder/
转换单个 doc 文件并指定显式输出文件路径：
 doc2docx input.doc output.docx
转换单个 doc 文件并输出到不同的指定文件夹：
 doc2docx input.doc output_dir/
批量转换 doc 文件夹，输出到不同的指定文件夹：
 doc2docx input_dir/ output_dir/
位置参数：
 input 输入文件或文件夹。可批量转换整个文件夹或转换单个文件
 output 输出文件或文件夹
可选参数：
 -h, --help 显示此帮助信息并退出
 --keep-active 转换后不关闭 Word
 --version 显示版本信息并退出
```



## 库调用

```python
from doc2docx import convert
convert("input.doc")
convert("input.doc", "output.docx")
convert("my_doc_folder/")
```

所有不同的调用方式请参阅上面的 CLI 文档（或 `doc2docx --help`）。命令行和 Python 库的使用方式相同。

## Jupyter Notebook

如果在 Jupyter Notebook 中使用，需要安装 `ipywidgets` 以便正确渲染 tqdm 进度条。

```text
pip install ipywidgets
jupyter nbextension enable --py widgetsnbextension
```



## 致谢

衷心感谢 [@AlJohri](https://github.com/AlJohri) 提供的出色项目 [docx2pdf](https://github.com/AlJohri/docx2pdf)，本工具正是基于它开发！
