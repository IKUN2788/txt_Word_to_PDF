<img width="1248" height="949" alt="image" src="https://github.com/user-attachments/assets/47a4b0a0-c4a1-46f4-bef0-0a264f260c9f" />


# PyQt5 TXT & Word 转 PDF 转换器

这是一个使用 Python 和 PyQt5 构建的桌面应用程序，允许用户将文本文件 (.txt) 和 Word 文档 (.doc, .docx) 转换为 PDF 格式，同时保持原始排版。

## 功能特点

- **拖拽支持**：轻松将文件或文件夹直接拖入应用程序。
- **批量处理**：一次转换多个文件。
- **目录支持**：自动扫描并添加选定文件夹中的支持文件。
- **排版保持**：使用 Microsoft Word 引擎（通过 COM 自动化）确保 PDF 输出与源文档完全一致。
- **现代化 UI**：简洁且响应迅速的界面。

## 前置要求

- Windows 操作系统（需要 MS Word 的 COM 自动化支持）
- 已安装 Microsoft Word
- Python 3.x

## 安装

1. 克隆仓库或下载源代码。
2. 安装所需的依赖项：

```bash
pip install -r requirements.txt
```

`requirements.txt` 应包含：
- `PyQt5`
- `pywin32`
- `docx2pdf`

## 使用方法

1. 运行应用程序：
   ```bash
   python main.py
   ```
2. **添加文件**：
   - 将 `.txt`, `.doc`, 或 `.docx` 文件拖入列表区域。
   - 点击“添加文件”以选择单个文件。
   - 点击“添加文件夹”以选择目录（递归搜索）。
3. **转换**：
   - 点击“开始转换”。
   - 进度条将显示状态。
   - UI 中将显示日志，指示成功或失败。
4. **输出**：
   - 生成的 PDF 文件将保存在与源文件相同的目录中，且文件名相同。

## 技术细节

### GUI (PyQt5)
界面使用 `PyQt5` 构建。主要组件包括：
- `QListWidget`：启用了拖放功能 (`setAcceptDrops(True)`)。
- `QThread`：在后台运行转换过程，防止 UI 卡顿。
- `QVBoxLayout` 和 `QHBoxLayout`：用于自适应布局管理。

### 转换逻辑 (win32com)
转换依赖于 `win32com.client` 来与已安装的 Microsoft Word 应用程序交互。
- **Word 转 PDF**：打开 `.doc` 或 `.docx` 文件并将其另存为 PDF (`wdFormatPDF = 17`)。
- **TXT 转 PDF**：在 Word 中打开 `.txt` 文件（Word 会处理分页和换行），然后导出为 PDF。

```python
import win32com.client

word = win32com.client.Dispatch("Word.Application")
doc = word.Documents.Open(abs_path)
doc.SaveAs(output_path, FileFormat=17)
doc.Close()
```

### 多线程
为了确保 UI 响应迅速，转换逻辑在单独的线程 (`QThread`) 中运行。使用信号 (`pyqtSignal`) 将进度和日志传回主线程。

## 注意事项
- 确保 Microsoft Word 没有等待任何对话框输入（通过 `DisplayAlerts = False` 处理）。
- 应用程序需要在线程内进行 COM 初始化 (`pythoncom.CoInitialize()`)。
