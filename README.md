# Z24PDF工作台

一个单文件、免安装的 PDF 编辑工具，图标采用随附的 `z24.svg` 矢量 Logo。

## 1. 软件功能

- **多文件合并**：将 PDF、Word（doc/docx/docm/rtf）、图片（png/jpg/jpeg/bmp/gif/tif/tiff/webp）按自定义顺序合并为一个 PDF；多帧 TIFF/GIF 会逐页导入。
- **页面查看与编辑**：
  - 左侧缩略图支持拖动排序，拖动时插入位置会显示蓝色高亮条，松开后恢复；
  - Ctrl / Shift 多选页面，支持旋转 ±90°、删除选中页；
  - 页面支持按钮、滑块、Ctrl + 滚轮自由缩放，以及“适应宽度 / 适应页面”；
  - 页面超出窗口时可直接按住左键拖动平移，光标会变为抓手；
  - 可将图片、Word、PDF 插入到当前页之前、之后或文档末尾；
  - 页面显示区带 `Z24.TOP` 水印背景。
- **打印**：打印选中的一页或多页，自动按纸张尺寸缩放居中。
- **导出图片**：将选中页导出为 PNG 或 JPG，分辨率 72–600 DPI 可调。
- **保存**：支持保存和另存为 PDF，源文件不会被直接覆盖。
- **中英文切换**：工具栏最右侧的“中 / EN”按钮可即时切换界面语言，选择会被记住，下次启动自动沿用。

## 2. 运行环境支持

- **操作系统**：Windows 10 / Windows 11 64 位。
- **使用 exe**：双击 `Z24PDF工作台.exe` 即可运行，无需安装 Python、Qt 或其他依赖。
- **Word 转 PDF**：合并或插入 Word 文档时，调用本机已安装的 Microsoft Word（Office 2016 及以上均可）；转换期间请勿关闭后台 Word 进程。若电脑未安装 Word，其他功能仍可正常使用。
- **打印**：需要系统已安装打印机或虚拟打印机驱动。
- **从源码运行（可选）**：Python 3.13；依赖 `PySide6-Essentials`、`pymupdf`、`Pillow`、`pywin32`；打包工具为 `PyInstaller`。`make_icon.py` 需要 `PySide6-Essentials` 中的 QtSvg 模块，用于从 `z24.svg` 重新生成 `z24.ico`。

## 3. 下载与安全校验

> **下载安全提醒**
>
> 请**只从本仓库的 GitHub Releases 页面下载**，不要使用第三方网盘、论坛转存或他人转发的链接——那些版本可能被篡改过。
> 下载后请先核对下方的 SHA256，确认一致再运行。首次运行时 Windows 若提示“不安全”，属于未签名软件的正常现象，按文末说明处理即可。

- **下载地址**：[GitHub Releases](https://github.com/z24top/Z24PDF/releases/latest) 页面下方的 `Z24PDF.exe`（即 Z24PDF工作台.exe；GitHub 会自动过滤资产名中的中文字符）。
- **SHA256**：`6e8e4ea57c19753f248616f32defc8008cad83cac8aabe03caeacfcbd5fe47eb`
- **文件大小**：54,578,152 字节（约 52 MB）

下载后可在 PowerShell 中执行以下命令核对文件完整性：

```powershell
Get-FileHash "下载的Z24PDF.exe路径" -Algorithm SHA256
```

将输出的哈希值与上面一致即说明文件完整、未被篡改。

> **关于 Windows 的“不安全”提示**：本程序为个人开发、未购买代码签名证书，且 PyInstaller 打包的自解压特征容易被 SmartScreen 误判，首次运行时 Windows 可能提示“未知发布者”。这不是病毒——请确认文件来自本仓库并通过上述哈希校验后，点击“更多信息”→“仍要运行”即可正常使用。

## 4. 网站

- 网站：<https://z24.top>
