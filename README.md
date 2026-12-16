<p align="center"><img src="Logo.png" width="104" alt="WordToPDF"></p>
<h1 align="center">WordToPDF</h1>
<p align="center">在 Windows 上用 Microsoft Word 批量导出 PDF。</p>

**[下载 Windows x64 版（v1.1 · ZIP）](https://github.com/CuiHR17/WordToPDF/releases/download/v1.1/WordToPDF-v1.1-win-x64.zip)** · [使用说明](使用说明.txt) · [最新版发布页](https://github.com/CuiHR17/WordToPDF/releases/latest)

## 快速开始

1. 解压下载的 ZIP，双击 `WordToPDF.exe`。需要 64 位 Windows 10 或 11、.NET Framework 4.8 和支持 `ExportAsFixedFormat2` 的 Microsoft Word 桌面版。
2. 选择或拖入一个或多个 DOC、DOCX 文件。拖入文件夹时只读取该目录的文档。
3. 核对每份 PDF 的保存位置，点击“开始转换”。默认保存在原文档旁，使用相同文件名，已有 PDF 默认跳过。

## 批量处理

- 点击铅笔按钮可单独指定 PDF 的文件名和保存位置。开始处理前仍可修改排队文件。
- 支持按 Word 标题生成 PDF 书签。转换中可以继续追加任务。
- 右上角齿轮可临时调整同时转换份数（1–4 份）及单份限时（10–180 分钟或不限时）。每次启动恢复默认，通常同时处理 2 份，每份 60 分钟。排队不计时。超时后可调整设置再重试。
- 展开单份文档可查看进度与记录。成功后可以打开 PDF 或在资源管理器中定位。
- “立即停止”中断当前任务并停止队列，已保存的 PDF 保留。处理问题后可重试未完成项。

## 使用边界

仅处理可信文档。请先保存并关闭需要转换的文件。程序在本机调用 Word，以只读方式打开文档，关闭时不保存更改。Word 自身可能刷新动态内容或访问外部链接。

程序会检查 PDF 能否读取、页数和页面尺寸。字体、Word 版本和打印设置可能影响分页，重要文档请核对版式。反馈问题时请勿上传含敏感信息的原件、日志或路径。

## 从源码构建

在 64 位 Windows 的 PowerShell 中，从仓库根目录运行以下命令。构建脚本使用系统 .NET Framework 编译器和 Windows 元数据。

```powershell
.\Build.ps1 -OutputDirectory .\dist
```

生成的 `dist\WordToPDF.exe` 可独立复制，运行环境仍需安装 Word。
