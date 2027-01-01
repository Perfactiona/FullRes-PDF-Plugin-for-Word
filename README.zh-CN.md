# FullRes PDF Plugin for Word · 原图 PDF 插件

[English](README.md) · **简体中文**

直接从 Word 导出 PDF，尽可能保留文档内嵌图片的原始分辨率。分页、正文、公式和矢量图由 Word 排版和导出。整个过程在本机完成。

**[下载 Windows x64 安装包](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/releases/latest/download/FullResPDF-Plugin-for-Word-x64.msi)** · [版本说明与校验值](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/releases/latest)

![中文功能区，包含导出 PDF、另存为、English、使用说明和卸载插件](docs/ribbon-zh-CN.png)

## 安装与语言切换

1. 保存工作并关闭所有 Word 窗口。
2. 运行 `FullResPDF-Plugin-for-Word-x64.msi`，为当前 Windows 用户安装。安装包尚未数字签名，发布页提供 SHA-256 校验值。
3. 打开 Word，在“开始”旁边选择 **FullRes PDF**。首次启动默认显示英文，点击 **简体中文** 即可切换。

需要 64 位 Windows、64 位桌面版 Microsoft Word 和 .NET Framework 4.8。安装包已包含图像处理组件，无需另装 Python 或开启宏。

## 使用

| 命令 | 功能 |
| --- | --- |
| **导出 PDF** | 在原文档旁生成 `报告_FullRes.pdf`。若文件已存在，则自动保存为 `报告_FullRes_2.pdf`，以此类推。 |
| **另存为…** | 自行选择文件名和保存位置。新文档或没有本地路径的云端文档也会提示选择位置。 |
| **English** | 立即切回英文。插件会记住当前账户的选择，Word 本身的语言设置保持不变。 |
| **使用说明** | 在 Word 中查看简明操作指南。 |
| **卸载插件** | 确认后，请保存工作并关闭所有 Word 窗口。等待期间仍可取消卸载。 |

导出成功后，窗口显示文件名、大小和保存位置。点击 **打开文件夹**、**打开 PDF** 或 **完成** 即可。

## 图片与排版

插件先调用 Word 导出不含修订标记的 PDF，再将 PDF 中的位图与文档内嵌图片进行比对。匹配可靠时，插件会还原原始 RGB 像素并检查结果，同时核对页面内容、链接和书签。

- 图片分辨率以 **文档中实际保存的图片** 为准。如果 Word 已经压缩图片并丢弃了细节，插件无法恢复这些细节。
- 对于透明图、部分特殊色彩配置、经过裁剪或编辑的图片，以及无法可靠匹配的图片，插件可能保留 Word 原有的导出效果。还原高分辨率图片后，PDF 可能会变大。
- 受密码或权限保护的文档请使用 Word 自带的 PDF 导出功能。

## 隐私与卸载

插件使用本地临时文件进行处理，不改动源文档，也不会上传文档。若将 PDF 存入同步文件夹，原有的同步规则仍然有效。

若找不到插件，请重启 Word，并在 **文件 → 选项 → 加载项 → 管理 COM 加载项** 中查找。也可以在 Windows 设置的 **已安装的应用** 中卸载 **FullRes PDF Plugin for Word**。

[从源码构建并验证安装包](BUILD.md)
