# FullRes PDF Plugin for Word on macOS

[简体中文](#mac-版原图-pdf-插件) · [Windows](../README.md) · [Downloads](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/releases/tag/v1.2.0-mac.1)

This preview is a native macOS app with a Word service. Choose the build for your Mac under **Apple menu → About This Mac**.

| Hardware | Download |
| --- | --- |
| Apple silicon (M series) | [arm64](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/releases/download/v1.2.0-mac.1/FullResPDF-Plugin-for-Word-macOS-arm64.zip) |
| Intel processor | [x86_64](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/releases/download/v1.2.0-mac.1/FullResPDF-Plugin-for-Word-macOS-x86_64.zip) |

## Install and open

Use macOS 13 or later. Unzip and move **FullRes PDF.app** to Applications. Open the app once. It starts in English. **简体中文** switches to Chinese and **English** switches back. The choice is saved locally.

This preview has an ad hoc signature and has not been notarized by Apple. Gatekeeper may block downloaded apps. Follow your Mac’s security policy. A source build is documented below. No Python installation is needed for the packaged app.

## Export from Word

1. Open a local DOCX in desktop Word and save your changes. Leave it active.
2. Use **Word → Services → Export FullRes PDF**. If the command is missing, open the app and click **Export PDF**. **Save As…** lets you choose the destination.
3. macOS may request permission for FullRes PDF to control Microsoft Word. The app asks Word to create a temporary PDF from the active saved document.

The app saves `Document_FullRes.pdf` beside the DOCX unless you choose another folder. Existing files are kept. When done, choose **Open folder**, **Open PDF** or **Done**.

## Use an existing PDF

This mode runs without Apple events or Word automation. In Word, save a local DOCX and export the same version as a PDF. In FullRes PDF, choose **Choose DOCX and PDF…**, select the DOCX, then its PDF and the destination. Keep both input files unchanged until the export finishes.

The PDF supplies the text, pagination, links and bookmarks. The DOCX supplies original image data. Only confidently matched supported raster images are restored. Transparent, edited or ambiguous images may retain their PDF rendering. Embedded image detail already discarded by Word cannot be recovered. Larger PDF files are possible. Processing is local.

## Verification and removal

The preview is tested on macOS runners using synthetic documents, a PDF produced by Core Graphics and the bundled executable. Live interaction with desktop Word still requires testing on a Mac with Office. If automatic export fails, use the existing PDF option above.

Quit FullRes PDF and move **FullRes PDF.app** to the Trash to remove the app and its service. Your documents and PDFs remain in place.

## Build from source

On an Apple silicon or Intel Mac with Xcode command line tools and Python 3.13, use a fresh checkout. In the repository root run the following commands.

```sh
python3.13 -m venv .venv
source .venv/bin/activate
python -m pip install --only-binary :all: --require-hashes -r macos/requirements.txt
bash macos/build.sh
```

The script builds for the current CPU, checks the packaged worker and creates a ZIP in `dist-macos`. The build needs an empty output directory.

## Mac 版原图 PDF 插件

支持 macOS 13 及更新版本。在苹果菜单的“关于本机”中查看芯片类型，然后下载 [Apple 芯片版](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/releases/download/v1.2.0-mac.1/FullResPDF-Plugin-for-Word-macOS-arm64.zip) 或 [Intel 版](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/releases/download/v1.2.0-mac.1/FullResPDF-Plugin-for-Word-macOS-x86_64.zip)。

解压后将 **FullRes PDF.app** 拖到“应用程序”文件夹，先启动一次。界面默认显示英文，点击 **简体中文** 切换语言。这个预览版使用本地临时签名，尚未通过 Apple 公证。macOS 可能阻止打开下载的应用，请遵循设备的安全策略。

### 从 Word 导出

1. 在 Mac 桌面版 Word 中打开本地 DOCX，先保存修改。
2. 选择 **Word → 服务 → Export FullRes PDF**。如果菜单未出现，可直接打开应用，点击 **导出 PDF** 或 **另存为…**。
3. 首次自动导出时，macOS 可能询问是否允许本应用控制 Word。导出完成后可选择 **打开文件夹**、**打开 PDF** 或 **完成**。

### 使用现有 PDF

也可以先在 Word 中保存 DOCX，再将同一版本导出为 PDF。在本应用点击 **选择 DOCX 和 PDF…**，依次选中两份文件并指定输出位置。这种方式无需控制 Word，适合自动导出权限受限的环境。

插件保留原 PDF 的排版，使用 DOCX 中的内嵌图片还原能够可靠匹配的位图。透明图、经过编辑或难以匹配的图片可能保留 PDF 中的版本。Word 之前已经丢弃的细节无法恢复。处理过程在本地完成，原文件不会被覆盖。

自动测试覆盖两种芯片上的应用构建、macOS 原生 PDF 和打包后的图片处理程序。真实 Mac 版 Word 的菜单和自动导出仍待实机验证。卸载时退出应用，将 **FullRes PDF.app** 移到废纸篓即可。
