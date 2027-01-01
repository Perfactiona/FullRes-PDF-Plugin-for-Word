FullRes PDF Plugin for Word 1.1.1
Windows x64 · Microsoft Word desktop x64 · Per-user installation

Getting started
Close Word, install the MSI and open a document. Look for the FullRes PDF tab next to Home.
English is the default. Click 简体中文 to switch to Chinese. Click English to switch back. Your choice is saved for this Windows account.

Export PDF saves Name_FullRes.pdf next to your document. Existing files are kept and a number is added if needed.
Use Save As… to choose a different folder or name. For new documents and online locations, you will be asked where to save.
The completion window shows the file name, size and folder. Click Open folder, Open PDF or Done.
If the tab is missing, restart Word and check File → Options → Add-ins → Manage COM Add-ins.
To remove the plugin, choose Uninstall add-in and confirm. Save your work and close all Word windows. You can cancel before removal starts or uninstall from Installed apps in Windows Settings.

Scope
Word handles pagination, text, equations and vector graphics. The document is exported without revision marks.
The plugin restores confidently matched opaque raster images from the document. It checks the result locally and keeps Word’s rendering when a match is uncertain. It cannot recover detail lost before export.
Processing uses temporary local files and does not modify your source document. Your normal sync settings still apply to files saved to synced locations.

原图 PDF 插件
Windows x64 · 64 位 Microsoft Word 桌面版 · 当前 Windows 用户安装

首次启动时默认显示英文。点击 FullRes PDF → 简体中文 即可切换为中文。点击 原图 PDF → English 可切回英文。语言选择会自动保存。

使用
在 Word 中打开文档，选择“原图 PDF”选项卡，单击“导出 PDF”。默认在原文档目录生成“文档名_FullRes.pdf”。已有文件自动加序号，不覆盖。
选择“另存为…”可指定文件夹和文件名。对于未保存的新文档或没有本地路径的云端文件，程序会询问保存位置。
完成窗口仅显示文件名、大小和保存位置。可点击“打开文件夹”“打开 PDF”或“完成”。Word 源文件不被修改。
如安装时 Word 已在运行，请保存工作并退出所有 Word 窗口后再打开。可在“文件 → 选项 → 加载项 → 管理 COM 加载项”查看 FullRes PDF Plugin for Word。
如需卸载，在“原图 PDF”选项卡中点击“卸载插件”。确认后请保存文档并退出所有 Word 窗口，Windows 将自动卸载本插件。Word 仍打开时可点击“取消卸载”。也可以在 Windows 设置 → 应用 → 已安装的应用中找到 FullRes PDF Plugin for Word。

范围
在本机使用 Word 当前排版导出正文（无修订标记），然后对可靠匹配的不透明位图做无损还原，检查 RGB、页数、书签和链接。原图指文档内嵌的像素数据。Word 曾经丢弃的细节无法恢复。PDF 不是完全可编辑的 Word 副本。
用于普通 PNG、JPEG 等内嵌图片。遇到无法可靠匹配、含透明区域、特殊颜色配置、裁剪或图片效果时，保留 Word 的输出。矢量图和公式沿用 Word 原始输出。
不改变 Word 的压缩设置、宏设置或信任中心策略。工具不上传文件。通过一个仅供本次导出的临时目录处理文档，完成后清理。保存到 OneDrive 等同步目录时，原有同步规则仍然有效。

License / 许可证
The project's own code is licensed under MIT. See FullRes-PDF-MIT.txt.
项目自有代码采用 MIT 许可证，详见 FullRes-PDF-MIT.txt。第三方组件保留各自的许可证。

Components
CPython 3.14.11 (Python Software Foundation), Pillow 13.0.0, pypdf 7.4.2.
The embedded Python runtime and packages retain their respective licences in runtime/LICENSE.txt and the corresponding *.dist-info/licenses directories.
