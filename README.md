# FullRes PDF Plugin for Word

**English** · [简体中文](README.zh-CN.md) · [MIT License](LICENSE) · [Code signing policy](CODE_SIGNING.md) · [Privacy policy](CODE_SIGNING.md#privacy-policy)

Export a PDF from Microsoft Word while keeping the original resolution of matching embedded images. Word lays out the pages, so text, equations and vector drawings use Word’s own PDF rendering. Processing runs locally on your computer.

**[Download the Windows x64 installer](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/releases/latest/download/FullResPDF-Plugin-for-Word-x64.msi)** · [Release notes and checksums](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/releases/latest)

**[macOS preview · Apple silicon and Intel](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/releases/tag/v1.2.0-mac.1)** · [Mac installation and usage](macos/README.md)

Windows provides the **FullRes PDF** ribbon tab. The Mac app integrates through the **Word → Services** menu and can also process an existing DOCX and PDF pair. The instructions below cover the Windows plugin.

![English ribbon with Export PDF, Save As, the language switch, User guide and Uninstall add-in](docs/ribbon-en.png)

## Install on Windows

1. Save your work and close all Word windows.
2. Run `FullResPDF-Plugin-for-Word-x64.msi` for your Windows account. The installer is unsigned. The release includes a SHA-256 checksum.
3. Open a document in Word and select **FullRes PDF** next to **Home**.

Requires 64-bit Windows, 64-bit desktop Microsoft Word and .NET Framework 4.8. The installer includes the image processing runtime. You do not need to install Python or enable macros.

## Export

| Command | What it does |
| --- | --- |
| **Export PDF** | Saves `Report_FullRes.pdf` beside `Report.docx`. If that PDF exists, the next file is named `Report_FullRes_2.pdf`. |
| **Save As…** | Lets you choose a file name and folder. New documents and documents without a local path also prompt for a location. |
| **简体中文** | Switches the plugin to Simplified Chinese immediately. Click **English** to switch back. The choice is saved for your Windows account. |
| **User guide** | Opens a short guide inside Word. |
| **Uninstall add-in** | Asks for confirmation and waits for you to close Word before removal. You can cancel while it waits. |

The completion window shows the file name, size and folder. Choose **Open folder**, **Open PDF** or **Done**.

## What the plugin preserves

The plugin takes the PDF created by Word without revision marks and compares its raster images with images embedded in the document. When there is a reliable match, it restores the original RGB pixels and checks the result. It also checks page contents, links and bookmarks against Word’s PDF.

- The source is the image stored **inside the Word document**. Detail already discarded by Word cannot be recovered.
- Transparent images, some colour profiles, cropped or edited pictures and ambiguous matches may retain Word’s output. Larger images can increase the PDF size.
- For protected documents, use Word’s own PDF export.

## Privacy and removal

Document processing is local. The plugin uses temporary files during export and leaves the Word document unchanged. If you choose a synced folder, your usual sync settings still apply.

If the tab is missing, restart Word and check **File → Options → Add-ins → Manage COM Add-ins**. You can also uninstall **FullRes PDF Plugin for Word** from **Installed apps** in Windows Settings.

## Verify a download

The original Windows MSI is unchanged. An independent [GitHub Actions signature](https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/actions/runs/53188482927) covers the check against the release digest. Each Mac package has a build attestation. GitHub CLI can verify them using the downloaded file.

```sh
gh attestation verify FullResPDF-Plugin-for-Word-x64.msi --repo Perfactiona/FullRes-PDF-Plugin-for-Word --predicate-type https://github.com/Perfactiona/FullRes-PDF-Plugin-for-Word/release-verification/v1
gh attestation verify FullResPDF-Plugin-for-Word-macOS-arm64.zip --repo Perfactiona/FullRes-PDF-Plugin-for-Word
```

For Intel Macs, use the filename ending in `x86_64.zip`. These checks verify the release files independently of Windows publisher trust and Apple notarization.

[Build from source and run the release checks](BUILD.md)

## License

The project’s own code is available under the [MIT License](LICENSE). Bundled third-party components retain their respective licenses. The [code signing policy](CODE_SIGNING.md) lists the release approver and the current status of each platform.
