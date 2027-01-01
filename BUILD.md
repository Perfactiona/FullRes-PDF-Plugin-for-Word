# FullRes PDF Plugin for Word

For the Mac app and Word service, see [Build on macOS](macos/README.md#build-from-source). The instructions below cover the per-user Windows x64 Word COM add-in. The installed offline package needs desktop Word and .NET Framework 4.8 on the target PC. The MSI is built for the current Windows account.

To reproduce the original Windows release, check out tag `v1.1.0` before building. The macOS preview extends the shared image processor. The released Windows MSI remains unchanged.

## Build

Extract to a clean local directory. Use a development machine with Windows, Visual Studio 2022, the .NET Framework build tools, Office PIAs and a Python 3 interpreter. In a terminal in this directory, run `python build.py`. The first build fetches the pinned runtime and build tool archives, verifies hashes and builds the DLL and an MSI using WiX 3.14.1. Change the VSROOT, MSO_PIA or EXT_PIA environment variables if your installation paths differ from the defaults. The output is `FullResPDF-Plugin-for-Word-x64.msi`. Building does not install the product. The MSI is not digitally signed.

## Components

* FullRes.cs implements the Word ribbon, the export window and the local process that runs the worker. The document is exported through desktop Word as a document without markup. A saved local DOCX supplies the images directly. Otherwise Word supplies the current in-memory Flat OPC XML.
* Language.cs handles English and Simplified Chinese. The default is English. A language switch stores `en` or `zh-CN` in the `Language` value under `HKCU\Software\FullResWord\Preferences`. The ribbon requests fresh labels, and the worker receives the locale through its process environment.
* engine.py matches raster objects by aspect ratio and visual content, with a second comparison at a larger size. It leaves ambiguous matches and unsupported objects unchanged. Replacements use lossless RGB and are checked by pixel digest. The validation checks page streams, bookmarks and links against the Word PDF. It does not recover detail discarded before the image was embedded in Word.
* setupbuild.py writes the MSI definition. It registers WordFullRes.Connect for the current Windows user. No template, macro or Trust Center setting is modified. Remove.cs shows a separate confirmation window and waits for Word to exit before invoking Windows Installer for this build’s fixed product code. Clicking Cancel or closing that window stops the request. It cannot remove a different release.
* The runtime packages and their hashes are listed in packages.json. Licences are included in the installed package. The WiX toolset is used at build time only.

## Verifiable Windows builds

Run [Build and verify the Windows MSI](.github/workflows/windows.yml) from the GitHub Actions tab on the source revision being reviewed. The job verifies a pinned compile-time Office reference, builds the MSI and runs the bundled worker tests and package checks. The Office and Visual Studio reference DLLs are excluded from the installer. The workflow produces an unsigned review artifact. It cannot issue a signature or publish a release.

The next Windows build uses version 1.1.1 so its installer is distinct from the published 1.1.0 build. The plugin and uninstaller carry the same product name and version. The Word add-in keeps its existing COM assembly identity. The Windows and macOS packaging scripts include the project's [MIT License](LICENSE) alongside the notices for bundled components.

## Tests

After building, run the checks with the embedded runtime from the repository root in PowerShell.

```powershell
.\runtime\python.exe -I -B .\tests\test_engine.py
```

These tests use synthetic inputs. They require no Word documents or local credentials.

## Desktop release checks

1. Close Word, install the MSI and open a disposable document. A fresh user should see **FullRes PDF** next to Home.
2. Choose **简体中文**, verify the ribbon, help, save dialog and uninstall confirmation, and cancel the uninstall. Reopen Word. Check that the language is still Chinese. Switch back to English and repeat.
3. Use **Export PDF** in both languages. Check that the completion window has only the file name, size, folder and three action buttons. Compare the page count, links and embedded rasters externally.
4. Make an edit without saving, export again and verify the new PDF has the change and the first file is intact. Check **Save As…** with a custom destination.

Only track source, documentation, tests and the two ribbon captures. Keep document inputs and local export files out of version control.
