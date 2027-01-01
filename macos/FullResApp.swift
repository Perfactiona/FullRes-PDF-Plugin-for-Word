import AppKit
import SwiftUI
import UniformTypeIdentifiers

final class Model: ObservableObject {
    @Published var zh = UserDefaults.standard.string(forKey: "Language") == "zh-CN"
    @Published var busy = false
    @Published var completed: URL?
    @Published var failure: String?
    var onClose: () -> Void = {}
    var onLanguageChange: () -> Void = {}

    func t(_ en: String, _ cn: String) -> String { zh ? cn : en }
    func switchLanguage() {
        guard !busy else { return }
        zh.toggle()
        UserDefaults.standard.set(zh ? "zh-CN" : "en", forKey: "Language")
        onLanguageChange()
    }
    func pick(_ type: String, _ message: String) -> URL? {
        let panel = NSOpenPanel()
        panel.message = message
        panel.allowsMultipleSelection = false
        panel.canChooseDirectories = false
        panel.allowedContentTypes = [UTType(filenameExtension: type) ?? .data]
        return panel.runModal() == .OK ? panel.url : nil
    }
    func destination(_ source: URL, choose: Bool) -> URL? {
        let candidate = ExportJob.suggested(source)
        if !choose { return candidate }
        let panel = NSSavePanel()
        panel.allowedContentTypes = [.pdf]
        panel.directoryURL = source.deletingLastPathComponent()
        panel.nameFieldStringValue = candidate.lastPathComponent
        panel.message = t("Existing files will be kept. A number is added if needed.", "保留已有文件，重名时自动添加序号。")
        guard panel.runModal() == .OK, let target = panel.url else { return nil }
        return ExportJob.available(target)
    }
    func start(manual: Bool = false, choose: Bool = false) {
        guard !busy, let resources = Bundle.main.resourceURL else { return }
        completed = nil
        failure = nil
        busy = true
        let job = ExportJob(zh: zh, resources: resources)
        if manual {
            guard let source = pick("docx", t("Select the saved Word document.", "选择已保存的 Word 文档。")),
                  let pdf = pick("pdf", t("Select the PDF exported from this exact document.", "选择同一份文档从 Word 导出的 PDF。")) else {
                busy = false
                return
            }
            run(job, source: source, name: nil, pdf: pdf, choose: true)
        } else {
            DispatchQueue.global(qos: .userInitiated).async {
                do {
                    let (source, name) = try job.inspect()
                    DispatchQueue.main.async { self.run(job, source: source, name: name, pdf: nil, choose: choose) }
                } catch { self.fail(error) }
            }
        }
    }
    private func fail(_ error: Error) {
        DispatchQueue.main.async {
            self.busy = false
            self.failure = error.localizedDescription
        }
    }
    private func run(_ job: ExportJob, source: URL, name: String?, pdf: URL?, choose: Bool) {
        guard let target = destination(source, choose: choose) else { busy = false; return }
        DispatchQueue.global(qos: .userInitiated).async {
            do {
                let file = try job.export(source: source, wordName: name, pdf: pdf, target: target)
                DispatchQueue.main.async {
                    self.busy = false
                    self.completed = file
                }
            } catch { self.fail(error) }
        }
    }
}

struct Panel: View {
    @ObservedObject var state: Model
    func t(_ en: String, _ cn: String) -> String { state.t(en, cn) }

    private func field(_ label: String, _ value: String) -> some View {
        HStack(alignment: .firstTextBaseline, spacing: 12) {
            Text(label).foregroundStyle(.secondary).frame(width: 75, alignment: .leading)
            Text(value).textSelection(.enabled).fixedSize(horizontal: false, vertical: true)
        }
    }
    @ViewBuilder private func result(_ file: URL) -> some View {
        let size = (try? file.resourceValues(forKeys: [.fileSizeKey]).fileSize) ?? 0
        Label(t("PDF exported", "PDF 已导出"), systemImage: "checkmark.circle.fill")
            .font(.title2.bold()).foregroundStyle(.primary).symbolRenderingMode(.multicolor)
        field(t("File name", "文件名"), file.lastPathComponent)
        field(t("Size", "大小"), ByteCountFormatter.string(fromByteCount: Int64(size), countStyle: .file))
        field(t("Folder", "保存位置"), file.deletingLastPathComponent().path)
        Divider()
        HStack {
            Button(t("Open folder", "打开文件夹")) { NSWorkspace.shared.activateFileViewerSelecting([file]) }
            Spacer()
            Button(t("Open PDF", "打开 PDF")) { _ = NSWorkspace.shared.open(file) }
            Button(t("Done", "完成")) { state.onClose() }.keyboardShortcut(.defaultAction)
        }
    }
    var body: some View {
        VStack(alignment: .leading, spacing: 16) {
            if let url = state.completed {
                result(url)
            } else {
                HStack {
                    Image(nsImage: NSApp.applicationIconImage).resizable().frame(width: 48, height: 48)
                    VStack(alignment: .leading, spacing: 3) {
                        Text(t("FullRes PDF", "原图 PDF")).font(.title.bold())
                        Text("Microsoft Word · macOS").font(.subheadline).foregroundStyle(.secondary)
                    }
                    Spacer()
                    Button(t("简体中文", "English")) { state.switchLanguage() }.disabled(state.busy)
                }
                Divider()
                if state.busy {
                    HStack(spacing: 12) {
                        ProgressView().controlSize(.small)
                        Text(t("Exporting PDF…", "正在导出 PDF…"))
                    }.frame(height: 90)
                } else {
                    if let error = state.failure {
                        Text(error).foregroundStyle(.red).textSelection(.enabled).fixedSize(horizontal: false, vertical: true)
                    }
                    Text(t("Save the active DOCX in Word. Export a PDF beside it with matching images at their original resolution.", "请先在 Word 中保存当前 DOCX。导出的 PDF 会保存在文档旁，匹配的图片将恢复原始分辨率。"))
                        .fixedSize(horizontal: false, vertical: true)
                    HStack {
                        Button(t("Choose DOCX and PDF…", "选择 DOCX 和 PDF…")) { state.start(manual: true) }
                        Spacer()
                        Button(t("Save As…", "另存为…")) { state.start(choose: true) }
                        Button(t("Export PDF", "导出 PDF")) { state.start() }.keyboardShortcut(.defaultAction)
                    }
                    Text(t("Already exported from Word? Choose the matching DOCX and PDF. Both files stay unchanged.", "如果已有 Word 导出的 PDF，请选择对应的 DOCX 和 PDF。两个原文件都会保留。"))
                        .font(.callout).foregroundStyle(.secondary).fixedSize(horizontal: false, vertical: true)
                }
            }
        }.padding(24).frame(width: 520, alignment: .leading)
    }
}

final class AppDelegate: NSObject, NSApplicationDelegate, NSWindowDelegate {
    private let state = Model()
    private var window: NSWindow!
    func applicationDidFinishLaunching(_ notification: Notification) {
        let host = NSHostingController(rootView: Panel(state: state))
        host.sizingOptions = [.preferredContentSize, .intrinsicContentSize]
        window = NSWindow(contentViewController: host)
        window.styleMask = [.titled, .closable, .miniaturizable]
        window.title = "FullRes PDF Plugin for Word"
        window.isReleasedWhenClosed = false
        window.delegate = self
        state.onClose = { [weak self] in self?.window.performClose(nil) }
        state.onLanguageChange = { [weak self] in self?.menus() }
        menus()
        NSApp.servicesProvider = self
        window.center()
        show()
    }
    private func menus() {
        let bar = NSMenu()
        let app = NSMenu()
        app.addItem(withTitle: state.t("About FullRes PDF", "关于原图 PDF"), action: #selector(NSApplication.orderFrontStandardAboutPanel(_:)), keyEquivalent: "")
        app.addItem(.separator())
        app.addItem(withTitle: state.t("Quit FullRes PDF", "退出原图 PDF"), action: #selector(NSApplication.terminate(_:)), keyEquivalent: "q")
        let item = NSMenuItem()
        bar.addItem(item)
        bar.setSubmenu(app, for: item)
        let edit = NSMenu(title: state.t("Edit", "编辑"))
        for (en, cn, action, key) in [("Copy","复制","copy:","c"), ("Paste","粘贴","paste:","v"), ("Select All","全选","selectAll:","a")] {
            edit.addItem(withTitle: state.t(en,cn), action: NSSelectorFromString(action), keyEquivalent: key)
        }
        let editItem = NSMenuItem()
        bar.addItem(editItem)
        bar.setSubmenu(edit, for: editItem)
        NSApp.mainMenu = bar
    }
    private func show() {
        window?.makeKeyAndOrderFront(nil)
        NSApp.activate(ignoringOtherApps: true)
    }
    func windowShouldClose(_ sender: NSWindow) -> Bool { !state.busy }
    func applicationShouldTerminate(_ sender: NSApplication) -> NSApplication.TerminateReply {
        state.busy ? .terminateCancel : .terminateNow
    }
    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool { true }
    @objc func exportFromWord(_ board: NSPasteboard, userData: String?, error: AutoreleasingUnsafeMutablePointer<NSString?>) {
        // Return to Word before sending it any Apple events.
        DispatchQueue.main.async { self.show(); self.state.start() }
    }
}

@main struct FullResApp {
    static func main() throws {
        let application = NSApplication.shared
        let delegate = AppDelegate()
        application.delegate = delegate
        application.setActivationPolicy(.regular)
        withExtendedLifetime(delegate) { application.run() }
    }
}
