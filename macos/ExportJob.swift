import Foundation

struct ExportFailure: LocalizedError {
    let message: String
    var errorDescription: String? { message }
    init(_ text: String) { message = text }
}

struct ExportJob {
    let zh: Bool
    let resources: URL
    private let fm = FileManager.default
    func t(_ en: String, _ cn: String) -> String { zh ? cn : en }

    private struct WordReply: Decodable { let source: String }
    private struct Result: Decodable { let Bytes: Int?; let Error: String }

    private func word(_ arguments: [String]) throws -> String {
        let p = Process()
        let pipe = Pipe()
        p.executableURL = URL(fileURLWithPath: "/usr/bin/osascript")
        p.arguments = ["-l", "JavaScript", resources.appendingPathComponent("Word.js").path] + arguments
        p.standardOutput = pipe
        p.standardError = pipe
        try p.run()
        let bytes = pipe.fileHandleForReading.readDataToEndOfFile()
        p.waitUntilExit()
        if p.terminationStatus == 0, let value = try? JSONDecoder().decode(WordReply.self, from: bytes) {
            return value.source
        }
        let error = String(decoding: bytes, as: UTF8.self)
        if error.contains("FULLRES_UNSAVED") {
            throw ExportFailure(t("Save your changes in Word first, then export again.", "请先在 Word 中保存修改，再重新导出。"))
        }
        if error.contains("FULLRES_CHANGED") {
            throw ExportFailure(t("The active document changed. Check it in Word and try again.", "当前文档已改变。请在 Word 中确认文档后重试。"))
        }
        if error.contains("FULLRES_NO_DOC") || error.contains("FULLRES_LOCAL") {
            throw localDocumentError
        }
        if error.contains("-1743") {
            throw ExportFailure(t("Allow FullRes PDF to control Word in System Settings → Privacy & Security → Automation, or choose a DOCX and PDF manually.", "请在系统设置 → 隐私与安全性 → 自动化中允许本应用控制 Word，或手动选择 DOCX 和 PDF。"))
        }
        throw ExportFailure(t("Word could not export this document. Save it as a PDF in Word, then choose the DOCX and PDF together.", "Word 未能自动导出。请在 Word 中另存为 PDF，再手动选择 DOCX 和 PDF。"))
    }

    private var localDocumentError: ExportFailure {
        ExportFailure(t("Open a saved, local .docx file in Microsoft Word.", "请在 Microsoft Word 中打开已保存的本地 .docx 文档。"))
    }

    func inspect() throws -> (URL, String) {
        let name = try word(["inspect"])
        var source: URL?
        if name.hasPrefix("/") { source = URL(fileURLWithPath: name) }
        else if name.hasPrefix("file://") { source = URL(string: name) }
        else if name.contains(":") {
            // Some Word builds return a colon-separated path starting with the volume name.
            let components = name.split(separator: ":", omittingEmptySubsequences: false)
            let volumes = fm.mountedVolumeURLs(includingResourceValuesForKeys: [.volumeNameKey], options: []) ?? []
            if let volume = volumes.first(where: {
                let values = try? $0.resourceValues(forKeys: [.volumeNameKey])
                return values?.volumeName == components.first.map(String.init)
            }) {
                source = components.dropFirst().reduce(volume) { url, item in
                    url.appendingPathComponent(String(item).replacingOccurrences(of: "/", with: ":"))
                }
            }
        }
        guard let url = source, url.isFileURL, url.pathExtension.lowercased() == "docx",
              fm.isReadableFile(atPath: url.path) else { throw localDocumentError }
        return (url, name)
    }

    static func available(_ url: URL) -> URL {
        var candidate = url
        var i = 2
        while FileManager.default.fileExists(atPath: candidate.path) {
            candidate = url.deletingLastPathComponent()
                .appendingPathComponent(url.deletingPathExtension().lastPathComponent + "_\(i).pdf")
            i += 1
        }
        return candidate
    }

    static func suggested(_ doc: URL) -> URL {
        available(doc.deletingLastPathComponent()
            .appendingPathComponent(doc.deletingPathExtension().lastPathComponent + "_FullRes.pdf"))
    }

    func export(source: URL, wordName: String?, pdf: URL?, target: URL) throws -> URL {
        guard source.pathExtension.lowercased() == "docx", source.isFileURL,
              target.pathExtension.lowercased() == "pdf", target.isFileURL,
              !fm.fileExists(atPath: target.path) else {
            throw ExportFailure(t("Choose a new PDF file name.", "请使用新的 PDF 文件名。"))
        }
        let work = fm.temporaryDirectory.appendingPathComponent("FullRes-" + UUID().uuidString, isDirectory: true)
        try fm.createDirectory(at: work, withIntermediateDirectories: false, attributes: [.posixPermissions: 0o700])
        defer { try? fm.removeItem(at: work) }
        let snapshot = work.appendingPathComponent("snapshot.docx")
        let original = work.appendingPathComponent("word.pdf")
        // Copy bytes even when the selected file is a symbolic link.
        try Data(contentsOf: source, options: .mappedIfSafe).write(to: snapshot, options: .withoutOverwriting)
        if let existing = pdf {
            try Data(contentsOf: existing, options: .mappedIfSafe).write(to: original, options: .withoutOverwriting)
        } else if let name = wordName {
            let reply = try word(["export", name, original.path])
            guard reply == name, fm.contentsEqual(atPath: source.path, andPath: snapshot.path) else {
                throw ExportFailure(t("The source changed during export. Save it and try again.", "导出时文档发生变化，请保存后重试。"))
            }
        } else { throw localDocumentError }
        guard fm.isReadableFile(atPath: original.path) else {
            throw ExportFailure(t("No PDF was exported. Please choose a DOCX and a PDF manually.", "未找到导出的 PDF，请手动选择 DOCX 和 PDF。"))
        }
        let worker = Process()
        worker.executableURL = resources.appendingPathComponent("worker/FullResEngine")
        worker.currentDirectoryURL = work
        worker.environment = ["FULLRES_LANG":zh ? "zh-CN" : "en", "PATH":"/usr/bin:/bin",
                              "HOME":NSHomeDirectory(), "TMPDIR":NSTemporaryDirectory(), "LANG":"en_US.UTF-8"]
        worker.standardOutput = FileHandle.nullDevice
        worker.standardError = FileHandle.nullDevice
        try worker.run()
        worker.waitUntilExit()
        let output = work.appendingPathComponent("output.pdf")
        guard let raw = try? Data(contentsOf: work.appendingPathComponent("result.json")),
              let report = try? JSONDecoder().decode(Result.self, from: raw) else {
            throw ExportFailure(t("The PDF worker could not finish. Check the installation.", "PDF 处理程序未能完成，请检查安装。"))
        }
        guard worker.terminationStatus == 0, report.Error.isEmpty else { throw ExportFailure(report.Error) }
        let data = try Data(contentsOf: output, options: .mappedIfSafe)
        guard data.count == report.Bytes, data.starts(with: "%PDF-".utf8) else {
            throw ExportFailure(t("Could not verify the exported file.", "未能验证导出文件。"))
        }
        // A private sibling file and a hard link publish atomically without replacing
        // another export. Filesystems without hard links use an exclusive write.
        let staging = target.deletingLastPathComponent().appendingPathComponent(".fullres-\(UUID().uuidString).part")
        try data.write(to: staging, options: .withoutOverwriting)
        defer { try? fm.removeItem(at: staging) }
        do { try fm.linkItem(at: staging, to: target) }
        catch { try data.write(to: target, options: .withoutOverwriting) }
        return target
    }
}
