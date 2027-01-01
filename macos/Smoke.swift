import Foundation
import CoreGraphics
import ImageIO

@main struct Smoke {
    static func main() throws {
        let root = URL(fileURLWithPath: CommandLine.arguments[1], isDirectory: true)
        let job = ExportJob(zh: true, resources: URL(fileURLWithPath: CommandLine.arguments[2], isDirectory: true))
        let source = root.appendingPathComponent("Test 图.docx")
        let wordPDF = root.appendingPathComponent("Word export.pdf")
        let raw = CGImageSourceCreateWithURL(root.appendingPathComponent("small.png") as CFURL, nil)!
        let image = CGImageSourceCreateImageAtIndex(raw, 0, nil)!
        var rect = CGRect(x: 0, y: 0, width: 240, height: 180)
        let context = CGContext(wordPDF as CFURL, mediaBox: &rect, nil)!
        context.beginPDFPage(nil)
        context.draw(image, in: rect)
        context.setURL(URL(string:"https://example.org/")! as CFURL, for: rect)
        context.endPDFPage()
        context.closePDF()

        let first = ExportJob.suggested(source)
        try Data("kept".utf8).write(to: first, options: .withoutOverwriting)
        let target = ExportJob.suggested(source)
        precondition(target.lastPathComponent == "Test 图_FullRes_2.pdf")
        let saved = try job.export(source: source, wordName: nil, pdf: wordPDF, target: target)
        precondition(saved == target)
        let bytes = try Data(contentsOf: first)
        precondition(bytes == Data("kept".utf8))
        do {
            _ = try job.export(source: source, wordName: nil, pdf: wordPDF, target: first)
            fatalError("An existing file was replaced")
        } catch is ExportFailure { print("Verified existing-file protection") }
    }
}
