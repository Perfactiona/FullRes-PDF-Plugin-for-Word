import AppKit

let icons = URL(fileURLWithPath: CommandLine.arguments[1]).appendingPathComponent("FullRes.iconset")
try FileManager.default.createDirectory(at: icons, withIntermediateDirectories: false)
for size in [16, 32, 128, 256, 512] {
    for scale in [1, 2] {
        let px = size * scale
        let image = NSBitmapImageRep(bitmapDataPlanes: nil, pixelsWide: px, pixelsHigh: px, bitsPerSample: 8,
            samplesPerPixel: 4, hasAlpha: true, isPlanar: false, colorSpaceName: .deviceRGB, bytesPerRow: 0, bitsPerPixel: 0)!
        let g = NSGraphicsContext(bitmapImageRep: image)!
        NSGraphicsContext.saveGraphicsState()
        NSGraphicsContext.current = g
        g.cgContext.scaleBy(x: CGFloat(px)/1024, y: CGFloat(px)/1024)
        let base = NSBezierPath(roundedRect: NSRect(x: 55,y: 55,width: 914,height: 914), xRadius: 205, yRadius: 205)
        NSGradient(starting: NSColor(srgbRed: 0.08, green: 0.23, blue: 0.49, alpha: 1),
                   ending: NSColor(srgbRed: 0.17, green: 0.48, blue: 0.81, alpha: 1))!.draw(in: base, angle: 80)
        NSColor.white.setFill()
        let doc = NSBezierPath()
        doc.move(to: NSPoint(x: 264,y: 168))
        for (x,y) in [(760,168),(760,674),(578,856),(264,856)] {
            doc.line(to: NSPoint(x: CGFloat(x), y: CGFloat(y)))
        }
        doc.close()
        doc.fill()
        NSColor(srgbRed: 0.69,green: 0.82,blue: 0.96,alpha: 1).setFill()
        let fold = NSBezierPath()
        fold.move(to: NSPoint(x:578, y:856))
        fold.line(to: NSPoint(x:760, y:674))
        fold.line(to: NSPoint(x:578, y:674))
        fold.close()
        fold.fill()
        NSColor(srgbRed: 0.78, green: 0.13, blue: 0.16, alpha: 1).setFill()
        NSBezierPath(roundedRect: NSRect(x: 181,y: 287,width: 662,height: 318), xRadius: 54, yRadius: 54).fill()
        let label = NSAttributedString(string: "PDF", attributes: [.font: NSFont.systemFont(ofSize: 234, weight: .bold),
                                                                   .foregroundColor: NSColor.white])
        label.draw(at: NSPoint(x: 512 - label.size().width/2,y: 452 - label.size().height/2))
        NSGraphicsContext.restoreGraphicsState()
        let name = "icon_\(size)x\(size)" + (scale == 2 ? "@2x" : "") + ".png"
        try image.representation(using: .png, properties: [:])!.write(to: icons.appendingPathComponent(name))
    }
}
