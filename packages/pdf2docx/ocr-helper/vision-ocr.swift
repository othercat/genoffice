/**
 * macOS Vision OCR helper for pdf2docx (see src/ocr.ts).
 *
 * Reads a PNG from stdin, writes recognized lines as JSON to stdout:
 *   {"paper":0.93,"lines":[{"t":"text","c":0.83,"b":[x0,y0,x1,y1],"chars":[{"t":"字","b":[...]}]}]}
 * "paper" is the near-white pixel share (photo-vs-document signal).
 * Boxes are normalized 0–1, origin bottom-left, y up (Vision's native space,
 * which matches PDF page space directly).
 *
 * argv[1] (optional): comma-separated recognition language hints, e.g.
 * "zh-Hans,en-US". Without it Vision auto-detects the language.
 *
 * Build: swiftc -O vision-ocr.swift -o vision-ocr
 *
 * Caveat learned the hard way: Vision silently returns ZERO results for
 * transparent-background bitmaps (text lives in the alpha channel, RGB is
 * black-on-black). PDFium page renders are white-backed, so the pipeline is
 * safe; standalone callers must flatten alpha first.
 */
import AppKit
import Foundation
import Vision
import CoreML

let stdinData = FileHandle.standardInput.readDataToEndOfFile()
let tileMode = CommandLine.arguments.dropFirst(2).first == "--tiles"
let pageMode = tileMode || CommandLine.arguments.dropFirst(2).first == "--page"
func decodePage(_ data: Data) -> CGImage? {
    guard let source = CGImageSourceCreateWithData(data as CFData, nil),
          let type = CGImageSourceGetType(source) as String?,
          ["public.png", "public.jpeg"].contains(type),
          let properties = CGImageSourceCopyPropertiesAtIndex(source, 0, nil) as? [CFString: Any],
          let w = properties[kCGImagePropertyPixelWidth] as? Int,
          let h = properties[kCGImagePropertyPixelHeight] as? Int,
          w > 0, h > 0, w <= 40_000_000 / h,
          let image = CGImageSourceCreateThumbnailAtIndex(source, 0, [
              kCGImageSourceCreateThumbnailFromImageAlways: true,
              kCGImageSourceCreateThumbnailWithTransform: true,
              kCGImageSourceThumbnailMaxPixelSize: tileMode ? 4200 : 2400
          ] as CFDictionary),
          let ctx = CGContext(data: nil, width: image.width, height: image.height, bitsPerComponent: 8,
                              bytesPerRow: 0, space: CGColorSpaceCreateDeviceRGB(),
                              bitmapInfo: CGImageAlphaInfo.noneSkipLast.rawValue) else { return nil }
    let rect = CGRect(x: 0, y: 0, width: image.width, height: image.height)
    ctx.setFillColor(CGColor(gray: 1, alpha: 1))
    ctx.fill(rect)
    ctx.draw(image, in: rect)
    return ctx.makeImage()
}
guard let cg = pageMode ? decodePage(stdinData) :
    NSImage(data: stdinData)?.cgImage(forProposedRect: nil, context: nil, hints: nil) else {
    FileHandle.standardError.write("cannot decode input image\n".data(using: .utf8)!)
    exit(2)
}

let request = VNRecognizeTextRequest()
request.recognitionLevel = .accurate
// The default revision can fail during E5RT model initialization even
// on CPU. Pin the Chinese/English page reader independently of PDF OCR.
if pageMode {
    if VNRecognizeTextRequest.supportedRevisions.contains(2) {
        request.revision = 2
    }
    if #available(macOS 14.0, *) {
        for (stage, devices) in try request.supportedComputeStageDevices {
            if let cpu = devices.first(where: {
                if case .cpu = $0 { return true }
                return false
            }) {
                request.setComputeDevice(cpu, for: stage)
            }
        }
    } else {
        request.usesCPUOnly = true
    }
}
request.usesLanguageCorrection = true
if #available(macOS 13.0, *) {
    request.automaticallyDetectsLanguage = !pageMode
}
if CommandLine.arguments.count > 1, !CommandLine.arguments[1].isEmpty {
    request.recognitionLanguages = CommandLine.arguments[1].split(separator: ",").map(String.init)
}

// Tile coordinates refer to the EXIF-normalized image, with top-left origin.
if tileMode {
    request.usesLanguageCorrection = false
    var candidates: [[String: Any]] = []
    let w = CGFloat(cg.width), h = CGFloat(cg.height)
    for row in 0..<2 {
        for col in 0..<2 {
            let box = CGRect(x: CGFloat(col)*0.42*w, y: CGFloat(row)*0.42*h,
                             width: 0.58*w, height: 0.58*h).integral
                .intersection(CGRect(x: 0, y: 0, width: w, height: h))
            guard let crop = cg.cropping(to: box) else { exit(2) }
            for (index, direction) in [CGImagePropertyOrientation.up, .right, .down, .left].enumerated() {
                do {
                    try VNImageRequestHandler(cgImage: crop, orientation: direction, options: [:]).perform([request])
                } catch { exit(3) }
                for observation in request.results ?? [] {
                    guard let hit = observation.topCandidates(1).first, !hit.string.isEmpty else { continue }
                    let b = observation.boundingBox
                    let x = b.minX, y = 1-b.maxY, a = b.width, d = b.height
                    let local = [CGRect(x:x,y:y,width:a,height:d),
                                 CGRect(x:y,y:1-x-a,width:d,height:a),
                                 CGRect(x:1-x-a,y:1-y-d,width:a,height:d),
                                 CGRect(x:1-y-d,y:x,width:d,height:a)][index]
                    let bounds = [(box.minX+box.width*local.minX)/w, (box.minY+box.height*local.minY)/h,
                                  (box.minX+box.width*local.maxX)/w, (box.minY+box.height*local.maxY)/h]
                    candidates.append(["t":hit.string, "c":hit.confidence, "b":bounds.map { min(1,max(0,$0)) },
                                       "tile":row*2+col+1, "rotation":index*90])
                    if candidates.count > 4096 { exit(3) }
                }
            }
        }
    }
    FileHandle.standardOutput.write(try JSONSerialization.data(withJSONObject:["lines":candidates]))
    exit(0)
}

let handler = VNImageRequestHandler(cgImage: cg, options: [:])
var rotation = 0
do {
    try handler.perform([request])
    // A sideways scan without EXIF orientation can have no upright detections.
    if pageMode && max(cg.width, cg.height) >= 600 {
        for orientation: CGImagePropertyOrientation in [.right, .left, .down] {
            if !(request.results ?? []).isEmpty { break }
            rotation = orientation == .right ? 90 : orientation == .left ? 270 : 180
            try VNImageRequestHandler(cgImage: cg, orientation: orientation, options: [:]).perform([request])
        }
    }
} catch {
    FileHandle.standardError.write("recognition failed: \(error)\n".data(using: .utf8)!)
    exit(3)
}

/// paper-tone share: fraction of sampled pixels whose min channel reads as
/// near-white paper. Document scans are paper-dominated; photos are not —
/// the TS policy layer uses this to keep photos as images.
func paperShare(_ cg: CGImage) -> Double {
    let w = cg.width, h = cg.height
    guard w > 0, h > 0,
          let ctx = CGContext(data: nil, width: w, height: h, bitsPerComponent: 8,
                              bytesPerRow: w * 4, space: CGColorSpaceCreateDeviceRGB(),
                              bitmapInfo: CGImageAlphaInfo.noneSkipLast.rawValue) else { return 1 }
    // white-fill first: transparent sources must read as paper, not black
    ctx.setFillColor(CGColor(red: 1, green: 1, blue: 1, alpha: 1))
    ctx.fill(CGRect(x: 0, y: 0, width: w, height: h))
    ctx.draw(cg, in: CGRect(x: 0, y: 0, width: w, height: h))
    guard let data = ctx.data else { return 1 }
    let px = data.bindMemory(to: UInt8.self, capacity: w * h * 4)
    let stride = max(1, (w * h) / 200_000)
    var paper = 0, total = 0
    var i = 0
    while i < w * h {
        let o = i * 4
        if min(px[o], min(px[o + 1], px[o + 2])) >= 200 { paper += 1 }
        total += 1
        i += stride
    }
    return total > 0 ? Double(paper) / Double(total) : 1
}

func rect(_ b: CGRect) -> [Double] {
    [Double(b.minX), Double(b.minY), Double(b.maxX), Double(b.maxY)]
}

var lines: [[String: Any]] = []
for obs in request.results ?? [] {
    guard let cand = obs.topCandidates(1).first, !cand.string.isEmpty else { continue }
    if pageMode {
        lines.append(["t": cand.string, "c": Double(cand.confidence)])
        continue
    }
    var chars: [[String: Any]] = []
    let s = cand.string
    var idx = s.startIndex
    while idx < s.endIndex {
        let next = s.index(after: idx)
        if let charBox = try? cand.boundingBox(for: idx ..< next)?.boundingBox {
            chars.append(["t": String(s[idx ..< next]), "b": rect(charBox)])
        } else {
            chars.append(["t": String(s[idx ..< next]), "b": [0.0, 0.0, 0.0, 0.0]])
        }
        idx = next
    }
    lines.append([
        "t": s,
        "c": Double(cand.confidence),
        "b": rect(obs.boundingBox),
        "chars": chars,
    ])
}

var result: [String: Any] = [
    "lines": lines,
    "paper": pageMode ? 1 : paperShare(cg),
]
if pageMode { result["rotation"] = rotation }
let out = try JSONSerialization.data(withJSONObject: result)
FileHandle.standardOutput.write(out)
