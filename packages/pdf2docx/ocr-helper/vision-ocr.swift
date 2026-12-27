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
let reviewMode = CommandLine.arguments.dropFirst(2).first == "--review"
let tileMode = reviewMode || CommandLine.arguments.dropFirst(2).first == "--tiles"
let pageMode = tileMode || ["--page", "--preview"].contains(CommandLine.arguments.dropFirst(2).first ?? "")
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
    var boxes: [CGRect] = []
    let roi = CommandLine.arguments.count == 4
    if roi {
        let v = CommandLine.arguments[3].split(separator:",").compactMap { Double($0) }
        guard v.count == 4, v.allSatisfy({ $0 >= 0 && $0 <= 1 }), v[2]>v[0], v[3]>v[1] else { exit(2) }
        boxes.append(CGRect(x:v[0]*w,y:v[1]*h,width:(v[2]-v[0])*w,height:(v[3]-v[1])*h))
    } else {
        for row in 0..<2 {
            for col in 0..<2 {
                boxes.append(CGRect(x: CGFloat(col)*0.42*w, y: CGFloat(row)*0.42*h,
                                    width: 0.58*w, height: 0.58*h))
            }
        }
    }
    if reviewMode && !roi { boxes.append(CGRect(x:0,y:0,width:w,height:h)) }
    for (tile, rect) in boxes.enumerated() {
            let box = rect.integral.intersection(CGRect(x:0,y:0,width:w,height:h))
            guard var crop = cg.cropping(to: box) else { exit(2) }
            if roi && max(crop.width,crop.height) < 1200 {
                let scale = min(4,2400/max(crop.width,crop.height))
                guard let context = CGContext(data:nil,width:crop.width*scale,height:crop.height*scale,
                    bitsPerComponent:8,bytesPerRow:0,space:CGColorSpaceCreateDeviceGray(),bitmapInfo:0) else { exit(2) }
                context.interpolationQuality = .high
                context.draw(crop,in:CGRect(x:0,y:0,width:context.width,height:context.height))
                guard let enhanced = context.makeImage() else { exit(2) }
                crop = enhanced
            }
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
                                       "tile":tile+1, "rotation":index*90])
                    if candidates.count > 4096 { exit(3) }
                }
            }
    }
    FileHandle.standardOutput.write(try JSONSerialization.data(withJSONObject:["lines":candidates,"revision":request.revision,"width":cg.width,"height":cg.height,"region":roi]))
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
// Re-encode pixels only, dropping original metadata. The caller opts in explicitly.
if CommandLine.arguments.dropFirst(2).first == "--preview" {
    let detector = VNDetectTextRectanglesRequest()
    detector.reportCharacterBoxes = true
    try VNImageRequestHandler(cgImage: cg, options: [:]).perform([detector])
    let regions = (detector.results ?? []).map { $0.characterBoxes?.count ?? 0 }
    // Test a bounded number of padded regions independently of whole-page OCR.
    var crops: [[String:Any]] = []
    let size = CGRect(x:0,y:0,width:cg.width,height:cg.height)
    request.usesLanguageCorrection = false
    for obs in (detector.results ?? []).prefix(6) {
        let b = obs.boundingBox
        let box = CGRect(x:b.minX*size.width, y:(1-b.maxY)*size.height,
                         width:b.width*size.width, height:b.height*size.height)
            .insetBy(dx:-8,dy:-8).integral.intersection(size)
        guard let crop = cg.cropping(to: box) else { continue }
        let factor = min(3, 1200/CGFloat(max(crop.width,crop.height)))
        let cw = max(1,Int(CGFloat(crop.width)*factor)), ch = max(1,Int(CGFloat(crop.height)*factor))
        guard let gray = CGContext(data:nil,width:cw,height:ch,bitsPerComponent:8,bytesPerRow:0,
                                   space:CGColorSpaceCreateDeviceGray(),bitmapInfo:CGImageAlphaInfo.none.rawValue)
        else { exit(2) }
        gray.interpolationQuality = .high
        gray.draw(crop,in:CGRect(x:0,y:0,width:cw,height:ch))
        guard let scaled = gray.makeImage() else { exit(2) }
        for (idx, direction) in [CGImagePropertyOrientation.up,.right,.down,.left].enumerated() {
            try VNImageRequestHandler(cgImage:scaled,orientation:direction,options:[:]).perform([request])
            for hit in request.results ?? [] {
                guard let candidate = hit.topCandidates(1).first else { continue }
                crops.append(["text":candidate.string,"confidence":candidate.confidence,
                              "rotation":idx*90,"bounds":[b.minX,1-b.maxY,b.maxX,1-b.minY]])
                if crops.count > 512 { exit(3) }
            }
        }
    }
    result["regionLines"] = crops
    let scale = min(1, 768 / CGFloat(max(cg.width, cg.height)))
    let w = max(1, Int(CGFloat(cg.width)*scale)), h = max(1, Int(CGFloat(cg.height)*scale))
    guard let ctx = CGContext(data:nil, width:w, height:h, bitsPerComponent:8, bytesPerRow:0,
                              space:CGColorSpaceCreateDeviceRGB(), bitmapInfo:CGImageAlphaInfo.noneSkipLast.rawValue)
    else { exit(2) }
    ctx.interpolationQuality = .high
    ctx.draw(cg, in:CGRect(x:0,y:0,width:w,height:h))
    guard let thumb = ctx.makeImage(),
          let jpeg = NSBitmapImageRep(cgImage:thumb).representation(using:.jpeg, properties:[.compressionFactor:0.78])
    else { exit(2) }
    result["jpeg"] = jpeg.base64EncodedString()
    result["regions"] = regions.count
    result["multiCharacterRegions"] = regions.filter { $0 >= 4 }.count
}
let out = try JSONSerialization.data(withJSONObject: result)
FileHandle.standardOutput.write(out)
