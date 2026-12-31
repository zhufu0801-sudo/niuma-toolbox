// 看屏幕上的字、点字。用法：ui ocr 图.png ｜ ui find 图.png 正则（打印中心坐标）｜ ui click x y ｜ ui dclick x y
import Foundation
import Vision
import AppKit
struct Line { let t: String; let x: Double; let y: Double; let w: Double; let h: Double }
func read(_ path: String) -> [Line] {
  guard let img = NSImage(contentsOfFile: path), let cg = img.cgImage(forProposedRect: nil, context: nil, hints: nil) else { return [] }
  let r = VNRecognizeTextRequest(); r.recognitionLevel = .accurate; r.recognitionLanguages = ProcessInfo.processInfo.environment["WL"] == "ja" ? ["ja-JP", "en-US"] : ["zh-Hans", "ja-JP", "en-US"]; r.usesLanguageCorrection = false
  try? VNImageRequestHandler(cgImage: cg, options: [:]).perform([r])
  let W = Double(cg.width), H = Double(cg.height), S = Double(NSScreen.main?.frame.width ?? CGFloat(W)) / W
  return (r.results ?? []).compactMap { o in guard let c = o.topCandidates(1).first else { return nil }; let b = o.boundingBox
    return Line(t: c.string, x: Double(b.midX) * W * S, y: (1 - Double(b.midY)) * H * S, w: Double(b.width) * W * S, h: Double(b.height) * H * S) }
}
func click(_ x: Double, _ y: Double, _ n: Int) {
  let p = CGPoint(x: x, y: y)
  CGEvent(mouseEventSource: nil, mouseType: .mouseMoved, mouseCursorPosition: p, mouseButton: .left)?.post(tap: .cghidEventTap); usleep(200_000)
  for i in 1...n { for t in [CGEventType.leftMouseDown, .leftMouseUp] { let e = CGEvent(mouseEventSource: nil, mouseType: t, mouseCursorPosition: p, mouseButton: .left); e?.setIntegerValueField(.mouseEventClickState, value: Int64(i)); e?.post(tap: .cghidEventTap); usleep(90_000) } }
}
let a = CommandLine.arguments
switch a.count > 1 ? a[1] : "" {
case "ocr": for l in read(a[2]) { print("\(Int(l.x)),\(Int(l.y)) \(l.t)") }
case "find":
  let re = try! NSRegularExpression(pattern: a[3])
  for l in read(a[2]) where re.firstMatch(in: l.t, range: NSRange(l.t.startIndex..., in: l.t)) != nil { print("\(Int(l.x)) \(Int(l.y)) \(l.t)") }
case "dialog": // 找到单独的 OK／确定，打印它的坐标和上方那段话；只看见取消就请按回车；选文件夹的窗口打印 PANEL
  let ls = read(a[2]); let one = { (l: Line) -> String in l.t.trimmingCharacters(in: .whitespaces) }
  if ls.contains(where: { ["New Folder", "新建文件夹", "新規フォルダ", "新规フォルダ"].contains(one($0)) }) {
    if let b = ls.filter({ ["Open", "Choose", "Select", "打开", "选取", "选择", "開く", "選択"].contains(one($0)) }).max(by: { $0.y < $1.y }) { print("PANEL \(Int(b.x)) \(Int(b.y))") } else { print("PANEL") }
    exit(0) }
  if let f = ls.first(where: { ["File name", "文件名", "文件名称", "ファイル名"].contains(one($0).trimmingCharacters(in: CharacterSet(charactersIn: ":： "))) }), ls.contains(where: { one($0).hasPrefix("File type") || one($0).hasPrefix("文件类型") || one($0).hasPrefix("ファイルの種類") || one($0).hasPrefix("ファイル形式") || one($0).hasPrefix("ファイルタイプ") }) {
    let rows = ls.filter { $0.y < f.y - 20 && $0.y > f.y - 420 && $0.x > f.x - 60 && $0.x < f.x + 330 && $0.t.range(of: "\\.(docx|xlsx|pptx)", options: .regularExpression) != nil }
    if let r = rows.first(where: { $0.t.contains("pick") }) ?? rows.min(by: { $0.y < $1.y }) { print("FILE \(Int(r.x)) \(Int(r.y))") } else { print("FILE") }; exit(0) }
  if ls.contains(where: { ["Cancel", "取消", "キャンセル"].contains(one($0)) }) && !ls.contains(where: { ["OK", "oK", "0K", "Ok", "ok", "确定", "はい"].contains(one($0)) }) { print("RETURN " + ls.filter { $0.t.count > 8 }.map { $0.t }.joined(separator: " ")); exit(0) }
  if let ok = ls.first(where: { ["OK", "oK", "0K", "Ok", "ok", "确定", "はい"].contains($0.t.trimmingCharacters(in: .whitespaces)) }) {
    let t = ls.filter { $0.y < ok.y - 8 && $0.y > ok.y - 190 && abs($0.x - (ok.x - 90)) < 230 }.sorted { $0.y < $1.y }.map { $0.t }.joined(separator: " ")
    print("\(Int(ok.x)) \(Int(ok.y)) \(t)") }
case "key": // 按一个键：36 回车、53 退出
  for d in [true, false] { CGEvent(keyboardEventSource: nil, virtualKey: CGKeyCode(Int(a[2])!), keyDown: d)?.post(tap: .cghidEventTap); usleep(60_000) }
case "click": click(Double(a[2])!, Double(a[3])!, 1)
case "dclick": click(Double(a[2])!, Double(a[3])!, 2)
default: print("?")
}
