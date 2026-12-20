import AppKit
import Quartz
import WebKit

// The extension has no network, file-writing, process-launching or IPC bridge.
// Only the file explicitly handed to Quick Look is copied into the page.
final class Preview: NSViewController, QLPreviewingController, WKNavigationDelegate {
    private var web: WKWebView!
    private var pending: ((Error?) -> Void)?
    private var bytes: Data?
    private var navigation: WKNavigation?

    override func loadView() {
        let config = WKWebViewConfiguration()
        config.websiteDataStore = .nonPersistent()
        web = WKWebView(frame: NSRect(x: 0, y: 0, width: 840, height: 850), configuration: config)
        web.navigationDelegate = self
        view = web
        preferredContentSize = view.frame.size
    }

    func preparePreviewOfFile(at url: URL, completionHandler handler: @escaping (Error?) -> Void) {
        _ = view
        finish(CocoaError(.userCancelled))
        pending = handler
        do {
            guard url.isFileURL, url.pathExtension.lowercased() == "docx",
                  let html = Bundle(for: Preview.self).url(forResource: "index", withExtension: "html")
                else { throw CocoaError(.fileReadUnsupportedScheme) }
            let file = try FileHandle(forReadingFrom: url)
            defer { try? file.close() }
            let limit = 48 * 1024 * 1024
            guard let data = try file.read(upToCount: limit + 1), data.count <= limit
                else { throw CocoaError(.fileReadTooLarge) }
            bytes = data
            navigation = web.loadFileURL(html, allowingReadAccessTo: html.deletingLastPathComponent())
        } catch { finish(error) }
    }

    private func finish(_ error: Error?) {
        let handler = pending
        pending = nil
        bytes = nil
        navigation = nil
        handler?(error)
    }

    func webView(_ webView: WKWebView, didFinish nav: WKNavigation!) {
        guard nav === navigation, let data = bytes else { return }
        bytes = nil
        webView.callAsyncJavaScript("await window.previewDocx(encoded)", arguments: [
            "encoded": data.base64EncodedString()
        ], in: nil, in: .page) { [weak self] result in
            guard let self, self.navigation === nav else { return }
            switch result {
            case .success: self.finish(nil)
            case .failure(let error): self.finish(error)
            }
        }
    }

    func webView(_ webView: WKWebView, didFail nav: WKNavigation!, withError error: Error) {
        if nav === navigation { finish(error) }
    }

    func webView(_ webView: WKWebView, didFailProvisionalNavigation nav: WKNavigation!, withError error: Error) {
        if nav === navigation { finish(error) }
    }

    func webViewWebContentProcessDidTerminate(_ webView: WKWebView) {
        finish(CocoaError(.fileReadUnknown))
    }
}
