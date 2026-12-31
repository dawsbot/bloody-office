import Cocoa
import WebKit

@MainActor
final class Sheets: NSObject, NSApplicationDelegate, WKUIDelegate, WKScriptMessageHandler {
    var window: NSWindow!
    var web: WKWebView!

    func applicationDidFinishLaunching(_ notification: Notification) {
        let menu = NSMenu()
        func submenu(_ name: String) -> NSMenu {
            let item = menu.addItem(withTitle: name, action: nil, keyEquivalent: "")
            let sub = NSMenu(title: name)
            item.submenu = sub
            return sub
        }
        submenu("Sheets").addItem(withTitle: "Quit Sheets", action: #selector(NSApplication.terminate(_:)), keyEquivalent: "q")
        let file = submenu("File")
        for (title, key, id) in [("New", "n", "newBook"), ("Open…", "o", "open"), ("Save XLSX…", "s", "save"), ("Print…", "p", "print")] {
            let item = file.addItem(withTitle: title, action: #selector(command(_:)), keyEquivalent: key)
            item.representedObject = id
            item.target = self
        }
        file.addItem(withTitle: "Close", action: #selector(NSWindow.performClose(_:)), keyEquivalent: "w")
        let edit = submenu("Edit")
        for (name, key) in [("Cut","x"),("Copy","c"),("Paste","v"),("Select All","a")] {
            edit.addItem(withTitle: name, action: NSSelectorFromString(name == "Select All" ? "selectAll:" : name.lowercased()+":"), keyEquivalent: key)
        }
        NSApp.mainMenu = menu
        let config = WKWebViewConfiguration()
        config.userContentController.add(self, name: "sheets")
        let bridge = """
        window.download = (data,ext) => {
          const r=new FileReader();
          r.onload=()=>webkit.messageHandlers.sheets.postMessage([document.getElementById('title').value+'.'+ext,r.result.split(',')[1]]);
          r.readAsDataURL(new Blob([data]));
        };
        window.print=()=>webkit.messageHandlers.sheets.postMessage('print');
        """
        config.userContentController.addUserScript(WKUserScript(source: bridge, injectionTime: .atDocumentEnd, forMainFrameOnly: true))
        web = WKWebView(frame: .zero, configuration: config)
        web.uiDelegate = self
        window = NSWindow(contentRect: NSRect(x: 0, y: 0, width: 1180, height: 760), styleMask: [.titled,.closable,.resizable,.miniaturizable], backing: .buffered, defer: false)
        window.title = "Bloody Office Sheets"
        window.minSize = NSSize(width: 640, height: 400)
        window.contentView = web
        window.center()
        window.setFrameAutosaveName("Sheets")
        window.makeKeyAndOrderFront(nil)
        let url = Bundle.main.url(forResource: "Sheets", withExtension: "html")!
        web.loadFileURL(url, allowingReadAccessTo: url)
        NSApp.activate(ignoringOtherApps: true)
    }
    @objc func command(_ sender: NSMenuItem) {
        guard let id = sender.representedObject as? String else { return }
        web.evaluateJavaScript("document.getElementById('\(id)').click()")
    }
    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool { true }
    func userContentController(_ userContentController: WKUserContentController, didReceive message: WKScriptMessage) {
        guard message.frameInfo.isMainFrame, message.frameInfo.request.url?.isFileURL == true else { return }
        if message.body as? String == "print" {
            let job = web.printOperation(with: .shared)
            job.view?.frame = web.bounds
            job.run()
            return
        }
        guard let parts = message.body as? [String], parts.count == 2, let data = Data(base64Encoded: parts[1]) else { return }
        let panel = NSSavePanel()
        panel.nameFieldStringValue = parts[0]
        if panel.runModal() == .OK, let url = panel.url {
            do { try data.write(to: url, options: .atomic) }
            catch { NSApp.presentError(error) }
        }
    }
    func webView(_ webView: WKWebView, runOpenPanelWith parameters: WKOpenPanelParameters, initiatedByFrame frame: WKFrameInfo, completionHandler: @escaping ([URL]?) -> Void) {
        let panel = NSOpenPanel()
        completionHandler(panel.runModal() == .OK ? panel.urls : nil)
    }
    func webView(_ webView: WKWebView, runJavaScriptConfirmPanelWithMessage message: String, initiatedByFrame frame: WKFrameInfo, completionHandler: @escaping (Bool) -> Void) {
        let alert = NSAlert()
        alert.messageText = message
        alert.addButton(withTitle: "Continue")
        alert.addButton(withTitle: "Cancel")
        completionHandler(alert.runModal() == .alertFirstButtonReturn)
    }
    func webView(_ webView: WKWebView, runJavaScriptTextInputPanelWithPrompt prompt: String, defaultText: String?, initiatedByFrame frame: WKFrameInfo, completionHandler: @escaping (String?) -> Void) {
        let alert = NSAlert()
        alert.messageText = prompt
        let field = NSTextField(frame: NSRect(x:0,y:0,width:260,height:24))
        field.stringValue = defaultText ?? ""
        alert.accessoryView = field
        alert.addButton(withTitle: "OK")
        alert.addButton(withTitle: "Cancel")
        alert.window.initialFirstResponder = field
        completionHandler(alert.runModal() == .alertFirstButtonReturn ? field.stringValue : nil)
    }
}
MainActor.assumeIsolated {
let delegate = Sheets()
let app = NSApplication.shared
app.setActivationPolicy(.regular)
app.delegate = delegate
app.run()
}
