import AppKit
import QuartzCore
import WebKit

/// キー入力を受け取れるが、前面のアプリを切り替えないパネル
final class SidebarPanel: NSPanel {
    override var canBecomeKey: Bool { true }
    override var canBecomeMain: Bool { false }
}

/// サイドバーの内側の縁。左右にドラッグして幅を変える
/// 見た目の幅は取らず、ダッシュボードの縁の上に透明で重ねる
final class ResizeHandle: NSView {
    static let thickness: CGFloat = 5
    var isLeft = true
    var currentWidth: () -> CGFloat = { 380 }
    var onDrag: (CGFloat) -> Void = { _ in }
    var onEnd: () -> Void = {}
    private var startX: CGFloat = 0
    private var startWidth: CGFloat = 0

    override func acceptsFirstMouse(for event: NSEvent?) -> Bool { true }

    override func resetCursorRects() {
        addCursorRect(bounds, cursor: .resizeLeftRight)
    }

    override var isOpaque: Bool { false }

    override func mouseDown(with event: NSEvent) {
        startX = NSEvent.mouseLocation.x
        startWidth = currentWidth()
    }

    override func mouseDragged(with event: NSEvent) {
        let dx = NSEvent.mouseLocation.x - startX
        onDrag(startWidth + (isLeft ? dx : -dx))
    }

    override func mouseUp(with event: NSEvent) {
        onEnd()
    }
}

/// パネルの中身：ダッシュボード（WKWebView）＋内側の縁のつまみ
final class SidebarContentView: NSView {
    let handle = ResizeHandle()
    var webView: WKWebView? {
        didSet {
            oldValue?.removeFromSuperview()
            if let webView { addSubview(webView, positioned: .below, relativeTo: handle) }
            needsLayout = true
        }
    }
    var isLeft = true {
        didSet {
            handle.isLeft = isLeft
            needsLayout = true
        }
    }

    override init(frame: NSRect) {
        super.init(frame: frame)
        wantsLayer = true
        layer?.backgroundColor = NSColor.windowBackgroundColor.cgColor
        addSubview(handle)
    }

    required init?(coder: NSCoder) { fatalError("init(coder:) is not used") }

    override func layout() {
        super.layout()
        let t = ResizeHandle.thickness
        let b = bounds
        // ダッシュボードは全面に広げ、幅を変えるつまみは内側の縁の上に透明で重ねる
        webView?.frame = b
        handle.frame = isLeft ? NSRect(x: b.width - t, y: 0, width: t, height: b.height)
                              : NSRect(x: 0, y: 0, width: t, height: b.height)
        window?.invalidateCursorRects(for: handle)
    }
}

/// ダッシュボードのサイドバー：表示・非表示、自動で引っ込む、幅の変更、Web の受け口
final class SidebarController: NSObject, NSWindowDelegate, WKNavigationDelegate, WKUIDelegate {
    let panel: SidebarPanel
    let webView: WKWebView
    /// タブの右クリック・メニューバーで使うメニュー（AppDelegate が用意する）
    var contextMenu: NSMenu?

    private let content = SidebarContentView(frame: NSRect(x: 0, y: 0, width: 380, height: 700))
    private let tab = EdgeTabPanel.make()
    private var timer: Timer?
    private var keyMonitor: Any?
    private var edgeSince: Date?
    private var leftSince: Date?
    private var hoverSince: Date?
    private var openedByEdge = false
    private var mouseEntered = false
    private var modalCount = 0
    private var isHiding = false
    private var resizing = false
    private var loadedURL: URL?
    private var lastSideIsLeft = Prefs.isLeft

    private var modalOpen: Bool { modalCount > 0 }
    var isShown: Bool { panel.isVisible && !isHiding }

    override init() {
        let config = WKWebViewConfiguration()
        config.websiteDataStore = .default()           // localStorage・ログイン状態を残す
        config.preferences.javaScriptCanOpenWindowsAutomatically = true
        webView = WKWebView(frame: .zero, configuration: config)
        panel = SidebarPanel(contentRect: NSRect(x: 0, y: 0, width: Prefs.sidebarWidth, height: 700),
                             styleMask: [.nonactivatingPanel, .borderless, .fullSizeContentView],
                             backing: .buffered, defer: false)
        super.init()
        panel.isFloatingPanel = true
        panel.level = .statusBar
        panel.hidesOnDeactivate = false
        panel.collectionBehavior = [.canJoinAllSpaces, .fullScreenAuxiliary]
        panel.isOpaque = false
        panel.backgroundColor = .clear
        panel.hasShadow = true
        panel.isMovable = false
        panel.delegate = self

        webView.navigationDelegate = self
        webView.uiDelegate = self
        webView.allowsBackForwardNavigationGestures = false
        webView.allowsMagnification = true
        content.webView = webView
        content.isLeft = Prefs.isLeft
        content.handle.currentWidth = { [weak self] in self?.panel.frame.width ?? Prefs.sidebarWidth }
        content.handle.onDrag = { [weak self] w in self?.resize(to: w, dragging: true) }
        content.handle.onEnd = { [weak self] in self?.endResize() }
        panel.contentView = content

        tab.tabView.onClick = { [weak self] in
            guard let self else { return }
            // タブはサイドバーにくっついているので、開いていれば閉じる
            if self.isShown { self.hide() } else { self.openFromTab() }
        }
        tab.tabView.onMoved = { [weak self] in self?.saveTabPosition() }
        tab.tabView.onRightClick = { [weak self] event, view in
            guard let self, let menu = self.contextMenu else { return }
            NSMenu.popUpContextMenu(menu, with: event, for: view)
        }

        timer = Timer.scheduledTimer(withTimeInterval: 0.1, repeats: true) { [weak self] _ in
            self?.tick()
        }
        keyMonitor = NSEvent.addLocalMonitorForEvents(matching: .keyDown) { [weak self] e in
            guard let self else { return e }
            // Esc で閉じる（Web 側のダイアログ表示中などは除く）
            if e.keyCode == 53, self.panel.isKeyWindow, !self.modalOpen, e.modifierFlags.intersection([.command, .option, .control]).isEmpty {
                self.hide()
                return nil
            }
            return e
        }
        NotificationCenter.default.addObserver(forName: UserDefaults.didChangeNotification,
                                               object: nil, queue: .main) { [weak self] _ in
            self?.prefsChanged()
        }

        loadDashboard()
    }

    // MARK: 読み込み

    func loadDashboard(force: Bool = false) {
        guard let url = Prefs.sidebarURL else { return }
        if !force, url == loadedURL { return }
        loadedURL = url
        webView.load(URLRequest(url: url))
    }

    func reload() {
        if webView.url == nil { loadDashboard(force: true) } else { webView.reload() }
    }

    private func prefsChanged() {
        loadDashboard()
        let left = Prefs.isLeft
        if left != lastSideIsLeft {
            lastSideIsLeft = left
            content.isLeft = left
            if panel.isVisible { hide(animated: false) }
        }
        if !resizing, isShown, abs(panel.frame.width - Prefs.sidebarWidth) > 0.5 {
            resize(to: Prefs.sidebarWidth)
        }
    }

    // MARK: 表示・非表示

    func toggle() {
        if isShown { hide() } else { show(byEdge: false) }
    }

    private func targetFrame(on screen: NSScreen, width: CGFloat) -> NSRect {
        let vf = screen.visibleFrame
        let w = min(width, vf.width * 0.9)
        return NSRect(x: Prefs.isLeft ? vf.minX : vf.maxX - w, y: vf.minY, width: w, height: vf.height)
    }

    func show(byEdge: Bool) {
        let mouse = NSEvent.mouseLocation
        // マウスのある画面に出す（タブのクリック・端・ショートカットのどれでも）
        let screen = NSScreen.screens.first { NSMouseInRect(mouse, $0.frame, false) }
            ?? NSScreen.main ?? NSScreen.screens[0]
        let left = Prefs.isLeft
        let target = targetFrame(on: screen, width: Prefs.sidebarWidth)
        let w = target.width
        isHiding = false
        openedByEdge = byEdge
        mouseEntered = false
        leftSince = nil
        hoverSince = nil
        content.isLeft = left
        if webView.url == nil { loadDashboard(force: true) }

        // 画面の外からスライドして出す（CopyTank と同じ動き）
        panel.setFrame(target.offsetBy(dx: left ? -w : w, dy: 0), display: false)
        panel.alphaValue = 0
        panel.makeKeyAndOrderFront(nil)
        if tabMode {
            tab.attach(toSidebar: target, left: left, animated: true) // タブも一緒に動く
        } else {
            tab.hideTab()
        }
        NSAnimationContext.runAnimationGroup { ctx in
            ctx.duration = 0.18
            ctx.timingFunction = CAMediaTimingFunction(name: .easeOut)
            self.panel.animator().setFrame(target, display: true)
            self.panel.animator().alphaValue = 1
        }
    }

    func hide(animated: Bool = true) {
        guard panel.isVisible, !isHiding else { return }
        edgeSince = nil
        hoverSince = nil
        let left = Prefs.isLeft
        if tabMode, let screen = tabScreen {
            tab.slideToEdge(on: screen, left: left,
                            position: CGFloat(Prefs.d.double(forKey: Prefs.tabPosition)))
        }
        guard animated else {
            panel.orderOut(nil)
            panel.alphaValue = 1
            return
        }
        isHiding = true
        let f = panel.frame
        let off = f.offsetBy(dx: left ? -f.width : f.width, dy: 0)
        NSAnimationContext.runAnimationGroup({ ctx in
            ctx.duration = 0.15
            ctx.timingFunction = CAMediaTimingFunction(name: .easeIn)
            self.panel.animator().setFrame(off, display: true)
            self.panel.animator().alphaValue = 0
        }, completionHandler: {
            if self.isHiding {
                self.panel.orderOut(nil)
                self.panel.alphaValue = 1
                self.isHiding = false
            }
        })
    }

    func openFromTab() {
        show(byEdge: true)
    }

    // MARK: 幅の変更

    private func resize(to width: CGFloat, dragging: Bool = false) {
        guard isShown else { return }
        if dragging { resizing = true }
        let screen = panel.screen ?? NSScreen.main ?? NSScreen.screens[0]
        let limit = min(Prefs.maxWidth, screen.visibleFrame.width * 0.9)
        let w = min(max(width, Prefs.minWidth), limit)
        var f = panel.frame
        if Prefs.isLeft {
            f.size.width = w
        } else {
            f.origin.x = f.maxX - w
            f.size.width = w
        }
        panel.setFrame(f, display: true)
        if tabMode { tab.attach(toSidebar: f, left: Prefs.isLeft, animated: false) }
    }

    private func endResize() {
        Prefs.d.set(Double(panel.frame.width), forKey: Prefs.width)
        resizing = false
    }

    // MARK: 画面端の検出と、マウスが離れたときの自動クローズ

    private var tabMode: Bool { (Prefs.d.string(forKey: Prefs.edgeMode) ?? "tab") == "tab" }

    /// タブを出しておく画面（メニューバーのある画面）
    private var tabScreen: NSScreen? { NSScreen.screens.first }

    private func tick() {
        let p = NSEvent.mouseLocation
        if !panel.isVisible {
            switch Prefs.d.string(forKey: Prefs.edgeMode) ?? "tab" {
            case "tab":
                tickTab(p)
            case "direct":
                tab.hideTab()
                tickDirect(p)
            default:
                tab.hideTab()
                edgeSince = nil
            }
            return
        }
        if isHiding || resizing { return }
        // サイドバーとくっついているタブの上は「中」として扱う
        if panel.frame.insetBy(dx: -6, dy: -6).contains(p)
            || (tab.isVisible && tab.frame.insetBy(dx: -4, dy: -4).contains(p)) {
            mouseEntered = true
            leftSince = nil
            return
        }
        guard mouseEntered || openedByEdge, !Prefs.bool(Prefs.pinned), !modalOpen,
              NSEvent.pressedMouseButtons == 0 else { leftSince = nil; return }
        if let s = leftSince {
            if Date().timeIntervalSince(s) > 0.5 { hide() }
        } else {
            leftSince = Date()
        }
    }

    /// 端に置いたらすぐ開く
    private func tickDirect(_ p: NSPoint) {
        guard atEdge(p) else { edgeSince = nil; return }
        if let s = edgeSince {
            if Date().timeIntervalSince(s) >= Prefs.d.double(forKey: Prefs.edgeDelay) { show(byEdge: true) }
        } else {
            edgeSince = Date()
        }
    }

    /// タブを常に表示し、マウスを乗せたまま少し待つと開く
    private func tickTab(_ p: NSPoint) {
        guard let screen = tabScreen else { return }
        if !tab.tabView.isDragging {
            tab.place(on: screen, left: Prefs.isLeft,
                      position: CGFloat(Prefs.d.double(forKey: Prefs.tabPosition)))
        }
        let overTab = tab.isVisible && tab.frame.insetBy(dx: -2, dy: -2).contains(p)
        // ボタンを押していない：乗せて 0.4 秒で開く（設定でオフにできる）
        // ボタンを押したまま（ドラッグ中）：乗せて 0.4 秒で開く（ページへドロップするため）
        let dragging = NSEvent.pressedMouseButtons != 0
        let wants = overTab && !tab.tabView.isDragging && (dragging || Prefs.bool(Prefs.hoverOpen))
        if wants {
            if let s = hoverSince {
                if Date().timeIntervalSince(s) > 0.4 { openFromTab() }
            } else {
                hoverSince = Date()
            }
        } else {
            hoverSince = nil
        }
    }

    private func saveTabPosition() {
        guard let screen = tabScreen else { return }
        Prefs.d.set(Double(tab.position(on: screen)), forKey: Prefs.tabPosition)
    }

    private func atEdge(_ p: NSPoint) -> Bool {
        guard let screen = NSScreen.screens.first(where: { NSMouseInRect(p, $0.frame, false) }) else { return false }
        let f = screen.frame
        guard p.y > f.minY + 40, p.y < f.maxY - 40 else { return false }
        return Prefs.isLeft ? p.x <= f.minX + 1 : p.x >= f.maxX - 2
    }

    func windowDidResignKey(_ notification: Notification) {
        // ショートカットで開いて、一度もマウスを乗せずに他をクリックしたら閉じる
        if !openedByEdge && !mouseEntered && !Prefs.bool(Prefs.pinned) && !modalOpen { hide() }
    }

    // MARK: Web：リンク・新しいウインドウ

    private static let inAppSchemes: Set<String> = ["http", "https", "about", "blob", "data", "file"]

    func webView(_ webView: WKWebView, decidePolicyFor navigationAction: WKNavigationAction,
                 decisionHandler: @escaping (WKNavigationActionPolicy) -> Void) {
        guard let url = navigationAction.request.url, let scheme = url.scheme?.lowercased() else {
            decisionHandler(.allow)
            return
        }
        // mailto: や独自スキームなどは Mac の既定のアプリに任せる
        if !Self.inAppSchemes.contains(scheme) {
            NSWorkspace.shared.open(url)
            decisionHandler(.cancel)
            return
        }
        decisionHandler(.allow)
    }

    /// target="_blank" や window.open は既定のブラウザで開く
    func webView(_ webView: WKWebView, createWebViewWith configuration: WKWebViewConfiguration,
                 for navigationAction: WKNavigationAction, windowFeatures: WKWindowFeatures) -> WKWebView? {
        if let url = navigationAction.request.url {
            NSWorkspace.shared.open(url)
        }
        return nil
    }

    func webViewWebContentProcessDidTerminate(_ webView: WKWebView) {
        webView.reload()
    }

    func webView(_ webView: WKWebView, didFailProvisionalNavigation navigation: WKNavigation!, withError error: Error) {
        let ns = error as NSError
        if ns.code == NSURLErrorCancelled { return }
        let msg = ns.localizedDescription
            .replacingOccurrences(of: "&", with: "&amp;")
            .replacingOccurrences(of: "<", with: "&lt;")
        let html = """
        <html><body style="font: 13px -apple-system; color: #666; padding: 24px">
        <p>ダッシュボードを開けませんでした。</p><p style="color:#999">\(msg)</p>
        <p>メニューの「再読み込み」（⌘R）でもう一度開きます。</p></body></html>
        """
        webView.loadHTMLString(html, baseURL: nil)
        loadedURL = nil
    }

    // MARK: Web：alert / confirm / prompt / ファイル選択

    /// サイドバーより手前にダイアログを出す
    private func runAlert(_ alert: NSAlert) -> NSApplication.ModalResponse {
        modalCount += 1
        defer { modalCount -= 1 }
        alert.window.level = NSWindow.Level(rawValue: NSWindow.Level.statusBar.rawValue + 1)
        NSApp.activate(ignoringOtherApps: true)
        return alert.runModal()
    }

    func webView(_ webView: WKWebView, runJavaScriptAlertPanelWithMessage message: String,
                 initiatedByFrame frame: WKFrameInfo, completionHandler: @escaping () -> Void) {
        let a = NSAlert()
        a.messageText = message
        a.addButton(withTitle: "OK")
        _ = runAlert(a)
        completionHandler()
    }

    func webView(_ webView: WKWebView, runJavaScriptConfirmPanelWithMessage message: String,
                 initiatedByFrame frame: WKFrameInfo, completionHandler: @escaping (Bool) -> Void) {
        let a = NSAlert()
        a.messageText = message
        a.addButton(withTitle: "OK")
        a.addButton(withTitle: "キャンセル")
        completionHandler(runAlert(a) == .alertFirstButtonReturn)
    }

    func webView(_ webView: WKWebView, runJavaScriptTextInputPanelWithPrompt prompt: String,
                 defaultText: String?, initiatedByFrame frame: WKFrameInfo,
                 completionHandler: @escaping (String?) -> Void) {
        let a = NSAlert()
        a.messageText = prompt
        let field = NSTextField(frame: NSRect(x: 0, y: 0, width: 280, height: 24))
        field.stringValue = defaultText ?? ""
        a.accessoryView = field
        a.addButton(withTitle: "OK")
        a.addButton(withTitle: "キャンセル")
        a.window.initialFirstResponder = field
        completionHandler(runAlert(a) == .alertFirstButtonReturn ? field.stringValue : nil)
    }

    func webView(_ webView: WKWebView, runOpenPanelWith parameters: WKOpenPanelParameters,
                 initiatedByFrame frame: WKFrameInfo, completionHandler: @escaping ([URL]?) -> Void) {
        modalCount += 1
        defer { modalCount -= 1 }
        let op = NSOpenPanel()
        op.allowsMultipleSelection = parameters.allowsMultipleSelection
        op.canChooseDirectories = parameters.allowsDirectories
        op.canChooseFiles = true
        op.level = NSWindow.Level(rawValue: NSWindow.Level.statusBar.rawValue + 1)
        NSApp.activate(ignoringOtherApps: true)
        completionHandler(op.runModal() == .OK ? op.urls : nil)
    }
}
