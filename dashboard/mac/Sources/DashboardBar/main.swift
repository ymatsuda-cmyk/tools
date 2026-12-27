import AppKit
import SwiftUI

final class AppDelegate: NSObject, NSApplicationDelegate, NSMenuDelegate {
    private var statusItem: NSStatusItem!
    private var sidebar: SidebarController!
    private var hotKey: HotKey?
    private var settingsWindow: NSWindow?

    func applicationDidFinishLaunching(_ notification: Notification) {
        Prefs.register()

        sidebar = SidebarController()
        sidebar.contextMenu = makeMenu()
        hotKey = HotKey { [weak self] in self?.sidebar.toggle() }

        setupMainMenu()
        setupStatusItem()

        // ショートカットの設定が変わったら登録し直す
        NotificationCenter.default.addObserver(forName: UserDefaults.didChangeNotification,
                                               object: nil, queue: .main) { [weak self] _ in
            if let hk = self?.hotKey, hk.registeredID != HotKey.currentID { hk.register() }
        }
    }

    // MARK: メニューバー・タブの右クリック（同じ中身）

    private func setupStatusItem() {
        statusItem = NSStatusBar.system.statusItem(withLength: NSStatusItem.squareLength)
        statusItem.button?.image = NSImage(systemSymbolName: "sidebar.left",
                                           accessibilityDescription: "DashboardBar")
        statusItem.menu = makeMenu()
    }

    private func makeMenu() -> NSMenu {
        let menu = NSMenu()
        menu.delegate = self
        menu.autoenablesItems = false
        let show = makeItem("ダッシュボードを表示", #selector(toggleSidebar))
        show.tag = 1
        menu.addItem(show)
        let pin = makeItem("固定表示（マウスが離れても閉じない）", #selector(togglePinned))
        pin.tag = 2
        menu.addItem(pin)
        menu.addItem(makeItem("再読み込み", #selector(reload)))
        menu.addItem(.separator())
        menu.addItem(makeItem("設定…", #selector(openSettings), key: ","))
        menu.addItem(.separator())
        menu.addItem(makeItem("DashboardBar を終了", #selector(quit), key: "q"))
        return menu
    }

    func menuNeedsUpdate(_ menu: NSMenu) {
        if let show = menu.item(withTag: 1) {
            let label = HotKey.currentID == "off" ? "" : "（\(HotKey.currentLabel)）"
            show.title = (sidebar.isShown ? "ダッシュボードを隠す" : "ダッシュボードを表示") + label
        }
        menu.item(withTag: 2)?.state = Prefs.bool(Prefs.pinned) ? .on : .off
    }

    private func makeItem(_ title: String, _ action: Selector, key: String = "") -> NSMenuItem {
        let item = NSMenuItem(title: title, action: action, keyEquivalent: key)
        item.target = self
        return item
    }

    /// ダッシュボードや設定画面の入力欄で ⌘C / ⌘V などを使えるようにする
    private func setupMainMenu() {
        let main = NSMenu()
        let appItem = NSMenuItem()
        main.addItem(appItem)
        let appMenu = NSMenu()
        appMenu.addItem(withTitle: "DashboardBar を終了", action: #selector(NSApplication.terminate(_:)), keyEquivalent: "q")
        appItem.submenu = appMenu

        let editItem = NSMenuItem()
        main.addItem(editItem)
        let edit = NSMenu(title: "編集")
        edit.addItem(withTitle: "取り消す", action: Selector(("undo:")), keyEquivalent: "z")
        edit.addItem(withTitle: "やり直す", action: Selector(("redo:")), keyEquivalent: "Z")
        edit.addItem(.separator())
        edit.addItem(withTitle: "カット", action: #selector(NSText.cut(_:)), keyEquivalent: "x")
        edit.addItem(withTitle: "コピー", action: #selector(NSText.copy(_:)), keyEquivalent: "c")
        edit.addItem(withTitle: "ペースト", action: #selector(NSText.paste(_:)), keyEquivalent: "v")
        edit.addItem(withTitle: "すべてを選択", action: #selector(NSText.selectAll(_:)), keyEquivalent: "a")
        editItem.submenu = edit

        let viewItem = NSMenuItem()
        main.addItem(viewItem)
        let view = NSMenu(title: "表示")
        let r = NSMenuItem(title: "再読み込み", action: #selector(reload), keyEquivalent: "r")
        r.target = self
        view.addItem(r)
        viewItem.submenu = view
        NSApp.mainMenu = main
    }

    // MARK: 操作

    @objc private func toggleSidebar() { sidebar.toggle() }

    @objc private func togglePinned() {
        Prefs.d.set(!Prefs.bool(Prefs.pinned), forKey: Prefs.pinned)
    }

    @objc private func reload() { sidebar.reload() }

    @objc func openSettings() {
        if settingsWindow == nil {
            let w = NSWindow(contentViewController: NSHostingController(rootView: SettingsView()))
            w.title = "DashboardBar 設定"
            w.styleMask = [.titled, .closable]
            w.isReleasedWhenClosed = false
            w.level = NSWindow.Level(rawValue: NSWindow.Level.statusBar.rawValue + 1) // サイドバーより手前
            settingsWindow = w
        }
        NSApp.activate(ignoringOtherApps: true)
        settingsWindow?.center()
        settingsWindow?.makeKeyAndOrderFront(nil)
    }

    @objc private func quit() { NSApp.terminate(nil) }
}

let app = NSApplication.shared
let delegate = AppDelegate()
app.delegate = delegate
app.setActivationPolicy(.accessory)
app.run()
