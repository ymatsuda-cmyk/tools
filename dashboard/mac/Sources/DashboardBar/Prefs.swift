import Foundation

/// 設定値のキーと既定値（UserDefaults）
enum Prefs {
    static let url = "url"                      // 表示するダッシュボード（?sidebar=1 は自動で付ける）
    static let sidebarSide = "sidebarSide"      // "left" / "right"
    static let width = "width"                  // サイドバーの幅（pt）
    static let edgeMode = "edgeMode"            // "tab"（タブを常に表示） / "direct"（端に置いたらすぐ開く） / "off"
    static let hoverOpen = "hoverOpen"          // タブにマウスを乗せたら開く
    static let tabPosition = "tabPosition"      // タブの高さ（0 = 下端、1 = 上端）
    static let tabOpacity = "tabOpacity"        // タブのふだんの不透明度
    static let edgeDelay = "edgeDelay"          // 端に置いてから表示までの秒数
    static let pinned = "pinned"                // マウスが離れても閉じない（固定表示）
    static let hotKey = "hotKey"

    static let defaultURL = "https://ymatsuda-cmyk.github.io/tools/dashboard/"
    static let minWidth: CGFloat = 240
    static let maxWidth: CGFloat = 900

    static func register() {
        UserDefaults.standard.register(defaults: [
            url: defaultURL,
            sidebarSide: "left",
            width: 380.0,
            edgeMode: "tab",
            hoverOpen: true,
            tabPosition: 0.5,
            tabOpacity: 0.5,
            edgeDelay: 0.25,
            pinned: false,
            hotKey: "ctrlOptD"
        ])
    }

    static var d: UserDefaults { .standard }
    static func bool(_ key: String) -> Bool { d.bool(forKey: key) }

    static var isLeft: Bool { d.string(forKey: sidebarSide) != "right" }

    static var sidebarWidth: CGFloat {
        let w = CGFloat(d.double(forKey: width))
        return min(max(w > 0 ? w : 380, minWidth), maxWidth)
    }

    /// 設定の URL に ?sidebar=1 を付けたもの（ダッシュボード側でスクロールバーを隠す合図）
    static var sidebarURL: URL? {
        let raw = (d.string(forKey: url) ?? defaultURL).trimmingCharacters(in: .whitespacesAndNewlines)
        guard var comps = URLComponents(string: raw.isEmpty ? defaultURL : raw) else { return nil }
        var items = (comps.queryItems ?? []).filter { $0.name != "sidebar" }
        items.append(URLQueryItem(name: "sidebar", value: "1"))
        comps.queryItems = items
        return comps.url
    }
}
