import SwiftUI
import ServiceManagement

struct SettingsView: View {
    var body: some View {
        TabView {
            DisplaySettings()
                .tabItem { Label("表示", systemImage: "sidebar.left") }
            GeneralSettings()
                .tabItem { Label("一般", systemImage: "gearshape") }
        }
        .frame(width: 520, height: 430)
    }
}

// MARK: 表示

struct DisplaySettings: View {
    @AppStorage(Prefs.url) private var url = Prefs.defaultURL
    @AppStorage(Prefs.sidebarSide) private var side = "left"
    @AppStorage(Prefs.width) private var width = 380.0
    @AppStorage(Prefs.edgeMode) private var edgeMode = "tab"
    @AppStorage(Prefs.hoverOpen) private var hoverOpen = true
    @AppStorage(Prefs.tabOpacity) private var tabOpacity = 0.5
    @AppStorage(Prefs.edgeDelay) private var edgeDelay = 0.25
    @AppStorage(Prefs.pinned) private var pinned = false
    @State private var urlDraft = ""

    var body: some View {
        Form {
            Section("ダッシュボード") {
                HStack {
                    TextField("URL", text: $urlDraft)
                        .onSubmit(applyURL)
                    Button("開く", action: applyURL)
                }
                Text("「?sidebar=1」は自動で付きます（スクロールバーを隠す合図）")
                    .font(.caption).foregroundStyle(.secondary)
            }
            Section("サイドバー") {
                Picker("表示位置", selection: $side) {
                    Text("左端").tag("left")
                    Text("右端").tag("right")
                }
                .pickerStyle(.segmented)
                HStack {
                    Text("幅")
                    Slider(value: $width, in: Double(Prefs.minWidth)...900, step: 10)
                    Text("\(Int(width)) pt").monospacedDigit().frame(width: 56, alignment: .trailing)
                }
                Toggle("マウスが離れても閉じない（固定表示）", isOn: $pinned)
            }
            Section("画面の端からの開き方") {
                Picker("開き方", selection: $edgeMode) {
                    Text("タブを常に表示").tag("tab")
                    Text("端に置いたらすぐ開く").tag("direct")
                    Text("使わない（ショートカットのみ）").tag("off")
                }
                if edgeMode == "tab" {
                    Toggle("タブにマウスを乗せたら開く", isOn: $hoverOpen)
                    HStack {
                        Text("タブの濃さ")
                        Slider(value: $tabOpacity, in: 0.2...1.0)
                    }
                }
                if edgeMode == "direct" {
                    Picker("開くまでの時間", selection: $edgeDelay) {
                        Text("すぐ").tag(0.0)
                        Text("0.25 秒").tag(0.25)
                        Text("0.5 秒").tag(0.5)
                        Text("1 秒").tag(1.0)
                    }
                }
            }
        }
        .formStyle(.grouped)
        .onAppear { urlDraft = url }
    }

    private func applyURL() {
        let v = urlDraft.trimmingCharacters(in: .whitespacesAndNewlines)
        url = v.isEmpty ? Prefs.defaultURL : v
        urlDraft = url
    }
}

// MARK: 一般

struct GeneralSettings: View {
    @AppStorage(Prefs.hotKey) private var hotKey = "ctrlOptD"
    @State private var launchAtLogin = SMAppService.mainApp.status == .enabled

    var body: some View {
        Form {
            Section {
                Picker("表示／非表示のショートカット", selection: $hotKey) {
                    ForEach(HotKey.presets) { Text($0.label).tag($0.id) }
                }
                Toggle("ログイン時に起動", isOn: $launchAtLogin)
                    .onChange(of: launchAtLogin) { on in
                        do {
                            if on { try SMAppService.mainApp.register() } else { try SMAppService.mainApp.unregister() }
                        } catch {
                            launchAtLogin = SMAppService.mainApp.status == .enabled
                        }
                    }
            }
            Section {
                LabeledContent("バージョン",
                               value: Bundle.main.object(forInfoDictionaryKey: "CFBundleShortVersionString") as? String ?? "-")
                Text("ダッシュボードのログイン状態や保存した設定（localStorage）は、このアプリの中に残ります。Safari や Chrome とは別です。")
                    .font(.caption).foregroundStyle(.secondary)
            }
        }
        .formStyle(.grouped)
    }
}
