import Carbon

/// どのアプリを使っていても効くショートカット
final class HotKeyCenter {
    static let shared = HotKeyCenter()

    private var refs: [UInt32: EventHotKeyRef] = [:]
    private var actions: [UInt32: () -> Void] = [:]

    private init() {
        var spec = EventTypeSpec(eventClass: OSType(kEventClassKeyboard),
                                 eventKind: UInt32(kEventHotKeyPressed))
        InstallEventHandler(GetApplicationEventTarget(), { _, event, _ in
            var hkID = EventHotKeyID()
            GetEventParameter(event, EventParamName(kEventParamDirectObject),
                              EventParamType(typeEventHotKeyID), nil,
                              MemoryLayout<EventHotKeyID>.size, nil, &hkID)
            let id = hkID.id
            DispatchQueue.main.async { HotKeyCenter.shared.fire(id) }
            return noErr
        }, 1, &spec, nil, nil)
    }

    private func fire(_ id: UInt32) { actions[id]?() }

    func register(id: UInt32, keyCode: Int, mods: Int, action: @escaping () -> Void) {
        unregister(id: id)
        actions[id] = action
        var ref: EventHotKeyRef?
        let hkID = EventHotKeyID(signature: OSType(0x4453_4252), id: id) // "DSBR"
        RegisterEventHotKey(UInt32(keyCode), UInt32(mods), hkID, GetApplicationEventTarget(), 0, &ref)
        if let ref { refs[id] = ref }
    }

    func unregister(id: UInt32) {
        if let ref = refs[id] { UnregisterEventHotKey(ref) }
        refs[id] = nil
        actions[id] = nil
    }
}

struct HotKeyPreset: Identifiable {
    let id: String
    let label: String
    let keyCode: Int
    let mods: Int
}

/// サイドバーの表示切り替え（Windows 版の Ctrl+Alt+D に合わせて ⌃⌥D が既定）
final class HotKey {
    static let presets: [HotKeyPreset] = [
        HotKeyPreset(id: "ctrlOptD", label: "⌃⌥D", keyCode: kVK_ANSI_D, mods: controlKey | optionKey),
        HotKeyPreset(id: "ctrlCmdD", label: "⌃⌘D", keyCode: kVK_ANSI_D, mods: controlKey | cmdKey),
        HotKeyPreset(id: "optCmdD", label: "⌥⌘D", keyCode: kVK_ANSI_D, mods: optionKey | cmdKey),
        HotKeyPreset(id: "off", label: "使わない", keyCode: 0, mods: 0)
    ]

    static var currentID: String { Prefs.d.string(forKey: Prefs.hotKey) ?? "ctrlOptD" }
    static var currentLabel: String { presets.first { $0.id == currentID }?.label ?? "" }

    private let action: () -> Void
    private(set) var registeredID = ""

    init(action: @escaping () -> Void) {
        self.action = action
        register()
    }

    func register() {
        let id = HotKey.currentID
        registeredID = id
        guard id != "off", let p = HotKey.presets.first(where: { $0.id == id }) else {
            HotKeyCenter.shared.unregister(id: 1)
            return
        }
        HotKeyCenter.shared.register(id: 1, keyCode: p.keyCode, mods: p.mods, action: action)
    }
}
