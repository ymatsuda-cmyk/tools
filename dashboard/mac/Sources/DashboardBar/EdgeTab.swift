import AppKit
import QuartzCore

/// 画面の端に常に出ている半透明のタブ（CopyTank と同じもの）
/// ・クリックでダッシュボードを開く／閉じる
/// ・上下にドラッグで位置を変える（位置は保存）
/// ・右クリックでメニュー
final class EdgeTabPanel: NSPanel {
    static let size = NSSize(width: 18, height: 70)
    static let margin: CGFloat = 8
    let tabView = EdgeTabView(frame: NSRect(origin: .zero, size: EdgeTabPanel.size))

    static func make() -> EdgeTabPanel {
        let p = EdgeTabPanel(contentRect: NSRect(origin: .zero, size: size),
                             styleMask: [.nonactivatingPanel, .borderless],
                             backing: .buffered, defer: false)
        p.isFloatingPanel = true
        p.level = .statusBar
        p.hidesOnDeactivate = false
        p.collectionBehavior = [.canJoinAllSpaces, .fullScreenAuxiliary, .stationary]
        p.isOpaque = false
        p.backgroundColor = .clear
        p.hasShadow = true
        p.contentView = p.tabView
        return p
    }

    override var canBecomeKey: Bool { false }
    override var canBecomeMain: Bool { false }

    /// 画面の端に置いたときの位置（position: 0 = 一番下、1 = 一番上）
    private func edgeFrame(on screen: NSScreen, left: Bool, position: CGFloat) -> NSRect {
        let f = screen.frame
        let vf = screen.visibleFrame
        let w = Self.size.width
        let h = Self.size.height
        let range = max(0, vf.height - h - Self.margin * 2)
        let y = vf.minY + Self.margin + range * min(max(position, 0), 1)
        return NSRect(x: left ? f.minX : f.maxX - w, y: y, width: w, height: h)
    }

    /// 保存した位置に置いて表示する
    func place(on screen: NSScreen, left: Bool, position: CGFloat) {
        let target = edgeFrame(on: screen, left: left, position: position)
        tabView.isLeft = left
        if frame != target { setFrame(target, display: true) }
        if !isVisible {
            tabView.refreshAlpha()
            orderFrontRegardless()
        }
    }

    /// サイドバーの外側の縁にくっつける（高さは今のまま）
    func attach(toSidebar sidebar: NSRect, left: Bool, animated: Bool) {
        let w = Self.size.width
        let h = Self.size.height
        let currentY = isVisible ? frame.minY : sidebar.midY - h / 2
        let y = min(max(currentY, sidebar.minY + Self.margin), sidebar.maxY - h - Self.margin)
        let target = NSRect(x: left ? sidebar.maxX : sidebar.minX - w, y: y, width: w, height: h)
        tabView.isLeft = left
        if !isVisible {
            setFrame(target, display: true)
            tabView.refreshAlpha()
        }
        orderFrontRegardless() // サイドバーより手前に
        if animated && isVisible {
            NSAnimationContext.runAnimationGroup { ctx in
                ctx.duration = 0.18
                ctx.timingFunction = CAMediaTimingFunction(name: .easeOut)
                self.animator().setFrame(target, display: true)
            }
        } else {
            setFrame(target, display: true)
        }
    }

    /// サイドバーが閉じるとき、一緒に画面の端へ戻る
    func slideToEdge(on screen: NSScreen, left: Bool, position: CGFloat) {
        let target = edgeFrame(on: screen, left: left, position: position)
        guard isVisible else { return }
        NSAnimationContext.runAnimationGroup { ctx in
            ctx.duration = 0.15
            ctx.timingFunction = CAMediaTimingFunction(name: .easeIn)
            self.animator().setFrame(target, display: true)
        }
    }

    /// 今の高さを 0〜1 の位置に直す
    func position(on screen: NSScreen) -> CGFloat {
        let vf = screen.visibleFrame
        let range = max(1, vf.height - Self.size.height - Self.margin * 2)
        return min(max((frame.minY - vf.minY - Self.margin) / range, 0), 1)
    }

    func hideTab() {
        guard isVisible else { return }
        orderOut(nil)
    }
}

final class EdgeTabView: NSView {
    var onClick: () -> Void = {}
    var onMoved: () -> Void = {}
    var onRightClick: (NSEvent, NSView) -> Void = { _, _ in }
    var isLeft = false {
        didSet { if oldValue != isLeft { needsLayout = true } }
    }
    private(set) var isDragging = false

    /// 台形の内側の角度（95度。端に接する側の角は85度）
    static let innerAngle: CGFloat = 95

    private let effect = NSVisualEffectView()
    private let maskLayer = CAShapeLayer()
    private let borderLayer = CAShapeLayer()
    private let label = NSTextField(labelWithString: "Dashboard")
    private var hovering = false
    private var moved = false
    private var startMouseY: CGFloat = 0
    private var startOriginY: CGFloat = 0

    override init(frame: NSRect) {
        super.init(frame: frame)
        effect.frame = bounds
        effect.autoresizingMask = [.width, .height]
        effect.material = .popover
        effect.blendingMode = .behindWindow
        effect.state = .active
        effect.wantsLayer = true
        effect.layer?.mask = maskLayer
        borderLayer.fillColor = nil
        borderLayer.strokeColor = NSColor.separatorColor.cgColor
        borderLayer.lineWidth = 1
        effect.layer?.addSublayer(borderLayer)
        addSubview(effect)

        label.font = .systemFont(ofSize: 8, weight: .semibold)
        label.textColor = .secondaryLabelColor
        label.alignment = .center
        addSubview(label)

        addTrackingArea(NSTrackingArea(rect: .zero,
                                       options: [.mouseEnteredAndExited, .activeAlways, .inVisibleRect],
                                       owner: self, userInfo: nil))
        toolTip = "クリックでダッシュボードを開く／上下にドラッグで移動／右クリックでメニュー"
    }

    required init?(coder: NSCoder) { fatalError("init(coder:) is not used") }

    /// 角を丸めた台形。画面の端・サイドバーに接する側が長い辺
    /// 内側の角が95度、端の側の角が85度
    private func trapezoidPath() -> CGPath {
        let w = bounds.width
        let h = bounds.height
        let inset = w * tan((EdgeTabView.innerAngle - 90) * .pi / 180) // 斜めの部分の高さ
        let longX: CGFloat = isLeft ? 0 : w
        let shortX: CGFloat = isLeft ? w : 0
        let outer: CGFloat = 4  // 端の側の角の丸み
        let inner: CGFloat = 7  // 内側の角の丸み
        let path = CGMutablePath()
        path.move(to: CGPoint(x: longX, y: h / 2))
        path.addArc(tangent1End: CGPoint(x: longX, y: h), tangent2End: CGPoint(x: shortX, y: h - inset), radius: outer)
        path.addArc(tangent1End: CGPoint(x: shortX, y: h - inset), tangent2End: CGPoint(x: shortX, y: inset), radius: inner)
        path.addArc(tangent1End: CGPoint(x: shortX, y: inset), tangent2End: CGPoint(x: longX, y: 0), radius: inner)
        path.addArc(tangent1End: CGPoint(x: longX, y: 0), tangent2End: CGPoint(x: longX, y: h), radius: outer)
        path.closeSubpath()
        return path
    }

    /// 台形のタブの真ん中・端の側に縦書きの「Dashboard」
    override func layout() {
        super.layout()
        let shape = trapezoidPath()
        maskLayer.frame = effect.bounds
        maskLayer.path = shape
        borderLayer.frame = effect.bounds
        borderLayer.path = shape
        label.frameCenterRotation = 0
        label.sizeToFit()
        let size = label.frame.size
        // 縦は真ん中、横は端の側（長い辺の側）に寄せる。回転後の文字の幅 = size.height
        let edgePadding: CGFloat = 2
        let centerX = isLeft ? edgePadding + size.height / 2
                             : bounds.width - edgePadding - size.height / 2
        label.frame = NSRect(x: centerX - size.width / 2, y: bounds.midY - size.height / 2,
                             width: size.width, height: size.height)
        // 右端のタブは下から上へ、左端のタブは上から下へ読む向き
        label.frameCenterRotation = isLeft ? -90 : 90
    }

    /// ふだんは半透明、マウスを乗せている間とドラッグ中ははっきり表示
    func refreshAlpha() {
        let idle = Prefs.d.double(forKey: Prefs.tabOpacity)
        window?.alphaValue = (hovering || isDragging) ? 1 : CGFloat(idle > 0 ? idle : 0.5)
        label.textColor = (hovering || isDragging) ? .controlAccentColor : .secondaryLabelColor
    }

    override func acceptsFirstMouse(for event: NSEvent?) -> Bool { true }

    override func resetCursorRects() {
        addCursorRect(bounds, cursor: .openHand)
    }

    override func mouseDown(with event: NSEvent) {
        isDragging = true
        moved = false
        startMouseY = NSEvent.mouseLocation.y
        startOriginY = window?.frame.minY ?? 0
        refreshAlpha()
    }

    override func mouseDragged(with event: NSEvent) {
        guard let w = window, let screen = w.screen ?? NSScreen.screens.first else { return }
        let dy = NSEvent.mouseLocation.y - startMouseY
        if !moved && abs(dy) > 3 {
            moved = true
            NSCursor.closedHand.set()
        }
        guard moved else { return }
        let vf = screen.visibleFrame
        let y = min(max(startOriginY + dy, vf.minY + EdgeTabPanel.margin),
                    vf.maxY - w.frame.height - EdgeTabPanel.margin)
        w.setFrameOrigin(NSPoint(x: w.frame.minX, y: y))
    }

    override func mouseUp(with event: NSEvent) {
        isDragging = false
        if moved {
            NSCursor.openHand.set()
            onMoved()
        } else {
            onClick()
        }
        moved = false
        refreshAlpha()
    }

    override func rightMouseDown(with event: NSEvent) {
        onRightClick(event, self)
    }

    override func mouseEntered(with event: NSEvent) {
        hovering = true
        refreshAlpha()
    }

    override func mouseExited(with event: NSEvent) {
        hovering = false
        refreshAlpha()
    }
}
