// swift-tools-version:5.9
import PackageDescription

let package = Package(
    name: "DashboardBar",
    platforms: [.macOS(.v13)],
    targets: [
        .executableTarget(name: "DashboardBar", path: "Sources/DashboardBar")
    ]
)
