// The installed app starts this unprivileged helper before asking Electron
// to quit. Only a clean quit commits the transaction. No shell or root access.
import AppKit
import CryptoKit
import Darwin
import Foundation

private let fm = FileManager.default
private let applications = fm.homeDirectoryForCurrentUser.appendingPathComponent("Applications")
private let installed = applications.appendingPathComponent("GenOffice.app")
private let bundleID = "com.genoffice.app"
private let parent = getppid()

private enum Failure: Error { case invalid, busy, swap }

private func run(_ path: String, _ args: [String]) throws {
    let p = Process()
    p.executableURL = URL(fileURLWithPath: path)
    p.arguments = args
    p.standardInput = FileHandle.nullDevice
    p.standardOutput = FileHandle.nullDevice
    try p.run()
    p.waitUntilExit()
    guard p.terminationStatus == 0 else { throw Failure.invalid }
}

private func version(_ app: URL) throws -> String {
    let info = try Data(contentsOf: app.appendingPathComponent("Contents/Info.plist"))
    let plist = try PropertyListSerialization.propertyList(from: info, format: nil) as? [String: Any]
    guard plist?["CFBundleIdentifier"] as? String == bundleID,
          plist?["CFBundleExecutable"] as? String == "GenOffice",
          let value = plist?["CFBundleShortVersionString"] as? String,
          value.range(of: #"^\d{1,8}\.\d{1,8}\.\d{1,8}$"#, options: .regularExpression) != nil
    else { throw Failure.invalid }
    return value
}

private func validate(_ app: URL, expected: String) throws {
    guard app.resolvingSymlinksInPath().path == app.path,
          try version(app) == expected else { throw Failure.invalid }
    try run("/usr/bin/codesign", ["--verify", "--deep", "--strict", app.path])
}

private func verifyZip(_ zip: URL, target: String, signature: String) throws {
    let keyFile = installed.appendingPathComponent("Contents/Resources/release-key.json")
    let keys = try JSONDecoder().decode([String: String].self, from: Data(contentsOf: keyFile))
    guard zip.resolvingSymlinksInPath().path == zip.path,
          let raw = Data(base64Encoded: keys["ed25519"] ?? ""),
          let sig = Data(base64Encoded: signature) else { throw Failure.invalid }
    let key = try Curve25519.Signing.PublicKey(rawRepresentation: raw)
    let data = try Data(contentsOf: zip, options: .mappedIfSafe)
    let digest = Data(SHA512.hash(data: data)).base64EncodedString()
    let message = "GenOffice macOS arm64 v1\n\(target)\n\(data.count)\n\(digest)\n"
    guard key.isValidSignature(sig, for: Data(message.utf8)) else { throw Failure.invalid }
}

private func exchange(_ staged: URL) throws {
    guard renamex_np(installed.path, staged.path, UInt32(RENAME_SWAP)) == 0 else { throw Failure.swap }
}

private func running() -> Bool {
    NSRunningApplication.runningApplications(withBundleIdentifier: bundleID).contains {
        !$0.isTerminated && $0.bundleURL?.path == installed.path
    }
}

private func launch(_ argument: String) throws {
    try run("/usr/bin/open", [installed.path, "--args", argument])
}

private func install() throws {
    let args = CommandLine.arguments
    guard args.count == 4, let id = UUID(uuidString: args[1]),
          id.uuidString.lowercased() == args[1],
          args[0] == installed.appendingPathComponent("Contents/Helpers/GenOfficeUpdater").path,
          NSRunningApplication(processIdentifier: parent)?.executableURL?.path ==
            installed.appendingPathComponent("Contents/MacOS/GenOffice").path
    else { throw Failure.invalid }
    let work = applications.appendingPathComponent(".genoffice-update-" + args[1])
    let staged = work.appendingPathComponent("GenOffice.app")
    let target = args[2]
    let previous = try version(installed)
    let attrs = try fm.attributesOfItem(atPath: work.path)
    guard work.resolvingSymlinksInPath().path == work.path,
          installed.resolvingSymlinksInPath().path == installed.path,
          attrs[.ownerAccountID] as? UInt32 == getuid(),
          attrs[.posixPermissions] as? Int == 0o700,
          target.compare(previous, options: .numeric) == .orderedDescending,
          !fm.fileExists(atPath: staged.path) else { throw Failure.invalid }
    var keepBackup = false
    defer { if !keepBackup { try? fm.removeItem(at: work) } }
    let zip = work.appendingPathComponent("Update.zip")
    try verifyZip(zip, target: target, signature: args[3])
    try run("/usr/bin/ditto", ["-x", "-k", zip.path, work.path])
    try validate(staged, expected: target)
    try validate(installed, expected: previous)
    try fm.removeItem(at: zip)

    // EOF alone (a crash, a cancelled save prompt, or a superseded
    // download) never authorizes an installation.
    try FileHandle.standardOutput.write(contentsOf: Data("ready\n".utf8))
    _ = readLine()
    guard fm.fileExists(atPath: work.appendingPathComponent("commit").path) else { return }
    for _ in 0..<300 {
        if kill(parent, 0) == -1 && errno == ESRCH { break }
        usleep(100_000)
    }
    guard kill(parent, 0) == -1 && errno == ESRCH && !running() else { throw Failure.busy }

    do {
        try validate(staged, expected: target)
        guard try version(installed) == previous, !running() else { throw Failure.busy }
        try exchange(staged)
        keepBackup = true
        try validate(installed, expected: target)
        try launch("--genoffice-update-ready=" + args[1])
        let ready = work.appendingPathComponent("ready")
        for _ in 0..<450 {
            if let value = try? String(contentsOf: ready, encoding: .utf8),
               let pid = pid_t(value), pid > 1, pid != parent {
                // Check the actual renderer host's lifetime, independent of
                // Launch Services refreshing its running-applications cache.
                sleep(1)
                if kill(pid, 0) == 0 {
                    keepBackup = false
                    return
                }
                break
            }
            RunLoop.current.run(until: Date(timeIntervalSinceNow: 0.1))
        }
        throw Failure.invalid
    } catch {
        // Never swap a live app out from under the user. If the new
        // process is still starting, retain the previous bundle for recovery.
        guard !running() else { return }
        if keepBackup {
            try exchange(staged)
            keepBackup = false
        }
        try validate(installed, expected: previous)
        try launch("--genoffice-update-failed")
    }
}

do {
    try install()
} catch {
    NSLog("GenOffice update stopped: %@", String(describing: error))
    exit(1)
}
