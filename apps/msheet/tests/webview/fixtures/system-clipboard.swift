import AppKit
import Foundation

struct SavedClipboard: Codable {
    var changeCount: Int
    var items: [[String: Data]]
}
enum ClipboardTestError: Error { case incompleteSnapshot, changedByAnotherApplication, failedWrite, restoreMismatch }

let arguments = CommandLine.arguments
let operation = arguments[1], location = URL(fileURLWithPath: arguments[2])
let marker = arguments[3], board = NSPasteboard.general
func readItems() throws -> [[String: Data]] {
    return try (board.pasteboardItems ?? []).map { item in
        try Dictionary(uniqueKeysWithValues: item.types.map { type in
            guard let data = item.data(forType: type) else { throw ClipboardTestError.incompleteSnapshot }
            return (type.rawValue, data)
        })
    }
}
if operation == "save" {
    let items = try readItems()
    let saved = SavedClipboard(changeCount: board.changeCount, items: items)
    try PropertyListEncoder().encode(saved).write(to: location, options: .atomic)
    try FileManager.default.setAttributes([.posixPermissions: 0o600], ofItemAtPath: location.path)
} else {
    let saved = try PropertyListDecoder().decode(SavedClipboard.self, from: Data(contentsOf: location))
    let belongsToTest = board.string(forType: .string)?.hasPrefix(marker) == true
    if operation == "restore" {
        // Leave a newer user/application clipboard alone. Before the first
        // test write there is also nothing to restore.
        if belongsToTest {
            let items = saved.items.map { fields in
                let item = NSPasteboardItem()
                for (type, data) in fields { item.setData(data, forType: NSPasteboard.PasteboardType(type)) }
                return item
            }
            board.clearContents()
            if !items.isEmpty && !board.writeObjects(items) { throw ClipboardTestError.failedWrite }
            if try readItems() != saved.items { throw ClipboardTestError.restoreMismatch }
            print("restored")
        } else {
            print("unchanged")
        }
    } else if operation == "write-external" {
        guard belongsToTest || board.changeCount == saved.changeCount else { throw ClipboardTestError.changedByAnotherApplication }
        board.clearContents()
        guard board.setString(marker + "\t5\t=B9+4", forType: .string) else { throw ClipboardTestError.failedWrite }
    } else if operation == "assert-owned" {
        if !belongsToTest && board.changeCount != saved.changeCount { throw ClipboardTestError.changedByAnotherApplication }
    } else if operation == "inspect" {
        guard belongsToTest else { throw ClipboardTestError.changedByAnotherApplication }
        // Return only type names, never the user's original clipboard data.
        let types = (board.types ?? []).map(\.rawValue)
        print(String(data: try JSONEncoder().encode(types), encoding: .utf8)!)
    }
}
