-- Read only, local Excel probe. Pass one disposable absolute XLSX path.
-- Standard `open` grants access more reliably than `open workbook` on this Mac.
-- A repair prompt is a blocked route. Inspect/dismiss it; do not silently repair.
on run argv
  set probeFile to (POSIX file (item 1 of argv)) as alias
  set probeName to name of (info for probeFile)
  tell application "Microsoft Excel"
    if exists workbook probeName then error "Refusing a workbook already open with this name"
    with timeout of 20 seconds
      open probeFile
    end timeout
    if not (exists workbook probeName) then error "Workbook did not open normally; inspect Excel for a recovery prompt"
    set wb to workbook probeName
    try
      set ws to worksheet 1 of wb
      set resultText to "Excel " & version & " | " & probeName & linefeed
      repeat with address in {"A4", "A5", "C5", "E6", "O6", "Q6", "P7", "Q7"}
        set targetCell to range address of ws
        set resultText to resultText & address & " | " & (value of targetCell as string) & " | font RGB " & (color of font object of targetCell as string) & linefeed
      end repeat
      close wb saving no
      return resultText
    on error errorMessage number errorNumber
      close wb saving no
      error errorMessage number errorNumber
    end try
  end tell
end run
