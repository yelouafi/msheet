-- Optional macOS acceptance probe for a fresh production quarterly-report export.
-- Pass a disposable absolute XLSX path after E6=225.68 and F7=1600.
-- Recovery is a failure. All temporary edits are discarded; never resave fixtures.
on run argv
  set probeFile to (POSIX file (item 1 of argv)) as alias
  set probeName to name of (info for probeFile)
  tell application "Microsoft Excel"
    set beforeNames to name of every workbook
    if exists workbook probeName then error "Refusing a workbook already open with this name"
    open probeFile
    if not (exists workbook probeName) then error "Fresh export did not open normally; inspect Excel for a recovery prompt"
    set wb to workbook probeName
    try
      set ws to worksheet 1 of wb
      set resultText to "Excel " & version & " | opened directly: " & probeName & linefeed
      repeat with colorAddress in {"C5", "E6"}
        set probeAddress to contents of colorAddress
        set probeColor to color of font object of range probeAddress of ws
        if probeColor is not {0, 0, 0} then error "Expected black font at " & probeAddress
        set resultText to resultText & probeAddress & " font RGB=0,0,0" & linefeed
      end repeat
      repeat with probeCase in {{"E6", 225.68}, {"F7", 1600}, {"Q6", -296.49}, {"Q7", -4111.07}, {"O18", 31442.33}, {"P18", 44824.85}, {"Q21", 1347.56}}
        set probeAddress to (item 1 of (contents of probeCase)) as string
        set probeCell to range probeAddress of ws
        set actualValue to value of probeCell as real
        set delta to actualValue - (item 2 of (contents of probeCase))
        if delta > 0.0000001 or delta < -0.0000001 then error "Unexpected value at " & probeAddress
        set resultText to resultText & probeAddress & "=" & actualValue & linefeed
      end repeat
      set resultText to resultText & "Q21 number format=" & (number format of range "Q21" of ws as string) & linefeed
      set value of range "F7" of ws to 1500
      repeat with probeCase in {{"P7", 15100}, {"Q7", -4211.07}, {"P18", 44724.85}}
        set probeAddress to (item 1 of (contents of probeCase)) as string
        set probeCell to range probeAddress of ws
        set actualValue to value of probeCell as real
        set delta to actualValue - (item 2 of (contents of probeCase))
        if delta > 0.0000001 or delta < -0.0000001 then error "Unexpected edited result at " & probeAddress
        set resultText to resultText & "after Excel edit " & probeAddress & "=" & actualValue & linefeed
      end repeat
      close wb saving no
      if (name of every workbook) is not beforeNames then error "Open workbook list changed"
      return resultText & "Closed disposable copy without saving."
    on error errorMessage number errorNumber
      if exists workbook probeName then close workbook probeName saving no
      error errorMessage number errorNumber
    end try
  end tell
end run
