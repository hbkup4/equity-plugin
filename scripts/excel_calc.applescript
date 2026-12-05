-- Opens a workbook in desktop Microsoft Excel, forces a full calculation, saves, closes.
on run argv
  set p to item 1 of argv
  tell application "Microsoft Excel"
    set display alerts to false
    open POSIX file p
    set wb to active workbook
    calculate full
    save wb
    close wb saving yes
  end tell
end run
