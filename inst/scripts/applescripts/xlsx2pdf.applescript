set inxlsx to POSIX file "%s"
set opdf to POSIX file "%s"

-- Only the workbook opened here is touched, designated by its name: another
-- one may be open, by the user or by another session, and would be the
-- active one.
set AppleScript's text item delimiters to "/"
set fileName to last text item of (POSIX path of inxlsx)
set AppleScript's text item delimiters to ""
set wasRunning to application "Microsoft Excel" is running
set opened to false

try
  tell application "Microsoft Excel"
    if exists workbook fileName then
      error "A workbook named " & fileName & " is already open in Excel, close it first."
    end if
    open inxlsx
    set opened to true
    set wb to workbook fileName
    -- one page wide per sheet; sheets must be addressed by index,
    -- 'repeat with ws in worksheets of wb' fails with error -50
    repeat with i from 1 to count of worksheets of wb
      set ps to page setup object of worksheet i of wb
      set zoom of ps to false
      set fit to pages wide of ps to 1
      -- no limit on the height: false and 0 are refused (error -2700)
      set fit to pages tall of ps to 9999
    end repeat
    save workbook as wb filename (opdf as text) file format PDF file format
    close wb saving no
    set opened to false
  end tell
on error errMsg number errNum
  if errNum is -1712 then
    error "Excel did not answer in time: it is probably showing a dialog, such as the repair prompt of a damaged workbook, left open for you to answer."
  end if
  if opened then
    try
      tell application "Microsoft Excel" to close workbook fileName saving no
    end try
  end if
  quitIfUnused(wasRunning)
  error errMsg number errNum
end try

quitIfUnused(wasRunning)

on quitIfUnused(wasRunning)
  if not wasRunning then
    tell application "Microsoft Excel"
      if (count of workbooks) is 0 then quit
    end tell
  end if
end quitIfUnused
