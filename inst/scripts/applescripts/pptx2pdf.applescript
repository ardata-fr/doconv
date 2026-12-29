set indocx to POSIX file "%s"
set opdf to POSIX file "%s"

-- Only the presentation opened here is touched, designated by its name:
-- another one may be open, by the user or by another session, and would be
-- the active one.
set AppleScript's text item delimiters to "/"
set fileName to last text item of (POSIX path of indocx)
set AppleScript's text item delimiters to ""
set wasRunning to application "Microsoft PowerPoint" is running

-- Just launched, PowerPoint answers before it can export a whole
-- presentation: the PDF would hold one slide, or none.
if not wasRunning then
  tell application "Microsoft PowerPoint" to launch
  repeat 120 times
    try
      tell application "Microsoft PowerPoint" to count of presentations
      exit repeat
    end try
    delay 0.5
  end repeat
  delay 5
end if
set opened to false

try
  tell application "Microsoft PowerPoint"
    if exists presentation fileName then
      error "A presentation named " & fileName & " is already open in PowerPoint, close it first."
    end if
    open indocx
    set opened to true
    save presentation fileName in opdf as save as PDF
    close presentation fileName
    set opened to false
  end tell
on error errMsg number errNum
  if errNum is -1712 then
    error "PowerPoint did not answer in time: it is probably showing a dialog, left open for you to answer."
  end if
  if opened then
    try
      tell application "Microsoft PowerPoint" to close presentation fileName
    end try
  end if
  quitIfUnused(wasRunning)
  error errMsg number errNum
end try

quitIfUnused(wasRunning)

on quitIfUnused(wasRunning)
  if not wasRunning then
    tell application "Microsoft PowerPoint"
      if (count of presentations) is 0 then quit
    end tell
  end if
end quitIfUnused
