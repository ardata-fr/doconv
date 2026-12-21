set indocx to POSIX file "%s"
set opdf to POSIX file "%s"
set showMarkup to %s

-- Only the document opened here is touched: another one may be open, by the
-- user or by another session, and would be the active one.
set wasRunning to application "Microsoft Word" is running
set theDoc to missing value

try
  tell application "Microsoft Word"
    set theDoc to open file name indocx
    try
      theDoc
    on error
      error "Word could not open the document, it may be damaged."
    end try
    repeat with aField in (get fields of theDoc)
      update field aField
    end repeat
    repeat with toc in (get tables of contents of theDoc)
      update toc
    end repeat
    repeat with toc in (get tables of figures of theDoc)
      update toc
    end repeat
    -- the PDF shows tracked changes and comments as the window does
    set theView to view of active window of theDoc
    set show revisions and comments of theView to showMarkup
    set revisions view of theView to revisions view final
    save as theDoc file format format PDF file name opdf
    close theDoc saving no
  end tell
on error errMsg number errNum
  if errNum is -1712 then
    error "Word did not answer in time: it is probably showing a dialog, left open for you to answer."
  end if
  try
    tell application "Microsoft Word" to close theDoc saving no
  end try
  quitIfUnused(wasRunning)
  error errMsg number errNum
end try

quitIfUnused(wasRunning)

on quitIfUnused(wasRunning)
  if not wasRunning then
    tell application "Microsoft Word"
      if (count of documents) is 0 then quit
    end tell
  end if
end quitIfUnused
