---
name: mac-office-pdf
description: Export .pptx and .docx to PDF on macOS with the installed Microsoft PowerPoint or Word, without dialogs, file-access prompts or anyone clicking. Read this before exporting a deck or Word document to PDF, before editing a .pptx with python-pptx, and whenever PowerPoint or Word hangs on a "repair" or "grant file access" prompt. Do not use LibreOffice or QuickLook for these exports.
---

# Export Office files to PDF on macOS

Native Office export is the only way to get a PDF that matches what the author sees: LibreOffice and QuickLook substitute fonts and move shapes. Driving Office from a script has three traps, and this skill handles all of them:

- A damaged package (for example two parts named `slide22.xml` after deleting slides) makes the app show "found a problem with content, repair?". While that prompt is up, every AppleScript call hangs.
- Opening a file outside the app's sandbox raises "grant file access", which nobody can answer when the agent runs unattended.
- A leftover dialog from an earlier run blocks the next export.

## Export: one command

```bash
python3 <skill-dir>/scripts/export.py in.pptx out.pdf --shot /tmp/office-shots
python3 <skill-dir>/scripts/export.py in.docx out.pdf --shot /tmp/office-shots
```

`<skill-dir>` is the directory holding this file. The extension picks the app: `.pptx` uses PowerPoint and `.docx` uses Word. The script:

1. Checks the package with `check_pptx.py` and exits on duplicate parts, unparsable XML, relationships to missing parts, or parts without a content type. Such a file would raise the repair prompt.
2. Clears dialogs left from earlier runs with `ppt_unblock.py`. It presses only "Cancel"/"Ignore" (and their localized names). In PowerPoint's repair prompt, whose two buttons have no titles, it presses the right-hand one, which is Cancel. It never presses repair, save or delete.
3. Copies the file into the Office group container `~/Library/Group Containers/UBF8T346G9.Office/ppt-export/`, opens it there, saves a PDF, closes the copy with `saving no`, and copies the PDF out. Files inside the container never trigger the file-access prompt.
4. Holds a lock so only one export runs at a time. On a timeout it clears dialogs and tries once more.

Do not:

- `open -a "Microsoft PowerPoint" file` or `activate` the app. That brings windows to the front and opens paths outside the container.
- Quit or force-quit PowerPoint or Word. The user may have their own documents open; the script closes only the copy it opened.
- Run several exports in parallel.

If it still fails (the message says the app is blocked by a dialog):

- Look at the window captures in the `--shot` directory. They are taken with `screencapture -l <window id>` and need no extra permission.
- Press only Cancel-like buttons yourself: `ppt_unblock.py --list` (add `--app word` for Word) prints each button with its coordinates.
- If the dialog needs Save, a permission grant or a sign-in, show the user the capture and let them answer it.

Word shows a start gallery ("Open New and Recent Files") when no document is open. It has a Cancel button that does not close it, but it is an ordinary window and does not block AppleScript, so the script ignores it. The script only reads buttons in sheets, dialogs and document windows.

## Editing .pptx with python-pptx without breaking the package

- Prefer editing a slide in place to deleting it. To replace a slide, clear its shapes and draw again.
- If you must delete slides, rename the slide parts before saving, or a new slide can reuse a leftover part name:
  ```python
  lst = prs.slides._sldIdLst
  prs.part.drop_rel(sld.rId); lst.remove(sld)
  # ... add_slide etc. ...
  prs.part.rename_slide_parts([s.rId for s in lst])   # just before save
  prs.save(out)
  ```
- After copying shapes, keep `cNvPr id` unique on each slide. The checker reports duplicates as WARN.
- Run `check_pptx.py out.pptx` after every save and do not export while it reports ERROR.
- Render the exported PDF and look at every page before handing it over.

## One-time permissions

These can only be granted by a person at the machine, once:

- **Automation**: System Settings > Privacy & Security > Automation. Allow the program that runs `osascript` (your terminal or agent app) to control "Microsoft PowerPoint", "Microsoft Word" and "System Events". A missing grant shows up as osascript error `-1743`.
- **Accessibility**: same page, "Accessibility", for the same program. `ppt_unblock.py` needs it to press buttons. A missing grant shows up as `-25211`.

Report the error text to the user instead of trying to get around these prompts.

## Files

- `scripts/export.py`: the entry point.
- `scripts/check_pptx.py`: package checker for .pptx and .docx; accepts several files.
- `scripts/ppt_unblock.py`: dialog clearer. `--app word` targets Word, `--list` only lists buttons, `--shot DIR` saves window captures when still blocked.

Requirements: macOS with Microsoft PowerPoint and/or Word, Python 3 with `lxml`; `pyobjc-framework-Quartz` only for `--shot`.
