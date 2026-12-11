#!/usr/bin/env python3
"""Dismiss PowerPoint or Word modal dialogs through the accessibility API.

While a dialog is up ("repair this file?", "save changes?") the app stops
handling AppleEvents, so every later export hangs. This presses only buttons
that back out: "取消"/"Cancel"/"忽略"/"Ignore", or, in the repair prompt whose
two buttons carry no title, the right-hand one (取消). It never presses
repair, save or delete. Nothing is brought to the front.
"""
import argparse, subprocess, sys
from pathlib import Path

CANCEL = {'取消', 'cancel', '忽略', 'ignore'}

# One line per button: window-tag, title, description, x, y.
# Document windows hold their prompts inside "splitter group 1"; a document
# window whose title is still empty is one PowerPoint failed to open. Other
# standard windows, such as Word's start gallery with its own Cancel button,
# are not dialogs and are skipped.
LIST = r'''
on dump(el, tag)
  tell application "System Events"
    set out to ""
    try
      set els to entire contents of el
    on error
      return ""
    end try
    repeat with e in els
      try
        if role of e is "AXButton" then
          set t to title of e
          if t is missing value then set t to ""
          set d to description of e
          if d is missing value then set d to ""
          set p to position of e
          set out to out & tag & tab & t & tab & d & tab & (item 1 of p) & tab & (item 2 of p) & linefeed
        end if
      end try
    end repeat
    return out
  end tell
end dump
tell application "System Events"
  if not (exists process "@APP@") then return ""
  tell process "@APP@"
    set out to ""
    set i to 0
    repeat with w in windows
      set i to i + 1
      repeat with s in sheets of w
        set out to out & my dump(s, "sheet" & i)
      end repeat
      set wt to title of w
      if wt is missing value or wt is "" then
        set k to "untitled"
      else
        set k to "titled"
      end if
      if exists splitter group 1 of w then
        set out to out & my dump(splitter group 1 of w, "doc" & i & "-" & k)
      else if subrole of w is not "AXStandardWindow" then
        set out to out & my dump(w, "win" & i)
      end if
    end repeat
    return out
  end tell
end tell
'''

PRESS = r'''
on run argv
  set tx to (item 1 of argv) as integer
  set ty to (item 2 of argv) as integer
  tell application "System Events" to tell process "@APP@"
    repeat with w in windows
      set cands to {}
      repeat with s in sheets of w
        set cands to cands & (entire contents of s)
      end repeat
      if exists splitter group 1 of w then
        set cands to cands & (entire contents of splitter group 1 of w)
      else
        set cands to cands & (entire contents of w)
      end if
      repeat with e in cands
        try
          if role of e is "AXButton" then
            set p to position of e
            if (item 1 of p) = tx and (item 2 of p) = ty then
              perform action "AXPress" of e
              return "pressed"
            end if
          end if
        end try
      end repeat
    end repeat
  end tell
  return "not found"
end run
'''


def osa(script, *args, timeout=60):
    r = subprocess.run(['osascript', '-', *map(str, args)], input=script,
                       capture_output=True, text=True, timeout=timeout)
    return r.stdout.strip(), r.stderr.strip()


APPS = {'powerpoint': ('Microsoft PowerPoint', 'presentations'), 'word': ('Microsoft Word', 'documents')}


def responsive(app, timeout=15):
    name, docs = APPS[app]
    try:
        out, _ = osa(f'tell application "{name}" to get count of {docs}', timeout=timeout)
    except subprocess.TimeoutExpired:
        return False
    return out.isdigit()


def buttons(app):
    out, err = osa(LIST.replace('@APP@', APPS[app][0]), timeout=180)
    if err:
        print(f'button listing failed: {err}', file=sys.stderr)
    rows = []
    for line in out.splitlines():
        f = line.split('\t')
        if len(f) == 5:
            rows.append(dict(where=f[0], title=f[1], desc=f[2], x=int(float(f[3])), y=int(float(f[4]))))
    return rows


def pick(rows):
    named = [r for r in rows if r['title'].strip().lower() in CANCEL]
    if named:
        return named
    # Repair prompt: two untitled buttons side by side in an untitled document window.
    rows = [r for r in rows if r['where'].endswith('-untitled') and not r['title'] and r['desc'] in ('按钮', 'button')]
    by_row = {}
    for r in rows:
        by_row.setdefault((r['where'], r['y']), []).append(r)
    return [max(g, key=lambda r: r['x']) for g in by_row.values() if len(g) == 2]


def shots(app, d):
    import Quartz
    d.mkdir(parents=True, exist_ok=True)
    paths = []
    for w in Quartz.CGWindowListCopyWindowInfo(Quartz.kCGWindowListOptionAll, Quartz.kCGNullWindowID):
        if str(w.get('kCGWindowOwnerName', '')) == APPS[app][0]:
            p = d / f"{app}-window-{w['kCGWindowNumber']}.png"
            subprocess.run(['screencapture', '-x', '-o', '-l', str(w['kCGWindowNumber']), str(p)])
            if p.exists():
                paths.append(p)
    return paths


def unblock(app='powerpoint', shot_dir=None, rounds=3):
    """Return True when no dialog is left and the app answers AppleEvents.

    A repair prompt does not always stop AppleEvents, so dialogs are looked
    for even when PowerPoint answers.
    """
    for _ in range(rounds):
        targets = pick(buttons(app))
        if not targets:
            break
        for t in targets:
            print(f'pressing {t["title"] or "untitled"} at {t["x"]},{t["y"]} ({t["where"]})', file=sys.stderr)
            osa(PRESS.replace('@APP@', APPS[app][0]), t['x'], t['y'])
    ok = responsive(app) and not pick(buttons(app))
    if not ok and shot_dir:
        for p in shots(app, Path(shot_dir)):
            print(f'window capture: {p}', file=sys.stderr)
    return ok


if __name__ == '__main__':
    a = argparse.ArgumentParser()
    a.add_argument('--app', choices=APPS, default='powerpoint')
    a.add_argument('--shot', help='save window captures here when still blocked')
    a.add_argument('--list', action='store_true', help='only list dialog buttons')
    a = a.parse_args()
    if a.list:
        for r in buttons(a.app):
            print(r)
        sys.exit(0)
    ok = unblock(a.app, a.shot)
    print(f'{APPS[a.app][0]} ready' if ok else f'{APPS[a.app][0]} still blocked')
    sys.exit(0 if ok else 2)
