#!/usr/bin/env python3
"""Export .pptx or .docx to PDF with native macOS PowerPoint or Word, without prompts.

  export.py deck.pptx out.pdf [--shot DIR]
  export.py paper.docx out.pdf [--shot DIR]

Steps: check the package (a broken one would raise the repair prompt),
clear any dialog left from earlier runs, copy the file into Office's
own sandbox container (outside it the app asks for file access), open,
save as PDF, close without saving, copy the PDF out. One export at a time,
guarded by a lock. On a timeout it clears dialogs and tries once more.
"""
import argparse, fcntl, shutil, subprocess, sys, time, uuid
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from check_pptx import check
from ppt_unblock import APPS as UNBLOCK_APPS, osa, unblock

APP_NAMES = {k: v[0] for k, v in UNBLOCK_APPS.items()}

BOX = Path.home() / 'Library/Group Containers/UBF8T346G9.Office/ppt-export'


# app key -> (application, document class, save-as-PDF command)
APPS = {
    '.pptx': ('powerpoint', 'presentation', 'save presentation "{name}" in (POSIX file "{pdf}") as save as PDF'),
    '.docx': ('word', 'document', 'save as document "{name}" file name "{pdf}" file format format PDF'),
}


def tell(app, cmd, timeout):
    out, err = osa(f'with timeout of {timeout} seconds\ntell application "{APP_NAMES[app]}" to {cmd}\nend timeout',
                   timeout=timeout + 15)
    if err:
        raise RuntimeError(err)
    return out


def once(kind, src, pdf, name):
    app, doc, save = APPS[kind]
    tell(app, f'open POSIX file "{src}"', 120)
    # Office returns from `open` before the document is ready for `save`.
    for _ in range(60):
        if name in tell(app, f'get name of every {doc}', 30):
            break
        time.sleep(1)
    else:
        raise RuntimeError(f'{name} did not open')
    try:
        tell(app, save.format(name=name, pdf=pdf), 240)
    finally:
        tell(app, f'close {doc} "{name}" saving no', 60)


def main():
    a = argparse.ArgumentParser()
    a.add_argument('src', type=Path)
    a.add_argument('pdf', type=Path)
    a.add_argument('--shot', help='save window captures here if the app stays blocked')
    a = a.parse_args()

    kind = a.src.suffix.lower()
    if kind not in APPS:
        sys.exit(f'only {", ".join(APPS)} are supported')
    app = APPS[kind][0]
    errs, _ = check(a.src)
    if errs:
        sys.exit(f'package errors, {APP_NAMES[app]} would ask to repair:\n  ' + '\n  '.join(errs))

    BOX.mkdir(parents=True, exist_ok=True)
    with open(BOX / '.lock', 'w') as lock:
        fcntl.flock(lock, fcntl.LOCK_EX)
        if not unblock(app, a.shot):
            sys.exit(f'{APP_NAMES[app]} is blocked by a dialog this script will not press; see --shot captures')
        tag = 'export-' + uuid.uuid4().hex[:8]
        src, pdf = BOX / f'{tag}{kind}', BOX / f'{tag}.pdf'
        shutil.copy2(a.src, src)
        try:
            for attempt in (1, 2):
                try:
                    once(kind, src, pdf, src.name)
                    break
                except (RuntimeError, subprocess.TimeoutExpired) as e:
                    print(f'attempt {attempt}: {e}', file=sys.stderr)
                    unblock(app, a.shot)
                    if attempt == 2:
                        raise
            if not pdf.exists() or pdf.stat().st_size == 0:
                sys.exit(f'{APP_NAMES[app]} produced no PDF')
            a.pdf.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(pdf, a.pdf)
        finally:
            src.unlink(missing_ok=True)
            pdf.unlink(missing_ok=True)
    print(a.pdf)


if __name__ == '__main__':
    main()
