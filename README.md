# mac-office-pdf

An agent skill (Claude Code and other [skills](https://skills.sh)-compatible agents) that exports `.pptx` and `.docx` to PDF on macOS with the installed Microsoft PowerPoint or Word, unattended.

Scripted Office export tends to hang on dialogs nobody is there to answer: "repair this file?" after a python-pptx edit leaves a duplicate part, "grant file access" for any path outside the Office sandbox, or a prompt left over from an earlier run. This skill checks the package first, clears Cancel-type dialogs through the accessibility API, and does all file I/O inside the Office group container, so the export finishes without anyone clicking.

## What's inside

| Path | What |
|---|---|
| `skills/mac-office-pdf/SKILL.md` | The skill: when to use it, the export command, what to do when it still blocks, python-pptx rules that avoid broken packages |
| `skills/mac-office-pdf/scripts/export.py` | `export.py in.pptx\|in.docx out.pdf [--shot DIR]` |
| `skills/mac-office-pdf/scripts/check_pptx.py` | Rejects packages Office would want to repair: duplicate parts, bad XML, dangling relationships, missing content types |
| `skills/mac-office-pdf/scripts/ppt_unblock.py` | Presses only Cancel/Ignore in PowerPoint or Word dialogs; `--list` and `--shot` for diagnosis |

## Install

```bash
npx skills add enkerewpo/mac-office-pdf -g
```

Or copy `skills/mac-office-pdf/` into `~/.claude/skills/`.

## Use

```bash
S=~/.claude/skills/mac-office-pdf/scripts
python3 $S/export.py deck.pptx deck.pdf
python3 $S/export.py paper.docx paper.pdf --shot /tmp/office-shots
python3 $S/check_pptx.py deck.pptx paper.docx
```

`export.py` prints the PDF path and exits 0 on success. On failure it exits 1 with the reason: package errors, no PDF produced, or a dialog it will not press (then see the captures in `--shot`). `ppt_unblock.py` alone exits 2 when the app is still blocked.

## Requirements

- macOS with Microsoft PowerPoint and/or Word.
- Python 3 with `lxml`; `pyobjc-framework-Quartz` only for `--shot`.
- Once, at the machine: allow your terminal or agent app under System Settings > Privacy & Security > Automation (PowerPoint, Word, System Events) and Accessibility.

## License

MIT
