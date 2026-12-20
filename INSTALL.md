# Script Modes: setup on a Mac

You do this once. It takes about 15 minutes.

You'll need Word for Mac version 16.88 or later for the keyboard shortcuts (check with Word > About Word). The ribbon buttons work on older versions too.

## 1–2. Hosting (already done)

The add-in is hosted at https://hnettleton.github.io/script-mode/ and `manifest.xml` already points there.

## 3. Install it in Word

1. Quit Word.
2. In Finder, choose **Go → Go to Folder…** and paste:
   `~/Library/Containers/com.microsoft.Word/Data/Documents/`
3. If there's no folder named `wef` there, create one. Copy your edited `manifest.xml` into `wef`.
4. Open Word and open a document made from **Script Template.dotx**.
5. Go to **Home → Add-ins** (on some versions, **Insert → Add-ins → My Add-ins**) and pick **Script Modes**. A **Script** tab appears on the ribbon.

## Shortcuts

| Action | Mac | Windows / web |
|---|---|---|
| Next mode | ⌘⌥⇧ → | Ctrl+Alt+Shift+→ |
| Previous mode | ⌘⌥⇧ ← | Ctrl+Alt+Shift+← |
| Character … Scene Heading | ⌘⌥⇧ 1–7 | Ctrl+Alt+Shift+1–7 |

Mode order: 1 Character, 2 Parenthetical, 3 Dialogue, 4 Action, 5 Lyric, 6 Song Title, 7 Scene Heading.

The first time you press a shortcut that Word or macOS already uses, Word asks which one should win. Word remembers your choice.

## Typing flow

Return moves Character → Parenthetical → Dialogue. In Dialogue and Action, Return starts another line of the same kind. Press Return on an empty line to move on: Dialogue → Action → Character.

## Notes

- The add-in switches between the styles in Script Template. A document that wasn't made from the template won't have those styles, and the panel will tell you so.
- If you change the files on GitHub later, remove the add-in and add it again, or restart Word, so it picks up the new version.
- In Word on iPad, add-ins can't use keyboard shortcuts.
