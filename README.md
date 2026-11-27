# GlassifyNotes

A small see-through notepad that stays on top of your other windows.

## Features

- Always on top, with no title bar or window border
- Faded when idle, clearer when you hover over it
- Paste text and images
- Save notes as Word (`.docx`) or HTML (`.html`)

## How to Run

Download the `.exe` file from this repository and double-click it. You don't need Python to run it.

## Shortcuts

| Shortcut | Action |
|---|---|
| `Ctrl + S` | Save |
| `Ctrl + Shift + S` | Save as |
| `Ctrl + V` | Paste text or an image |
| `Ctrl + Q` | Save and exit |

You can also right-click inside the note to paste.

## Good to Know

- Type the `.docx` or `.html` extension in the file name if it isn't added for you. Files not ending in lowercase `.docx` are saved as HTML.
- Word files keep text and images, but not text formatting. Images are set to 4 inches wide.
- Saved notes can't be reopened in the app.
- With `Ctrl + Q`, cancelling the save window still closes the app, and your unsaved note is lost.

## Run from Source

You need Python 3. Install the required packages:

```bash
pip install PyQt5 python-docx beautifulsoup4 Pillow
```

Then run the script, replacing `main.py` with its file name:

```bash
python main.py
```
