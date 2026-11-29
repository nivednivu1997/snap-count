# Snap Count

Count stock with your laptop camera. Hold an item up to the webcam, capture a photo, and Claude names the item. You type how many there are, and it goes on a list. When you're done, download an Excel sheet with a photo, name and quantity for every item.

It runs entirely on your own computer: a small Python server and a page in your browser.

## How it works

1. The browser page shows the live webcam feed.
2. When you capture, the photo is saved on your computer.
3. The app asks [Claude Code](https://claude.com/claude-code) to look at the photo and suggest a name, a category and a rough count.
4. You check the name, enter the real quantity and unit, and add it to the list.
5. **Download Excel sheet** builds an `.xlsx` file with one row per item, with the photo embedded in the row.

## Requirements

- **Python 3.9 or newer**
- **Claude Code**, signed in. The app finds it in either place:
  - the `claude` command on your `PATH`, or
  - the copy bundled with the Claude Code extension for VS Code (`~/.vscode/extensions/anthropic.claude-code-*/resources/native-binary/claude`).

  Naming items uses your Claude Code account. No API key is needed.
- **A webcam** and a browser that allows camera access on `localhost`, such as Chrome or Firefox.

## Setup

```bash
git clone https://github.com/nivednivu1997/snap-count.git
cd snap-count
pip install -r requirements.txt
```

## Run

```bash
python3 app.py
```

The app opens **http://127.0.0.1:8765** in your browser. Allow camera access when the browser asks. Press **Ctrl+C** in the terminal to stop it.

## Using it

| Action | How |
|---|---|
| Take a photo | Press **Space**, or click **Capture** |
| Add the item | Type the quantity, then press **Enter** |
| Throw away a photo | Press **Esc**, or click **Retake** |
| Fix an item | Click **Edit** on its row |
| Get the spreadsheet | Click **Download Excel sheet** |

If Claude can't name an item, or names it wrong, just type the name yourself.

### The Excel sheet

| Column | Contents |
|---|---|
| No. | Row number |
| Photo | The photo, embedded in the cell |
| Item | Item name |
| Category | Category |
| Qty | Quantity |
| Unit | pcs, box, set, pack, m, kg, L or roll |
| Notes | Your notes, such as shelf or bin |
| Counted at | Date and time the item was added |

The last row adds up the **Qty** column.

## Where your data goes

| What | Where |
|---|---|
| The list | `data/items.json` |
| Photos | `data/photos/` |
| Excel files | `exports/` (each download is also kept here) |

These folders are in `.gitignore`, so your inventory never gets committed.

The server listens only on `127.0.0.1`, so other devices on your network can't reach it. Photos leave your computer only when Claude Code sends them to Claude to name the item.

## Settings

Set these as environment variables before running `app.py`:

| Variable | Default | What it does |
|---|---|---|
| `SNAPCOUNT_MODEL` | `haiku` | Model that names items. `haiku` is fastest, at about 6–8 seconds per photo. Use `sonnet` for parts that are hard to recognise. |
| `SNAPCOUNT_NO_BROWSER` | not set | Set to `1` to start the server without opening a browser tab. |

Example:

```bash
SNAPCOUNT_MODEL=sonnet python3 app.py
```

## Troubleshooting

| Problem | Fix |
|---|---|
| Camera shows nothing | Check the laptop's camera privacy switch or key. Close other apps using the camera, then reload the page. |
| "Camera access was blocked" | Click the camera icon in the address bar, allow it, then reload. |
| "Claude Code isn't installed where this app can find it" | Install Claude Code, or install its VS Code extension and sign in. |
| "Couldn't reach the app" | The server stopped. Run `python3 app.py` again. |
| Port 8765 already in use | An older copy is still running. Stop it, or change `PORT` near the top of `app.py`. |

## Files

| File | Purpose |
|---|---|
| `app.py` | Local web server: saves photos, asks Claude Code to name items, stores the list and builds the Excel file |
| `index.html` | The page you use in the browser: camera, form and list |
| `requirements.txt` | Python packages: `openpyxl` for Excel, `Pillow` for photo thumbnails |
