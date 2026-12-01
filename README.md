# Snap Count

Count stock with your laptop camera. Hold an item up to the webcam, capture a photo, and an AI model names the item. It uses Claude if you have Claude Code, or a free open-source model that runs on your laptop if you don't. You type how many there are, and it goes on a list. When you're done, download an Excel sheet with a photo, name and quantity for every item.

It runs entirely on your own computer: a small Python server and a page in your browser.

## How it works

1. The browser page shows the live webcam feed.
2. When you capture, the photo is saved on your computer.
3. The app asks an AI model to look at the photo and suggest a name, a category and a rough count. That's [Claude Code](https://claude.com/claude-code) if it's installed, otherwise a local model in [Ollama](https://ollama.com).
4. You check the name, enter the real quantity and unit, and add it to the list.
5. **Download Excel sheet** builds an `.xlsx` file with one row per item, with the photo embedded in the row.

## Requirements

- **Python 3.9 or newer**
- **One AI option** to name items. Pick either:
  - **Claude Code** (needs a Claude subscription). See below.
  - **Ollama** (free, no account). See [Without Claude Code](#without-claude-code-free-local-model).
- **A webcam** and a browser that allows camera access on `localhost`, such as Chrome or Firefox.

### Claude Code

Sign in to Claude Code. The app finds it in either place:
  - the `claude` command on your `PATH`, or
  - the copy bundled with the Claude Code extension for VS Code (`~/.vscode/extensions/anthropic.claude-code-*/resources/native-binary/claude`).

Naming items uses your Claude Code account. No API key is needed.

### Without Claude Code (free local model)

[Ollama](https://ollama.com) runs open-source vision models on your own laptop. Nothing is sent online.

1. Install Ollama from [ollama.com/download](https://ollama.com/download). On Linux:
   ```bash
   curl -fsSL https://ollama.com/install.sh | sh
   ```
2. Download the default model, which is about 3 GB:
   ```bash
   ollama pull qwen2.5vl:3b
   ```
3. Run the app as usual. If Claude Code isn't installed, it uses Ollama by itself. The terminal shows which one it picked.

To force Ollama even when Claude Code is installed:

```bash
SNAPCOUNT_ENGINE=ollama python3 app.py
```

Things to know:

- Needs about 8 GB of RAM. It works without a graphics card, just slower.
- The first photo is slow while the model loads. Later photos take a few seconds with a graphics card, or 10–60 seconds without one.
- It's less accurate than Claude, especially at reading small labels. You can always fix the name by hand.
- With 16 GB RAM or a good graphics card, a bigger model names things better: `ollama pull qwen2.5vl:7b`, then run with `SNAPCOUNT_OLLAMA_MODEL=qwen2.5vl:7b`.

## Setup

1. Get the app and its Python packages:
   ```bash
   git clone https://github.com/nivednivu1997/snap-count.git
   cd snap-count
   pip install -r requirements.txt
   ```
   On Ubuntu or Debian, `pip install` may stop with "externally-managed-environment". Install the packages with apt instead:
   ```bash
   sudo apt install python3-openpyxl python3-pil python3-qrcode
   ```
2. **Only if you don't have Claude Code:** install Ollama and download the free model.
   - Linux:
     ```bash
     curl -fsSL https://ollama.com/install.sh | sh
     ollama pull qwen2.5vl:3b
     ```
   - Windows or Mac: install Ollama from [ollama.com/download](https://ollama.com/download), then run this in a terminal:
     ```bash
     ollama pull qwen2.5vl:3b
     ```

   Check it worked with `ollama list`. You should see `qwen2.5vl:3b` in the list.

## Run

```bash
python3 app.py
```

The app opens **http://127.0.0.1:8765** in your browser. Allow camera access when the browser asks. Press **Ctrl+C** in the terminal to stop it.

## Use your phone's camera

The app still runs on the laptop. The phone just opens it in its browser and takes the photos.

1. Connect the phone to the same Wi-Fi as the laptop.
2. On the laptop, start the app in phone mode:
   ```bash
   python3 app.py --phone
   ```
3. The terminal shows a link and a QR code. Scan the QR code with the phone's camera, or type the link into the phone's browser.
4. Tap **Take photo**. The phone's camera app opens. Take the photo and confirm it.
5. Enter the quantity and tap **Add to list**, as on the laptop.

Things to know:

- The phone doesn't show a live preview. Phone browsers only allow that on secure (https) sites, so the app opens the camera app instead.
- The link contains a secret key. Others on the same Wi-Fi can't open the app without it. Don't share the link.
- The phone remembers the key, so you only need to scan once. The key stays the same each time you start phone mode. To change it, delete `data/phone_key.txt`.
- The laptop and phone see the same list. You can download the Excel sheet from either one.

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
| Phone key | `data/phone_key.txt` (only made in phone mode) |

These folders are in `.gitignore`, so your inventory never gets committed.

Normally the server listens only on `127.0.0.1`, so other devices on your network can't reach it. In phone mode it listens on your Wi-Fi too, but only a device with the secret key can use it. Traffic between phone and laptop isn't encrypted, so use phone mode only on a Wi-Fi network you trust. Photos leave your computer only when Claude Code sends them to Claude to name the item. With Ollama, photos never leave your computer.

## Settings

Set these as environment variables before running `app.py`:

| Variable | Default | What it does |
|---|---|---|
| `SNAPCOUNT_ENGINE` | `auto` | `claude`, `ollama`, or `auto`. `auto` uses Claude Code if it's installed, otherwise Ollama. |
| `SNAPCOUNT_OLLAMA_MODEL` | `qwen2.5vl:3b` | Ollama model to use. It must be able to read images. |
| `SNAPCOUNT_MODEL` | `haiku` | Claude model that names items. `haiku` is fastest, at about 6–8 seconds per photo. Use `sonnet` for parts that are hard to recognise. |
| `SNAPCOUNT_PHONE` | not set | Set to `1` for phone mode. Same as `--phone`. |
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
| "No AI found to name items" | Neither Claude Code nor Ollama is set up. Follow [Without Claude Code](#without-claude-code-free-local-model). |
| "Ollama isn't running" | Start the Ollama app, or run `ollama serve` in another terminal. |
| "The model … isn't downloaded" | Run the `ollama pull` command shown in the message. |
| "Couldn't reach the app" | The server stopped. Run `python3 app.py` again. |
| Phone says "No access" | Open the link or scan the QR code from the laptop's terminal. Typing the address without `?key=…` isn't enough. |
| Phone can't load the page at all | Check both are on the same Wi-Fi. Guest networks often block devices from reaching each other. On Linux, the firewall may block it: run `sudo ufw allow 8765/tcp`. On Windows, allow Python when the firewall asks. |
| No QR code in the terminal | Install the `qrcode` package: `pip install qrcode`, or on Ubuntu `sudo apt install python3-qrcode`. You can also type the printed link into the phone instead. |
| Port 8765 already in use | An older copy is still running. Stop it, or change `PORT` near the top of `app.py`. |

## Files

| File | Purpose |
|---|---|
| `app.py` | Local web server: saves photos, asks Claude Code or Ollama to name items, stores the list and builds the Excel file |
| `index.html` | The page you use in the browser: camera, form and list |
| `requirements.txt` | Python packages: `openpyxl` for Excel, `Pillow` for photo thumbnails, `qrcode` for the phone-mode QR code |
