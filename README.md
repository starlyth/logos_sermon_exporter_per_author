# Logos Sermon Exporter

Bulk-export **all** of your Logos / Verbum Sermon Builder sermons in one go. Logos itself only exports one sermon at a time.

| Output | What you get |
|---|---|
| `Word/` | One `.docx` per sermon, keeping headings, bold/italic, highlights, bullets, and Bible passages and clippings with their references |
| `Markdown/` | The same sermons as plain-text `.md` files |
| `index.csv` | A spreadsheet of every sermon: title, series, passage, every date/venue/service it was preached, topics, summary, word count |

Files are named `first-preached-date - Title`, so they sort chronologically.

- **Read-only.** It takes a copy of Logos' sermon database and never changes anything in Logos.
- **Windows and Mac.** Needs only Python 3.8+, with no extra packages.

## Before you start

1. **Open Logos and let it finish syncing**, so your latest edits are on this computer.
2. **Install Python 3** if you don't have it, free from [python.org/downloads](https://www.python.org/downloads/).
   On Windows, tick **"Add python.exe to PATH"** in the installer. The launchers tell you if Python is missing.

## How to use

1. Download this repository: green **Code** button → **Download ZIP**, then unzip it anywhere (e.g. your Desktop).
2. Double-click the launcher:
   - **Windows:** `Export Sermons (Windows).bat`
   - **Mac:** `Export Sermons (Mac).command`. The first time, right-click → **Open** → **Open**, because it was downloaded from the internet.
3. In the window:
   1. **Logos folder.** This is usually filled in for you and should say *"Found N sermons"*. If not, click **Browse** and pick the folder listed below.
   2. **Save to.** Choose where the exported sermons go (default: `Documents/Logos Sermon Export`).
   3. Click **Export sermons**, wait for it to finish, then open the folder.

### Where is my Logos folder?

| System | Location |
|---|---|
| Windows | `C:\Users\<you>\AppData\Local\Logos`, or wherever you installed Logos (e.g. `D:\Logos`) |
| Mac | `~/Library/Application Support/Logos4`. In the Browse dialog press <kbd>Cmd</kbd>+<kbd>Shift</kbd>+<kbd>G</kbd> and paste that path; the Library folder is hidden by default. |

Verbum users: same places, with `Verbum` instead of `Logos`. You can pick the Logos folder itself or any folder inside it. If more than one Logos account signs in on the computer, each account is exported to its own subfolder.

## Command line (optional)

```bash
python3 logos_sermon_export.py --logos "<Logos folder>" --out "<output folder>"
```

| Option | Meaning |
|---|---|
| `--logos PATH` | Logos data folder, or a `Sermon.db` file (auto-detected if omitted) |
| `--out PATH` | Output folder (default `Documents/Logos Sermon Export`) |
| `--include-templates` | Also export sermon templates |
| `--no-gui` | Run in the terminal without opening a window |

## Notes and limitations

- Deleted sermons are skipped. Templates are skipped unless you ask for them.
- Slides are not exported, only the sermon text.
- Tested with Logos 53.1 on Windows. Mac support follows Logos' standard data location but needs more testing, so please open an issue if it doesn't find your sermons.
- This is not made by or affiliated with Faithlife. It reads Sermon Builder's local database directly, so a future Logos update could change that format.

## How it works

Sermon Builder stores sermons in a local SQLite database:

```
<Logos data folder>/Documents/<account id>/Documents/Sermon/Sermon.db
```

`Documents` holds one row per sermon (title, series, occasions, tags). `Blocks` holds the sermon's paragraphs in order. Each block has a kind (heading, bullet, passage, clipping…) and rich-text content in a XAML-like `<Run>`/`<Span>` markup. The exporter takes a read-only snapshot of the database, converts each block, and writes the `.docx` files directly with Python's standard library.

## License

[GPL-3.0](LICENSE)
