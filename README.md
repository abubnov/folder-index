# Folder Index

`folder_index.py` scans a folder tree and builds a visual, interactive HTML page that lists every file
with its folder path, size, creation date and modification date. Python 3.8+ (3.12+ recommended), standard library only.

## Usage
```powershell
# Static page: writes <folder>-file-index.html and opens it
python .\folder_index.py "C:\Projects\Docs"

# Live mode: clicks open files in their apps (Word, Excel...) and folders in Explorer
python .\folder_index.py "C:\Projects\Docs" --serve

# Skip folders / files, choose the output name, do not open the browser
python .\folder_index.py . -x .git -x node_modules -x "*.tmp" -o docs-index.html --no-browser
```
Options: `-o/--output`, `--serve`, `--port` (default 8765), `--no-browser`, `-x/--exclude` (repeatable glob),
`--skip-hidden`, `--follow-links`, `--title`. Run `python .\folder_index.py -h` for help.

## Launcher: folder-index.bat
Copy `folder-index.bat` into any data folder and double-click it. It indexes the folder it is in and offers a choice:
`[1] Live mode` (the default after 15 s) or `[2] Static file` (the HTML file is written into that folder).
The launcher leaves itself and earlier `*-file-index.html` files out of the list. It finds the script through the
`SCRIPT=` line at the top: edit that line if you move `folder_index.py`.
From a console you can skip the menu: `folder-index.bat live` or `folder-index.bat static --no-browser`.

## The page
- **Folder depth**: `1 / 2 / ... / All`. Shows root files plus folder levels 1..N, and the folder tree offers
  only those levels. The **Include files from deeper subfolders** switch counts files below level N under their
  level-N folder.
- **Folder tree**: three-state checkboxes that cascade to subfolders, file counts, `only` (select just this
  folder), open folder, folder filter, All / None / Expand / Collapse.
- **Table**: Name, Folder, Type, Size, Created, Modified. Click a header to sort. Virtual scrolling handles
  100k+ files.
- **Filters**: search over names and paths (`/` key), type chips, extension dropdown.
- **File actions**: click a file to get Open file / Show in folder / Show only this folder / Copy full path /
  Copy folder path. Double-click opens the file. Programs and scripts ask for confirmation first.
- Stats cards, "Size by type" bar, CSV export, light/dark theme, Rescan button (live mode).

## Static vs live
| | Static (default) | Live (`--serve`) |
|---|---|---|
| Output | one HTML file, can be shared | page served from 127.0.0.1 |
| Open file | in the browser (file:///) | in its own application |
| Show in folder | folder listing in the browser | Explorer with the file selected |
| Rescan | run the script again | Rescan button |

The live server listens only on 127.0.0.1. Requests need a random per-run token, and only files and folders from
the scan can be opened. Stop the server with Ctrl+C.
