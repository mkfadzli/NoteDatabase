# NoteDatabase

NoteDatabase is a small desktop note manager built with Python and PyQt6. It supports searching, adding, editing, deleting, importing, and exporting notes through Excel workbooks.

## Features

- Dark-themed PyQt6 desktop interface
- Searchable note list
- Add, edit, and delete notes
- Import and export notes as `.xlsx`
- Optional launcher buttons for Microsoft Office apps and Notepad++
- Stores local note data outside the repository folder

## Requirements

- Python 3.10 or newer
- Windows is recommended for the Office and Notepad++ launcher buttons

Install dependencies:

```powershell
pip install -r requirements.txt
```

Run the app:

```powershell
python NoteDatabase.py
```

## Local Data

The app writes notes, settings, and logs to the user application data folder instead of the source tree.

On Windows, data is stored under:

```text
%APPDATA%\NoteDatabase\
```

Do not commit real `app_data.json`, `notes.json`, logs, executables, or backup folders. These are ignored by `.gitignore`.

## Build

Create a single-file Windows executable with PyInstaller:

```powershell
pyinstaller NoteDatabase.spec
```

The generated executable will be created under `dist/`.

