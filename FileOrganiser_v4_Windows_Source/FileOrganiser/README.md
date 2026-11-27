# FileOrganiser v4 — keep original subfolder option

FileOrganiser v3 builds on v2 and adds optional recursive scanning for documents inside child folders.

## Windows setup

In PowerShell, change to the extracted `FileOrganiser` directory and run:

```powershell
py -m pip install -r requirements.txt
py FileOrganiser.py
```

To build the executable, run `./Build_Windows.bat` (or double-click it). The resulting application is under `dist/FileOrganiser.exe`.

## New in v3

* **Include child folders** is checked by default. Uncheck it to scan only the selected directory.
* A new **Original subfolder** preview column shows where each document is now, including `.` for the root folder.
* Recursive scanning includes eligible files inside child directories, but does not follow Windows junctions or symbolic-link directories.
* The destination `Organised_Documents` folder at the selected root is not scanned, preventing files from being repeatedly re-organised.
* All proposed files and locations are shown for review before any move. **Edit Selected Document** lets you change destination subfolder and filename.
* The preview CSV includes the original relative source path for auditing.
* **Organise Approved Files** moves only files marked Yes. Original subfolders are left in place, even if empty, and Undo uses recorded full source and destination paths.
* Duplicate names are given numbered suffixes, rather than overwriting an existing file.

## Safety

Always test first on a **copy** of your legal and financial document collection. Preview and read the proposed locations carefully, especially any Low-confidence results. The app moves files, not copies, upon approval. Keep the source folder and the `Organised_Documents` output on the same disk for reliable Windows renames. Undo cannot restore files if you subsequently move or alter them. The most recent operation replaces the previous Undo history after confirmation.

Supported extensions: PDF, DOCX, XLSX, XLSM, XLS, CSV, TXT and common images. This application cannot understand content of scanned/image-only PDFs or images without OCR. Its classification uses simple keyword rules and is not AI document understanding. Folder names from the source are shown for context but do not automatically determine category.

## New in v4

* A **Keep original folder** Yes/No column appears immediately after **Destination folder**. Each row defaults to **No**. Double-click it to toggle, or select a row and use **Edit Selected Document** to check the option.
* **Yes** leaves the file completely untouched in its original subfolder, with its original filename. The destination suggestion is retained in the preview for reference, but is NOT applied.
* **No** means the file will be moved to its proposed destination if **Include** is also **Yes**.
* **Include = No** excludes the file regardless of the Keep setting.
* The confirmation dialog counts files to move and files kept unchanged. Exported preview CSV includes the Keep choice and effective action.
* Undo tracks only the files actually moved.
* Date: 27th Nov 2026
