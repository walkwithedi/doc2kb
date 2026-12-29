# doc2kb: documents to a Markdown knowledge base

**Point it at a folder of office documents and get back Markdown an AI assistant can actually search:** one merged file with an index, or one file per document.

- **Zero dependencies.** Python 3.7+ standard library only: no pandoc, LibreOffice, python-docx, openpyxl or python-pptx. Copy it to an offline machine and it runs.
- **Keeps what matters.** Headings, tables, the position of every picture and the attachments (embedded objects, mail and PDF attachments) survive the conversion.
- **Files things once.** Identical copies, including ones inside zip and tar archives, are parsed once. Moved or renamed folders don't produce duplicates.
- **Set it and forget it.** An incremental mode for cron converts only what changed since the last run.
- **Several ways to use it.** Run it in the browser (double-click the launcher), from the command line, or import `doc2kb_core.py` as a library.

Supports `.docx` `.xlsx` `.xlsm` `.pptx` `.pdf` `.eml`, the legacy `.doc` `.xls` `.ppt`, Visio `.vsdx` (with `.vsdm` `.vssx` `.vssm` `.vstx` `.vstm`), plus archives. Messages and output labels can be English or Chinese.

[中文说明](README.zh-CN.md)

## Files

| File | What it is |
| --- | --- |
| `doc2kb_core.py` | the converter: parsing, extraction, picture export and output. Command line with options for everything, no interface code. |
| `doc2kb.sh` | entry script: without arguments it starts the browser interface; with arguments it runs the incremental command-line mode `doc2kb_inc.py`, for cron |
| `doc2kb_inc.py` | the incremental command-line mode (Python, the same on Linux and Windows); on Windows run it directly, for the Task Scheduler |
| `doc2kb_web.py`, `doc2kb.html` | browser interface: a local web service (127.0.0.1 only) and its page: folder batch, chosen files, incremental tasks, duplicate clean-up |
| `文档转知识库.desktop` | desktop launcher for the browser interface |
| `文档转知识库.pyw` | double-click entry of the browser interface on Windows (run by pythonw, no console) |
| `文档转知识库.bat` | the same entry for when .pyw files do not open with Python: finds Python 3.8 or later (`py -3`, then `python`) and starts the interface with pythonw |
| `doc2kb_dedup.py` | removes sections from a merged or incremental file whose text is already in other output files, after a folder was moved or renamed |
| `SPEC.md` | the behaviour contract: inputs, outputs and edge cases, for rebuilding or understanding the design |
| `tool_upgrade.py`, `TOOL_UPGRADE_VERSION` | the upgrade module (in-place upgrade and roll-back), an unchanged copy of a shared master; `TOOL_UPGRADE_VERSION` names its version |
| `upgrade-keep.txt` | files an upgrade carries over to the new version, one relative path a line |

## Requirements

- Python 3.7 or newer, standard library only.
- Optional, each feature is skipped with a message when missing:
  - `pdftotext`, `pdfimages`, `pdfinfo` (poppler-utils): PDF; `pdfdetach`: files attached to a PDF
  - a web browser: the browser interface only
  - `montage` (ImageMagick): contact sheets only
- Run `doc2kb.sh` with bash, not sh.
- Windows 10 / 11, nothing to install: `doc2kb-<version>-windows.zip` brings Python and poppler (64-bit). Unpack it and double-click `文档转知识库.bat`; unpack first, it does not run from inside the zip.
- Windows 10 / 11 with the plain zip: Python 3.8 or later (the official installer, with pythonw.exe). Double-click `文档转知识库.pyw` (or `文档转知识库.bat` when .pyw files do not open with Python) for the browser interface and run `python doc2kb_inc.py` for the incremental mode; bash is not needed. PDF needs the Windows build of poppler: unpack it and add its `bin` folder to the PATH environment variable (`pdftotext -v` in a command prompt shows the version); without it PDFs are skipped with a note as before.

Get it from [Releases](../../releases) (`doc2kb-<version>.zip`) or clone this repository.

## Language

Messages and the labels written into the output (headings, notes, table headers) are English or Chinese. `doc2kb.sh` follows `DOC2KB_LANG` (en or zh), else the locale: a `zh` locale gives Chinese. `doc2kb_core.py` takes `--lang en|zh` (default `DOC2KB_LANG`, else en). Chinese labels and file names stay fixed between versions, so existing output folders and fingerprint files keep working.

## Usage

### Browser

Double-click `文档转知识库.desktop` (on Windows `文档转知识库.pyw` or `文档转知识库.bat`), or run `./doc2kb.sh` without arguments (or `python3 doc2kb_web.py`). The page opens in the browser with four tabs; switching tabs keeps each tab's state:

- **Folder batch**, in three steps: 1 choose the source folder (type the path or use "Browse…"), optionally a date, and press "Scan"; 2 untick the files you do not want; 3 check the output folder (default `<source>/_doc2kb`, `_知识库` in Chinese), the output mode (merge into one md, or one md per document) and the options. Steps 2 and 3 open after the scan. The summary on the right shows source, ticked files, output and mode, with the start button "Convert N documents". The result shows converted, duplicate and failed documents and the character count, the summary and the report; "Open output folder" opens it.
- **Chosen files**: add documents or archives from one or more folders and start; they are always converted again (you are asked before md files of the same name are replaced).
- **Incremental tasks**: each task is a card with its source → output folder and last run, and a status dot (green: has run, grey: not run yet, yellow: source folder missing). Add, edit and delete tasks (name, source folder, output folder), preview them, run the ticked ones or all. A task that never ran takes the documents changed in the last N days (default 30, set on the page). Tasks live in `~/.config/doc2kb/watch_tasks.conf`, the same file earlier versions used. While a task runs the page shows which task, its batch and the document being converted.
- **Duplicate clean-up**, in three stages shown at the top: dry run (read only), check the report, clean up. "Clean up" becomes available only after a dry run that found duplicates; the original is backed up first as `<file>.bak-<date>-<time>`.

`.msg` and `.vsd` files are listed, not converted; with "Collect source files" on they are packed as they are.

"Read attachments" (on by default) converts the attachments inside documents: objects embedded in docx, pptx, xlsx, doc and ppt files, mail attachments (zip archives and attached mails included) and files attached to a PDF (needs `pdfdetach` from poppler-utils). Each document lists its attachments with what became of each. An attachment of up to 20000 characters (set beside the option) is written into the text where it sits; a longer one becomes its own file, `attachments/<document>-<n>-<attachment>.md` (`附件/` in Chinese; in merged mode below `attachments/<merged name>/`), linked from the text. The same attachment is written out in full once per run; other places point to it. Attachments inside attachments are converted up to 3 levels deep; pictures in attachments are counted, not exported. Unticked, attachments are only listed.

**Collect source files** (on by default): some content cannot become text, such as pictures, drawings made of shapes, charts, scans, attachments that could not be read and formats the tool cannot read. The documents concerned are packed as they are into `<name>_sources_<date>-<time>.zip` in the output folder, in their source folders, with `list.csv` naming the md each belongs to and why it was taken. Documents whose text has everything are not taken; a document with nothing but small icons, dividers or repeated logos counts as such. More than about 1 GB makes several zips; earlier zips are never removed. When packing fails the conversion stands, and the next run into the same folder makes up for it. Vector drawings inside a PDF cannot be recognised.

Large folders are converted in batches ("Files per batch", default 1000; 0 = one batch), so tens of thousands of documents run at a steady pace. In merged mode each batch becomes a volume, `<name>-01.md`, `<name>-02.md`, …, with `<name>-index.md` naming the volume of each document; duplicates are found across all batches. A cancelled merged run keeps its finished batches: start it again with the same folders and options and it continues with the first unfinished batch (or choose "Start again from the first batch"). Reloading the page shows the running or latest task again with its settings, progress and result.

While a task runs, a bar under the title shows what runs, the current document, N of M and Cancel. Confirmations (replacing md files, deleting a task, cleaning up, quitting during a task) open in the page. The page has a 中 / EN switch (the service's language is the default), a light and a dark theme, and Upgrade and Roll back in the "⋯" menu.

Pictures are not exported unless "Export images" is ticked. The service listens on 127.0.0.1 only, with a one-time token in the address, and exits a few seconds after the last page is closed; "Quit" stops it at once. A run in progress is finished first. Paths are chosen in a folder list the service provides, not with the browser's file picker, because conversions need the real paths. To keep the launcher on the desktop, put a link to it there (right-click it in the file manager and send it to the desktop), not a copy. Since 2.3.0 the launcher is called `文档转知识库.desktop` instead of `双击运行.desktop`, so it no longer clashes with other tools' launchers on the desktop; a link placed on the desktop earlier stops working and has to be sent to the desktop again from the tool folder. The service logs to `doc2kb_web.log` next to it (or `~/.cache/doc2kb/` when that folder is read-only).

### Incremental command line (cron)

```bash
# first run: set the watermark, take the last 30 days
./doc2kb.sh -s SOURCE -o OUTPUT -d 30

# every later run: only what changed since the last run
./doc2kb.sh -s SOURCE -o OUTPUT
```

cron example (every day at 18:30, absolute paths):

```
30 18 * * * /home/user/tools/doc2kb.sh -s /home/user/Documents -o /home/user/tools/output/wd >> /home/user/tools/output/wd/cron.out 2>&1
```

Options (each long option has a one-letter short form; type the short ones):

| Option | Effect |
| --- | --- |
| `-d N` | documents changed in the last N days (window) |
| `-t DATE` | from `YYYY-MM-DD` or `"YYYY-MM-DD HH:MM"` |
| `-i` / `-I` | export / do not export pictures (default: text only, faster) |
| `-E` | do not convert attachments; only list them |
| `-a N` | an attachment longer than N characters becomes its own file (default 20000) |
| `-S` | do not collect source files into a zip |
| `-x SUFFIX` | output name suffix (default `incremental`, `增量` in Chinese) |
| `-b N` | files per batch (default 1000; 0 = one batch); more files are written as volumes `…-01.md`, `…-02.md` with an index of all volumes |
| `-n` | only list what would be processed (dry run) |
| `-h` | help |

Exit codes: 0 done (also when nothing was new), 1 option or environment error, 2 processing failed, 3 first run without a time range.

On Windows: the tasks are kept in `<user folder>\.config\doc2kb\watch_tasks.conf` as well; the folder browser starts at the user folder and the drives; "Open output folder" opens Explorer; messages without a console (no browser, for example) appear in a message box. Put a shortcut to `文档转知识库.pyw` on the desktop (right-click, Send to, Desktop), not a copy; when double-clicking the .pyw does nothing or opens an editor, double-click `文档转知识库.bat` instead: it finds Python, or says that Python 3.8 or later is missing and how to install it (tick "Add python.exe to PATH" in the installer).

`doc2kb.sh` with arguments only starts `doc2kb_inc.py` with every argument unchanged: the options, messages, output and exit codes are the same, and `python3 doc2kb_inc.py -s SOURCE -o OUTPUT` works as well.

On Windows use `doc2kb_inc.py` and the Task Scheduler. Run once in a command prompt (with your own paths, each in full; `py -c "import sys; print(sys.executable)"` shows the folder of pythonw.exe):

```
schtasks /Create /SC DAILY /ST 18:30 /TN doc2kb-documents /TR "\"<pythonw.exe>\" \"<doc2kb folder>\doc2kb_inc.py\" -s \"<source folder>\" -o \"<output folder>\""
```

`schtasks /Query /TN doc2kb-documents` lists it and `schtasks /Delete /TN doc2kb-documents /F` removes it; each run is recorded in `_watch.log` in the output folder. On Windows the file system change time used to decide what changed is the creation time, so files newly copied in are still found.

### The converter directly

```bash
python3 doc2kb_core.py --batch SOURCE -o OUTPUT --merge   # a folder, merged into one md
python3 doc2kb_core.py --batch SOURCE -o OUTPUT --merge --batch-size 500   # volumes of 500 files
python3 doc2kb_core.py --files list.txt -o OUTPUT          # the files named in a list
python3 doc2kb_core.py report.docx -o OUTPUT --lang zh     # one file, Chinese labels
python3 doc2kb_core.py mail.eml -o OUTPUT --attach-max-chars 5000   # attachments over 5000 characters in their own file
python3 doc2kb_core.py --batch SOURCE -o OUTPUT --no-sources   # without the zip of source files
python3 doc2kb_core.py -h                                  # every option
```

Other tools can import `doc2kb_core.py` and write output of their own through `build_parser()` and the `writer` argument of `run_batch()` / `run_files()`; SPEC.md, section 5.6, describes the interface.

Besides the human summary, batch runs print `STAT<TAB>key<TAB>value` lines (new, kept, failed, written, dup, moved, chars, images, sources, sources_failed) `BATCH<TAB>k<TAB>n` at the start of each batch, and `FAILED<TAB>path` lines for scripts. SPEC.md, section 5.1a, describes batches, volumes and how an unfinished merged run continues (`--force` starts it again).

### Cleaning up duplicates after a folder move

When a subfolder is moved, renamed or copied, its files look new to the incremental mode. Their text is then recognised by the fingerprint file `.doc2kb_watch_fp` in the output folder and only their paths are listed. For an incremental file written before that file existed:

```bash
# 1. dry run: writes the report (target_dedup-report.txt) and changes nothing
python3 doc2kb_dedup.py OUTPUT/Documents_20261007_incremental.md -n

# 2. after checking the report: the original is backed up as .bak-<time>, and
#    .doc2kb_watch_fp is created so later incremental runs skip known text
python3 doc2kb_dedup.py OUTPUT/Documents_20261007_incremental.md
```

- By default the other md files in the target's folder are compared (earlier incremental files, merged full runs, one-file-per-document output); `-b FILE_OR_FOLDER` (repeatable) names others.
- Only sections whose text is identical are removed (metadata, heading levels, picture paths and whitespace are ignored); documents changed during the move stay.
- Removed sections appear in the index's "Documents moved, content unchanged" table with current path, old path and the file holding the text.
- Source documents and pictures are never touched; picture folders used by removed sections are listed in the report.
- If the file was already imported into a knowledge base, replace it there with the cleaned one.

## Upgrade

Unpack the first release into a folder of your choice that you will keep and send the launcher to the desktop from there. Later releases replace that folder's contents in place, so the path does not change and desktop links keep working.

1. Download the new release zip (or unpack it and use the `doc2kb` folder inside).
2. On the page, open the "⋯" menu, choose Upgrade, and pick or drop the zip or the folder. The check shows current version → new version, the changes between the two from CHANGELOG.md, the files kept and any extra files; a downgrade or reinstall is called out.
3. Choose Upgrade to vX.Y.Z. Stage text is shown while it runs and the buttons are disabled; a running task is waited for. The service then starts again on the new version at the same address and the page reconnects.

On the command line: `python3 doc2kb_web.py --upgrade doc2kb-vX.Y.Z.zip` or `./doc2kb.sh --upgrade doc2kb-vX.Y.Z.zip` shows the same check and asks (`--yes` skips the question).

On Windows it works the same way; the files are replaced after the service has quit, by a separate process that then starts it again, and the steps are written to `tool_upgrade.log`. If another program has a file open, the folder is restored and the message names the file. On the command line `--upgrade` and `--rollback` finish a few seconds after the command ends. Upgrading the `-windows` package with the plain zip keeps the Python and poppler that are there. From 2.8 or earlier the first upgrade on Windows is by hand: close the browser interface and unpack the new release over the folder.

- Kept: `doc2kb_web.log` and its older parts (listed in `upgrade-keep.txt`). The incremental tasks are in `~/.config/doc2kb` and their watermarks in the output folders, so they are not touched.
- Extra files: files in the tool folder that are neither on the keep list nor in the new release are listed first, not deleted, and stay with the previous version.
- Previous version: the old folder becomes the hidden `.doc2kb.上一版` next to it; only one is kept. Roll back to previous version (on the page, or `--rollback`) swaps the two; doing it again returns to the newer one.
- Nothing changes, and the reason is shown, when the chosen item is not a doc2kb release (its top folder is not `doc2kb`), its version cannot be read, a program or the launcher is missing, an entry has `..`, an absolute path, a symbolic link or a device file, it unpacks to more than 200 MB or 5000 entries, or the folder above the tool folder is not writable. A failure part-way restores the folder as it was. The page writes an uploaded zip only to the system temporary folder and removes it afterwards; a chosen folder is zipped by the page first.
- From a release without Upgrade (2.3.0 and earlier): unpack the new release elsewhere and run `python3 <unpacked folder>/tool_upgrade.py --tool-dir <tool folder> --upgrade doc2kb-vX.Y.Z.zip`; later upgrades work as above.

## Formats

- Supported: `.docx`, `.xlsx`, `.xlsm`, `.pptx`, `.pdf`, `.eml`, and the legacy binary `.doc`, `.xls`, `.ppt` of Office 97 and later (text and tables, no pictures; password-protected and older files are listed as failed).
- Visio `.vsdx`, `.vsdm`, the stencils `.vssx`, `.vssm` and the templates `.vstx`, `.vstm`: one section per page in the drawing's page order (background pages marked), one line per shape with its text (shapes inside groups too, field values kept, text inherited from the master when the shape has none), the shape data rows with a label as `label: value` (hidden rows left out), the connections whose two ends have text as `A → B (connector text)`, and the pictures. A stencil without pages is read master by master.
- `.msg` and the legacy binary Visio `.vsd` do not crash a run: they are listed under "need a new format first" (save `.vsd` as `.vsdx` in Visio).
- Archives: `.zip`, `.tar`, `.tar.gz`/`.tgz`, `.tar.bz2`/`.tbz2`, `.tar.xz`/`.txz` are read like folders. The documents inside appear as `pack.zip/a/report.docx` in the scan, the index and the report, and work with `--only` and incremental tasks; an archive can also be named directly (`python3 doc2kb_core.py pack.zip`). Archives inside archives are opened up to 3 levels deep. Members are unpacked into a private temporary folder that is removed when the run ends; nothing is written next to the archive and member paths never leave it. Encrypted members, members over 512 MB unpacked, more than 2 GB of documents in one archive, damaged archives and `.7z`/`.rar` (no standard-library reader) are listed as failed with the reason. Zip names written by Chinese Windows without the UTF-8 flag are decoded as GBK.
- Duplicates, within one run: files with identical bytes (SHA-256, archive members included) are parsed once, preferring a copy whose output exists, then one outside any archive, then the first path; files whose extracted text is identical are then kept once (newest document time). Both kinds are listed in the report's "Duplicate files" section and in a note at the top of the kept copy. `-D` keeps every copy. Across runs, incremental tasks skip text already filed (see above).
- Attachments: objects embedded in docx, pptx, xlsx, doc and ppt files (workbooks, documents, legacy Office files, OLE packages), mail attachments and files attached to a PDF are converted by their real type (from the content, not the extension). Each document lists them in a table (name, size, type, result). Text up to the limit (`--attach-max-chars`, default 20000) goes into the document; longer text goes to its own file under `attachments/`, linked. The same content is written out in full once per run, decided after duplicate documents were removed; the other places point to it. Nesting stops after 3 levels and at 100 MB; what cannot be read gets a note in place and its reason in the list. `--no-inline` (`-E`) only lists them.
- Source files: documents whose content is not all in the Markdown are packed as they are, with a list; SPEC.md, section 3.10, says what is taken, how it is decided and what the list holds. `--no-sources` (`-S`) turns it off.
- Merged output (index plus every text in one Markdown file) by default; one file per document as an option.
- Incremental mode keeps the time of the last successful run as its watermark; every successful run moves it. A file counts as changed by the later of its file system modification time and change time, so old files newly copied in are found; files are not opened to decide, so a folder of many files with few changes is scanned quickly.

## Development

```bash
git config core.hooksPath .githooks       # once per clone: run every check before each commit
python3 scripts/run_checks.py             # tests, repository checks, personal-data scan
```

`doc2kb_core.py` is the master copy for projects that bundle the converter. Rules for contributions: [CONTRIBUTING.md](CONTRIBUTING.md); changes: [CHANGELOG.md](CHANGELOG.md). Licence: [MIT](LICENSE).

## Feedback

Send suggestions and feedback to [hong.xie.me@outlook.com](mailto:hong.xie.me@outlook.com).
