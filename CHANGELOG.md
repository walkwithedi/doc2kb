# Changelog

Releases follow VERSION; merging a version change to main publishes v<version> (.github/workflows/release.yml).

## 2.10.1

- Incremental runs find changed files much faster in folders with many files: what changed is decided by the file system modification and change times only, without opening any file. Before, each run opened every document for its own time, once to list the changes and once more to convert, and started `pdfinfo` for every PDF. Documents in an archive are decided by the archive's times and are not unpacked for it. Newly copied and edited files are found as before; the document time shown in the md is unchanged. A document whose own time is later than both file system times (a wrong clock, a time recorded without its zone) no longer counts as changed because of it. SPEC, "Which time decides".

## 2.10.0

- Source files whose content is not all in the Markdown are packed, as they are, into `<name>_sources_YYYYMMDD-HHMM.zip` (`_原文件_` in Chinese) in the output folder: documents with pictures, drawn shapes, charts or SmartArt, PDFs with almost no text, attachments that were not read, sheets cut off at the row limit, failed conversions and formats the tool cannot read (`.msg`, `.vsd`, `.7z`, `.rar`). The source folders are kept, and `list.csv` names the md each file belongs to and why it was taken. More than about 1 GB makes several zips. On by default for folder batches, chosen files and incremental tasks; `--no-sources`, `-S` in incremental runs and "Collect source files" on the page turn it off. Library calls with a `writer` are unchanged. SPEC 3.10.
- When packing fails, the conversion stands and the next run into the same output folder packs the files.
- Pictures in a PDF are counted when pictures are not exported; before, the count was always 0.
- The page names an empty icon, so browsers no longer ask the service for one that does not exist.
- Two PDFs without a text layer are no longer taken for copies of each other, and one of the same name in another folder no longer counts as moved.
- Chosen files with the same name from different folders are told apart by their folder. Before, two identical ones were both left out.
- New result lines `STAT sources`, `STAT sources_failed` and `SOURCES<TAB>n<TAB>total`; `--scan-only` adds the time to `LEGACY` lines. An unfinished merged run started by an earlier version starts again from the first batch.

## 2.9.1

- Security: files attached to a PDF are saved one by one, by number, to a path doc2kb chooses. Before, `pdfdetach -saveall` wrote them under the names in the PDF, and a crafted name could lead outside the temporary folder and overwrite a file (CVE-2026-131842 and the earlier flaw fixed in poppler 24.03). This holds with every poppler version, the one in the Windows package included. Versions 2.7.0 to 2.9.0 are affected. The name is used for display only, without its folders; at most 1000 files are saved from one PDF, the rest are listed. SPEC 3.5.

## 2.9.0

- Upgrade and Roll back work on Windows, on the page and with `--upgrade` / `--rollback`. Files in use cannot be renamed there, so a separate process puts the new version in place after the service has quit, starts it again at the same address, and restores the folder when something fails; the steps are in `tool_upgrade.log`. Upgrade module 1.3; a release may be up to 400 MB unpacked. SPEC "Upgrade in place" and 8.4 item 23c.
- `doc2kb-v<version>-windows.zip`: a release zip for Windows that brings Python and poppler, so nothing has to be installed and PDF works at once. `文档转知识库.bat` uses the Python in it first. `scripts/windows_bundle.py` builds it from pinned versions checked by SHA-256. Upgrading it with the plain zip keeps the Python and poppler that are there.
- `doc2kb_web.log` always holds everything from DEBUG up, from the service and from the conversions it runs: versions, tools found, each document, external commands and full errors. File names and paths are in it, no document text. A log over 5 MB is set aside at the next start; three older ones are kept. `--log-level` sets what goes to stderr, as before.
- "Save logs as zip" in the page's "⋯" menu saves the logs and a description of the environment.

## 2.8.1

- `文档转知识库.bat`: the same entry for when .pyw files do not open with Python; it finds Python 3.8 or later through `py -3` or `python` and starts the interface with pythonw, or says how to install Python. The release zip carries it.
- doc2kb.html opened as a file (double-clicked instead of started by the tool) says so and names the launcher for Windows and Linux, instead of a loading error.

## 2.8.0

- Windows 10 / 11 with Python 3.8 or later, standard library only, from the same folder. SPEC 8.4 item 23c.
- The incremental command-line mode is now `doc2kb_inc.py`, the same on Linux and Windows: options (short, long and dash forms), messages in both languages, watermark, done and retry lists, volumes, output names, the `_watch.log` lines and exit codes are those of the earlier `doc2kb.sh`. `doc2kb.sh` with arguments only starts it with every argument unchanged, so crontab lines keep working; the browser interface's incremental tasks run it directly. The help shows a Task Scheduler (`schtasks`) example beside the crontab one.
- `文档转知识库.pyw`: the Windows double-click entry of the browser interface, run by pythonw without a console.
- The browser interface on Windows: paths with `\` and the drive roots in the folder browser, "Open output folder" in Explorer, messages without a console in a message box, the language from the Windows display language when no locale variable is set, and Cancel through CTRL_BREAK to the run's process group, then the whole process tree. The converter and `doc2kb_inc.py` take CTRL_BREAK as an interrupt, so their temporary folders are removed.
- Upgrade in place is not offered on Windows: the page's Upgrade panel, `--upgrade` and `--rollback` explain how to unpack the new release over the folder. A release must now also carry `doc2kb_inc.py`; the release zip adds it and `文档转知识库.pyw`.
- CI runs the unit tests on Windows (Python 3.8) as well; `tests/test_inc.py` covers `doc2kb_inc.py` run directly, `tests/test_windows.py` the Windows branches.

## 2.7.0

- Attachments are converted, not only listed. Objects embedded in docx (also legacy workbooks and documents and OLE packages, which earlier left a "could not be opened" note), pptx (after their slide), xlsx (after their sheet), doc (the `ObjectPool` storages) and ppt (after the slide that refers to them), mail attachments (a zip archive's documents, an attached mail as one attachment instead of merged into the body) and files attached to a PDF (through `pdfdetach`) go through the same parsers as files of their own, by their real type. SPEC 3.5.
- Placement by length: up to `--attach-max-chars` characters (default 20000; `doc2kb.sh -a N`, a field beside the option on the page) the text is inlined with demoted headings; longer text goes to its own file, `attachments/<document>-<n>-<attachment>.md` (`附件/` in Chinese; merged and incremental runs below `attachments/<merged name>/`), linked from the text. Pictures in attachments are counted, not exported. Nesting stops after 3 levels and at 100 MB, with a note in place.
- Every document with attachments has a list: name, size, type and result (inlined, own file, same as an earlier one, not opened with the reason, nested too deep, not read).
- The same attachment is written out in full once per run: within a document as before, and across documents after duplicate documents were removed, so a kept document never points to a dropped one; the other places point to the first, and a copy's own file is not kept. Fingerprints count an attachment by its content, wherever it was written. SPEC 3.6.
- The option "Expand embedded Excel" is now "Read attachments" and stays on by default; off (`--no-inline`, `-E`), attachments are only listed. An unfinished merged run started by an earlier version starts again from the first batch, as for any other option change.

## 2.6.0

- The browser page is redesigned; the endpoints, the token, the heartbeat and the upgrade flow are unchanged. A title bar with a 中 / EN switch (the service's language stays the default), light and dark themes, Help, a "⋯" menu holding Upgrade and Roll back, and Quit. A task bar under the title shows what runs, the current document, N of M and Cancel.
- Folder batch in three steps (source, files, output); steps 2 and 3 open after the scan and the headings no longer carry "1. 2. 3." numbers. A summary on the right shows source, ticked files, output and mode, with the start button "Convert N documents". The output mode is two option cards (merge into one md, one md per document); "Files per batch" notes that 0 means no batches. The result card adds converted, duplicate and failed counts and the character count.
- Incremental tasks are cards with a status dot: green when the task has run, grey when it has not, yellow when its source folder is missing.
- Duplicate clean-up shows three stages (dry run, check the report, clean up) and states the backup name `<file>.bak-<date>-<time>`; clean-up still needs a dry run that found duplicates.
- Confirmations open in the page instead of the browser's confirm box. Every text exists in both languages; a missing one is reported in the browser console. Switching tabs keeps each tab's state.
- After an upgrade or a roll-back the page also reloads when the service is back on another version, so a restart quicker than the page's check no longer leaves the page waiting.
- `tests/ui.test.js` (Playwright, development only) covers the steps, the run summary, a conversion, the tab state, the task cards, the clean-up gate, both languages, the themes and the 360 px and 1366×768 layouts; `tests/upgrade.test.js` opens Upgrade from the menu and confirms in the page.

## 2.5.0

- Visio drawings: `.vsdx`, `.vsdm`, the stencils `.vssx`, `.vssm` and the templates `.vstx`, `.vstm` are converted. One section per page in the drawing's page order (background pages marked); one line per shape with its text (group children included, field values kept, the master's text when the shape has none); labelled shape data as `label: value` without hidden rows; connections whose two ends have text as `A → B (connector text)`; pictures exported like slide pictures. A stencil without pages is read master by master. The document time and authors come from the core properties. SPEC 3.4b.
- The legacy binary Visio `.vsd` is listed under "need a new format first" with `.msg`; the report asks to save it as `.vsdx`. The browser page's notes on legacy formats name `.msg` and `.vsd`.

## 2.4.1

- The upgrade module copy is version 1.1: files unpacked or copied by an upgrade get 755 or 644 by whether the owner may run them, less the bits the process umask clears (as unzip and cp do), instead of those modes unchanged; with the usual umask 022 nothing differs. TOOL_UPGRADE_VERSION names 1.1 and the new SHA-256.

## 2.4.0

- Upgrade in place: the browser page has Upgrade beside Quit. A release zip or its unpacked folder is chosen by click, drag and drop or keyboard (a folder is zipped by the page); the check shows current version → new version, the CHANGELOG entries between the two, the files kept and any extra files, and calls out a downgrade or reinstall. The confirm button reads Upgrade to vX.Y.Z; stage text is shown while it runs, with the buttons disabled, and a running task is waited for. Afterwards the server starts again on the new version with the same port and token and the page reconnects. Roll back to previous version swaps back. The path does not change, so desktop links keep working.
- Command line: `doc2kb_web.py --upgrade ZIP|FOLDER` (shows the check and asks; `--yes` skips the question) and `--rollback`; `doc2kb.sh` passes them through.
- A release is refused, with the reason and the folder unchanged, when its top folder is not `doc2kb`, its version cannot be read, a program is missing, an entry has `..`, an absolute path, a symbolic link or a device file, it unpacks to more than 200 MB or 5000 entries, or the folder above is not writable; a failure part-way restores the folder. An uploaded zip is written only to the system temporary folder and removed afterwards; the new endpoints check the token, Host and Origin; no task can start while an upgrade runs.
- New files: `tool_upgrade.py`, an unchanged copy of the upgrade module (the version it came from and its SHA-256 are in `TOOL_UPGRADE_VERSION`; `scripts/check_repo.py` compares the copy with it, CI with the master copy), and `upgrade-keep.txt` (`doc2kb_web.log`). All three are in the release zip. walkwithedi/doc2kb#9.

## 2.3.0

- The launcher is renamed from `双击运行.desktop` to `文档转知识库.desktop`, matching `Name[zh_CN]`, so it can be sent to the desktop next to other tools' launchers without a name clash. Its content and the `%k` + `readlink -f` lookup are unchanged; the not-found message and the page's closing notice name the new file. A link placed on the desktop earlier stops working and has to be sent to the desktop again from the tool folder. The release zip carries the new file. walkwithedi/doc2kb#8.

## 2.2.1

- The READMEs end with a Feedback section giving the maintainer's feedback address. The sensitive-data scanner allows that one full address (PUBLIC_ADDRESSES) and still reports every other e-mail address. walkwithedi/edi-lab#206. No change to the converter.

## 2.2.0

- Folder batches run in batches of `--batch-size` files (default 1000; 0 = one batch). The report is written after each batch instead of after each document, and each batch's texts leave memory when it ends, so the time per document no longer grows with the size of the run.
- Merged mode with more than one batch writes one volume per batch, `<name>-01.md`, `<name>-02.md`, …, and `<name>-index.md` naming the volume of each document. Duplicates and the fingerprint file are handled across all batches; one batch still gives the single `<name>.md`.
- A cancelled merged run keeps its finished batches in `.doc2kb_work/` in the output folder and continues from them when started again: unchanged batches are kept, changed ones are done again in place, new files form new batches. `--force` starts again.
- Library: with more than one batch the `writer` is called once per volume.
- Incremental runs (`doc2kb.sh`, incremental tasks): `-b N` sets the files per batch (default 1000); more files give dated volumes and an index. A second run on the same day never reuses the name of earlier volumes; a run interrupted earlier that day continues with its first unfinished batch. Started by the browser interface, the script passes the converter's progress lines on as they come; cron output is unchanged.
- Browser interface, incremental tasks: the page shows "task k of n" even for a single task, and under it the batch and document being converted.
- Browser interface: "Files per batch"; progress shows the batch; with every file ticked the list is not sent and requests may be up to 32 MB; long file lists are built in steps; in merged mode the choice reads "continue an unfinished run" or "start again from the first batch". Reloading the page shows the running or latest task again in its tab, with its settings, progress, cancel button and result.

## 2.1.0

- Reads the legacy binary Office formats of Office 97 and later: `.xls` (sheets, shared strings, numbers, dates, formula text), `.doc` (paragraphs, tables, field results) and `.ppt` (the text of every slide in order). Pictures are not exported from them. Password-protected files and files from before Office 97 are listed as failed with the reason. `.msg` is still listed under "need a new format first".
- Legacy Office files take their document time from the summary information.
- Library: `doc_authors(path)` returns the author and last-modified-by recorded in a document.

## 2.0.0

- The browser interface covers everything the dialogs did: **Chosen files**, **Incremental tasks** (add, edit, delete, preview, run ticked or all; the first run's number of days is set on the page; task names stay unique; changing a task's output folder is confirmed because the watermark stays in the old folder) and **Duplicate clean-up** (dry run with its report, then a confirmed clean-up with a backup).
- `doc2kb.sh` without arguments starts the browser interface. The zenity dialogs are removed and zenity is no longer needed. The command-line mode, its options and exit codes and the tasks file are unchanged.
- Cancelling stops the running program and every program it started.
- Values from requests are logged escaped.

## 1.2.0

- Browser interface: `doc2kb_web.py` serves `doc2kb.html` on 127.0.0.1 with a one-time token, started by the desktop launcher `双击运行.desktop`. It offers folder batch: choose folders in a folder list, scan, untick files, choose options, follow the progress, cancel, and read the result and report. Pictures are off by default; the output folder defaults to `<source>/_doc2kb` (`_知识库` in Chinese). Only the current run's report is shown, a cancel states what was written, and files that cannot be processed are listed while the rest are converted. The dialogs and the command line are unchanged.

## 1.1.0

- Library use: `build_parser()` returns every command-line option, and `run_batch()` / `run_files()` take an optional `writer` that replaces the merged or per-document output while the date filter, duplicate handling, fingerprint file, archives and report run as usual. SPEC.md, section 5.6, describes the interface. The command line is unchanged.

## 1.0.0

First release as a project of its own.

- Converts Word (.docx), Excel (.xlsx, .xlsm), PowerPoint (.pptx), PDF and mail (.eml) into Markdown: one merged file with an index (default), or one file per document. Headings, tables, embedded workbooks and the position of every picture are kept.
- Reads zip and tar archives like folders, up to three levels deep, unpacking into a private temporary folder that is removed after the run.
- Files with identical bytes are parsed once and files with identical text are kept once; the report lists every duplicate.
- doc2kb.sh: desktop dialogs (folder batch, chosen files, incremental tasks) and an incremental command-line mode for cron, with a watermark and a text-fingerprint file so moved folders are not filed twice. doc2kb_dedup.py cleans duplicates out of output written before the fingerprint file existed.
- English and Chinese messages and output labels.
- Python 3 standard library only; poppler-utils for PDF, zenity for the dialogs and ImageMagick for contact sheets are optional.
