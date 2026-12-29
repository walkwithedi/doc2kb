# doc2kb: requirements specification

> Purpose: enough for another developer, or an AI, to build a functionally equivalent tool from scratch.
> It describes the behaviour contract only (what goes in, what comes out, how edge cases are handled)
> and does not prescribe a language, an interface toolkit or libraries. Any stack will do as long as
> it meets the constraints in section 1 and passes the acceptance scenarios in section 8.

---

## 1. Background and constraints

### 1.1 What it is for

Turn accumulated Office documents, PDFs and mail into a plain-text knowledge base that an AI
assistant can search and answer from.

### 1.2 Constraints

| Constraint | Meaning | Effect on the design |
| --- | --- | --- |
| No dependencies | Nothing beyond the language's standard library: no document converters, no office suite on the command line, no third-party parsing libraries | Office formats are parsed from their zip packages and XML directly |
| Plain-text output | The output is read by an AI assistant | Markdown, no HTML; pictures are separate files |
| Non-ASCII everywhere | File names, folder names and content are often Chinese; paths contain spaces and brackets | Every step must handle non-ASCII text and special characters |
| Linux desktop | Any desktop with a web browser | The browser interface is a local web service from the standard library; the command-line mode needs only bash and Python |

> The dependency rule is the strongest one. If the environment happens to have better tools, the
> implementation may use them (poppler-utils for PDF, ImageMagick for contact sheets), but it must not
> require them: without them the affected feature is skipped with a clear message.

### 1.3 Who reads the output

The text files end up in an AI assistant's knowledge base or project files. The output therefore
serves machine retrieval rather than human layout:

- plain text or light markup (Markdown) beats rich text or HTML (tags use up context without adding meaning)
- a clear structure, so a passage can be located
- an index the assistant reads first to decide which document answers a question

---

## 2. Components

Two deliverables, with separate responsibilities:

1. **Parsing engine**: parses documents, extracts content, writes the output. Callable from the command
   line, every behaviour controlled by options, no interface code. Other programs can import it.
2. **Entry script**: two ways to run
   - without arguments -> starts the browser interface (everyday manual use)
   - with arguments -> command line without any interface (scheduled runs)
3. **Browser interface**: a local web service and a page for everyday manual use (see 6.1). It runs
   the parsing engine, the entry script and the clean-up tool as child processes with their
   command-line options and holds no conversion logic.

> Why: scheduled jobs have no display and a minimal environment; an interface dependency makes them fail.
> Both entry points share one engine so the logic never forks.

---

## 3. Parsing

### 3.1 Input formats

Required: current Office formats (word processing, spreadsheet, presentation), the legacy binary Office
formats of Office 97 and later (`.doc`, `.xls`, `.ppt`, section 3.4a), PDF, and the standard mail archive
format (MIME mail, usually `.eml`).

Also required: Visio drawings in their current form (`.vsdx`, with the macro, stencil and template forms,
section 3.4b).

Explicitly **not** supported: mail clients' private binary formats (such as `.msg`) and the legacy binary
Visio format (`.vsd`). They do not crash the
run: they are recognised, skipped, and listed in the report under "need a new format first", asking the
user to save them in a current format.

> Current Office formats are zip packages of XML; the legacy ones are compound files (OLE2) holding binary
> streams. Detect the real type from the file's **magic number**, not only its extension: users rename old
> files to new extensions.

### 3.1a Archives

Material often arrives packed. Archives the standard library can read (zip; tar, also gzip, bzip2 or xz
compressed) are read **like folders**: each supported document inside is a scan item whose path is the
archive's path followed by the path inside it (`pack.zip/a/report.docx`). That path is used everywhere a
file path is: the scan list, the selection on the page, the "only these files" list, incremental bookkeeping, the
index and the report. An archive named directly on the command line stands for its documents.

- **Nested archives** are opened too, up to 3 levels.
- **Nothing is unpacked in place.** Members are copied into one private temporary folder, which is removed
  when the run ends. The member's stored path is never used to build a file path (a name with `..`, an
  absolute path or a drive letter cannot leave the folder); folders, links and devices are left out.
- **Size limits** guard against archives that unpack to enormous sizes: one member at most 512 MB unpacked,
  the documents of one archive at most 2 GB together. Members over a limit are not opened.
- **Not readable**: encrypted members, damaged archives, archives over the limits and formats that need a
  third-party tool (`.7z`, `.rar`) are listed as failed with the reason; the rest of the archive and the
  batch go on. Unsupported legacy formats (`.msg`, `.vsd`) inside an archive go to "need a new format first" as usual.
- **Names**: zip files made on Chinese Windows store GBK names without the UTF-8 flag; decode them as GBK
  so the paths are readable. Hidden entries and the `__MACOSX` folder are skipped, like hidden files.
- **Times**: a member's file system time is its time stored in the archive. For change detection
  (section 6.3) a member also counts as changed when the archive file itself changed.
- **Output names** follow the member's file name. Files outside archives get their names first, so a new
  archive with a same-named document does not rename existing output.

### 3.2 Word processing documents

Extract:

- **Heading levels.** Read the style definitions and map style id to heading level. Localised office
  suites name styles inconsistently (digits, English words, localised names); accept all of them. When no
  level can be recognised, the text must not be lost.
- **Body paragraphs**, in order.
- **Tables**, as Markdown tables. Escape the column separator inside cells, or the table breaks.
- **Picture positions.** Documents reference pictures through **two different mechanisms** (current
  drawing objects and older vector markup); support both. Some office suites default to the older one,
  and supporting only the newer one loses every picture.
- **Embedded objects** (see 3.5).
- **Content controls and wrappers.** Cover pages, tables of contents and form templates wrap paragraphs
  and tables in content controls; unwrap them or whole blocks disappear silently.
- **Nested tables in cells.** Do not read only a cell's direct paragraphs; keep the nested table's text
  (it may be flattened into one line).
- **Horizontally merged cells.** A cell spanning several columns takes that many columns, or every later
  cell shifts.
- **One copy of text boxes.** Text boxes and shapes often carry a current and a compatibility copy;
  reading both duplicates the text.
- **Both package path forms.** Relationship files may use relative paths or absolute paths inside the
  package (starting with /, as some libraries write them); accepting only one silently skips whole sheets
  or pictures.

### 3.3 Spreadsheets

- Sheet by sheet, keeping sheet names.
- Resolve the shared string table: a cell value may be an index into a string pool, not the text itself.
- Output Markdown tables with a row count.
- **Dates come back as dates.** Spreadsheets store dates as serial numbers and display them through the
  cell format; printing the raw number shows something like 46024. Tell dates, times and date-times apart
  by the format, and support the 1904 date system. Elapsed-time formats (such as [h]:mm) are not dates.

**Drop empty rows**: spreadsheets often carry thousands of formatted but empty rows that would bloat the
output. Also drop trailing columns that are empty in every row.

Cap the rows per sheet (a few thousand); truncate beyond it and say so in the text.
**Empty rows do not count toward the cap**, or leading blanks would push real data out.

Objects embedded in a worksheet are attachments (3.5).

### 3.4 Presentations

- Text and pictures of every slide.
- Slides often carry their information in pictures and only a title in text, so both are kept.
- **Detect one special case**: a slide whose chart is drawn with shapes (vector) has no bitmap to export.
  Warn "this slide may hold a chart drawn with shapes; take a screenshot", so the user does not assume the
  content is complete.
- Objects embedded in a slide are attachments (3.5).

### 3.4a Legacy binary Office files

Office 97 and later store `.doc`, `.xls` and `.ppt` as compound files (OLE2): a small file system of
sectors, a sector allocation table, a directory and a mini stream for small streams. Read it with the
standard library and take the text; the output has the same shape as for the current formats.

- **Spreadsheets** (BIFF8 workbook stream): worksheets only, in order, with their names; the shared string
  table, whose strings may be cut across continuation records; numbers in all their record forms; text
  results of formulas; booleans and error values; dates by the cell format as in 3.3, including the 1904
  system. Row cap, empty rows and empty trailing columns as in 3.3.
- **Word documents**: the main text from the piece table (pieces in single-byte or Unicode form); field
  codes dropped and their results kept; tables rebuilt from the cell marks and the table flags in the
  paragraph properties, so a cell with several paragraphs stays one cell. No heading levels, no pictures.
- **Presentations**: slides in the order of the document's slide list, found through the newest user edit
  and its persist directory, so older copies left by fast saves are not read twice; each slide's text from
  the slide and from the slide list it refers to. No pictures.
- **Not readable**: password-protected files, files from before Office 97 (Word 6/95, Excel 5/95) and
  damaged structures are listed as failed with the reason; the rest of the batch goes on.
- **Metadata**: the summary information property set gives the author, the last saved by and the last saved
  time (section 5.4).
- **Embedded objects** of Word documents and presentations are attachments (3.5).

### 3.4b Visio drawings

`.vsdx`, `.vsdm` (with macros), `.vssx`, `.vssm` (stencils) and `.vstx`, `.vstm` (templates) are zip
packages of XML like the current Office formats.

- **Pages** in the order of the drawing's page list (not the order of the part names), each with its
  number and name; a background page is marked as one. A page without text, data or connections says so.
- **Shapes** in document order, one line each, groups included: the shape's text with its field values,
  line breaks joined into one line. A shape without its own text takes the text of the master shape it is
  based on.
- **Shape data**: rows with a value and a label (or a row name) are listed under the shape as
  `label: value`; hidden rows are left out; a shape with data and no text gets a placeholder line.
- **Connections**: a connector whose begin and end are glued to shapes with text (a shape without text
  counts with the text of the group around it) gives one line `A → B`, with the connector's own text in
  brackets; such a connector is not listed again as a shape.
- **Pictures**: bitmaps and metafiles placed on a page are exported and anchored as in 4.1.
- **Stencils** without pages are read master by master.
- **Metadata**: the core properties, as for the current Office formats (sections 5.4 and 5.6).

### 3.5 Converting attachments

Documents carry attachments: objects embedded in Word, spreadsheet and presentation files, files
attached to a mail, files attached to a PDF. They often hold the substance (detail tables,
definitions, the formal document) while the body is only a frame; without them the knowledge base is
badly incomplete. Every attachment is converted with the same parsers as a file of its own and listed.

**Where attachments come from**:

| Carrier | Attachments | Where the text goes |
| --- | --- | --- |
| docx | OLE objects of the body | after the text, in order |
| pptx | OLE objects of each slide | after that slide |
| xlsx | OLE objects of each worksheet | after that sheet's table |
| doc | the storages under `ObjectPool` | in the attachment section at the end |
| ppt | the object storages of the document's object list (zlib-compressed or not) | after the slide that refers to them; others after the last slide |
| PDF | files attached to the document (`pdfdetach -list`, then `-save` one by one by number to a path of the tool's own, never `-saveall` or `-savefile`: the PDF chooses the names; at most 1000; without `pdfdetach` a gap note) | in the attachment section at the end |
| mail | attachments, an attached mail as one attachment | in the attachment section, after the list |
| zip attachment | its documents, one level down | inside the zip's own block |

**Real type** by content, not the extension: a zip package is a docx, pptx, xlsx or Visio drawing by its
parts, any other zip is an archive; an OLE container is a legacy Word, Excel or PowerPoint file by its
main stream, or an OLE package (the file inside is unwrapped and its type found again), or a container
holding a current-format file or a PDF; `%PDF` is a PDF; `.eml` is a mail. Formats the tool does not read
are listed with the reason; `.msg` and `.vsd` are listed as needing a new format first.

**Placement by length**: an attachment whose converted text is at most `--attach-max-chars` characters
(default 20000) is inlined, between a rule and a bold "Inline attachment" caption; its headings become
bold lines so they do not disturb the main outline, and its pictures are not extracted but counted. A
longer one goes to a Markdown file of its own, `attachments/<document>-<n>-<attachment>.md` (`附件/` in
Chinese; merged runs use the subfolder `attachments/<merged name>/`, so incremental files written into one
folder do not overwrite each other's), headed by the source document and the attachment name, and the
text gets a line with a link to it.

**Nesting**: attachments inside attachments are converted the same way, at most 3 levels deep (mail → zip
→ docx → its embedded workbook is the limit); deeper ones, attachments over 100 MB and attachments that
cannot be read get a gap note at their position (a "hard gap", see 5.5) and a reason in the list.

**The list**: every document with attachments ends with (or, for mail, PDF and doc, has) an attachment
section: a note on how attachments were handled, then a table of number, name, size, type and result
(inlined, own file with a link, same as an earlier attachment, not opened with the reason, nested too
deep, not read). An attachment in its own file is listed too.

**Switch**: "convert attachments" (`--no-inline` turns it off, the page has the option) is on by default.
Off, attachments are only listed with the result "not read"; mail keeps its note that the attachments
were not read and how to get them.

### 3.6 Counting attachments once

The same attachment is often referenced in several places of one document (each reference stores its own
copy in the package) and recurs in mails across forwards and replies; expanding every copy repeats the
same text many times.

- The key is the **converted text** (whitespace normalised, the heading taken from the attachment's name
  left out), not the bytes: the same attachment repackaged has different bytes but the same content.
- **Within a document** a later copy becomes one line ("this attachment has the same content as X above;
  not expanded again") instead of being dropped silently: the reader needs to know a reference is there.
- **Across a run**: after duplicate documents were removed (3.8), the kept documents are taken in
  processing order and an attachment already converted in full in an earlier document becomes a pointer
  to that document (and to its own file, if it has one); the later copy's own file is removed. Doing this
  after removing duplicate documents means a kept document never points to one that was dropped.
- Converted attachments are wrapped in HTML comments carrying their key; the content fingerprints (3.8,
  6.3) count an attachment by its key, so the same document counts the same whether its attachment is
  inlined, in its own file or a pointer.
- Runs are compared only by the fingerprints of whole documents; an attachment converted in an earlier
  run is converted again.

### 3.7 Mail

Mail is an important source: the body holds the discussion, the attachments the formal documents.

**Header fields**: from, to, cc, date, subject, as a field table. Subjects and names are often MIME encoded
words (Base64 or quoted-printable) and must be decoded, or they come out as gibberish.

**Body**: mails are nested multipart structures; walk them recursively. Prefer the plain-text part; with
only a rich-text part, reduce it to plain text (drop scripts and styles, block tags become line breaks,
decode entities). Decode by the part's declared charset and tolerate **wrong declarations**: mail often
declares one encoding and uses another, so try candidate encodings in turn.

**Attachments**: converted as in 3.5 and counted once per run as in 3.6. The attachment section below
the body holds the list (number, name, size, type, result), then the converted attachments; no section
when there are no attachments. An attached mail (`message/rfc822`) is one attachment, converted as a
mail, not merged into the body. With attachments switched off the list stays, with a note that they were
not read and how to get their content (save the attachment from the mail and convert that file).

> Why the list stays: it tells readers (including the AI) that an attachment exists, what it is called and
> what became of it, so nobody assumes the mail is complete.

**Pictures**: inline pictures and picture attachments are exported like any picture, with anchors. Mail
pictures are nearly always orphan pictures (no describing text) and are marked as such.

> **Filtering signature icons correctly**: signature logos and divider images must be dropped or they
> drown the list. **Filtering by byte size is wrong**: a 300×200 diagram may compress to under 2 KB.
> Read the **pixel size** from the image header (common bitmap formats keep width and height at fixed
> positions) and filter by that; fall back to byte size only for unknown formats.

The **mail date** is a reliable "last modified" source, on a level with document properties (no
"may be inaccurate" note). Mind the time zone: `-0000` in a mail header means "UTC, sender's zone
unknown", and some date parsers return a naive value for it; treat it as UTC explicitly before converting
to local time, or the result is off by hours.

### 3.8 Duplicate files within a run

The same document often exists in several places (backup folders, archive folders, "copy" suffixes).
Filing them all fills the knowledge base with repetition, wastes context and makes the assistant hit the
same material again and again.

**Two steps**, both before anything is written:

1. **Identical bytes, before parsing.** Hash every file (archive members included). Of a group with the same
   hash only one copy is parsed; the others are not parsed at all. Copy kept: one whose output already
   exists from an earlier run (so incremental runs keep their files), else one outside any archive, else
   the first relative path. When the kept copy fails, its identical copies are listed as failed with the
   same reason.
2. **Identical text, after parsing**, as below.

**Rule** for step 2: duplicates are files whose **extracted text** is identical, not whose bytes are. That
catches "same content, different bytes" (saved again, properties changed, packed with other settings).

The fingerprint must **normalise location information**, or no duplicate is ever found: each picture
anchor holds the copy's own mirrored path (`images/a/x/img_001.png` against `images/b/x/img_001.png`),
and in one-file mode the top heading comes from the file name. Both are **location, not content**;
replace them with placeholders before hashing.

Add the **number of pictures** to the fingerprint, so the same text with different pictures is not taken
for a duplicate.

**Which copy stays**: the newest document time; on a tie, the first relative path in sort order, so
repeated runs give the same result.

**Scope**: only the output changes; **source files are never touched** (deleted work documents cannot be
recovered, and the tool must not take that risk).

**Comparison range**: in full runs, the files of this run only. Incremental runs also compare with text
already filed (see "Across runs" in 6.3).

**Traces** (both required, the same for both steps; a group lists the copies of both kinds):

- the report lists each group: the copy kept and the copies left out, with their times
- the kept copy's text starts with "N more copies with the same content were left out: <paths>", so an
  assistant reading it knows the material exists in several places

**Switch**: on by default, with an option to keep every copy (it turns off both steps).

**Known cost**: step 2 decides after parsing, so copies with different bytes are still parsed in full and
only not written. That is inherent in judging by the text: without parsing there is no text to compare.
Step 1 removes that cost for plain copies, which are the common case.

### 3.9 PDF

PDF is a **lossy intermediate format**; warn the user clearly:

- objects embedded in the original are gone (converting to PDF drops them); files attached to the PDF
  itself are converted (3.5)
- vector graphics cannot be extracted
- heading levels are gone

If the original Office document is available, use it: converting from a PDF rebuilds the original from
a lossy copy.

PDF is still supported (sometimes there is nothing else): extract the text layer and the embedded bitmaps;
if the text layer is empty, warn "probably a scan" (the tool does no OCR).

Pictures are **counted whether or not they are exported** (`pdfimages -list`), leaving out icons, dividers and
repeated logos as in 3.10; a document full of pictures must not look like one without any. A PDF without any
text has no text to compare, so two of them are never taken for duplicates (3.8, 6.3) unless their bytes are
the same.

### 3.10 Source files to keep

Some content cannot become text here: pictures, drawings, scans, formats the tool cannot read. The
documents concerned are packed **as they are** into a zip in the output folder, so the missing part can be read
from them later without searching the source folders again.

**Taken**, each with its reason (a code and a sentence):

| Code | Meaning |
| --- | --- |
| `pictures` | the document, or an attachment in it, shows pictures. Not counted: icons (under 120 pixels both ways), dividers (under 16 pixels one way) and a picture placed 3 times or more in one document. A picture whose size cannot be read counts. Pictures in spreadsheet cells and in legacy Office files count too |
| `drawing` | a slide, a sheet or the text holds a chart, a SmartArt, a connector that joins shapes or has an arrow head, or at least 3 drawn shapes (text boxes and placeholders are none); every Visio drawing |
| `scan` | a PDF with fewer than 50 characters per page |
| `attachment` | an attachment did not reach the text: damaged, too large, nested too deep, a type the tool does not read, or attachments switched off (a mail's signature file and business cards do not count) |
| `cut` | a sheet was cut off at the row limit |
| `failed` | the conversion failed |
| `format` | a format the tool cannot read (`.msg`, `.vsd`, `.7z`, `.rar`) |
| `unknown` | the pictures could not be checked, for example a PDF without `pdfimages` |

In doubt a document is taken: one file too many costs little, a missing one means searching for it again.
Vector drawings inside a PDF cannot be recognised and are not a reason.

**Not taken**: documents whose text has everything; copies with the same bytes; copies with the same text,
unless they show other pictures than the copy kept; documents kept from an earlier run (their files were taken
by that run); in incremental runs documents that were only moved, and files packed by an earlier run
(`.doc2kb_watch_sources` in the output folder holds their hashes), so a file that fails again is not packed
again.

**The zip**: `<output name>_sources_YYYYMMDD-HHMM.zip` (`_原文件_` in Chinese) with the files under `sources/`
(`原文件/`) in their source folders and `list.csv` (`清单.csv`, UTF-8 with a byte order mark): number, file in the
zip, Markdown file, document in it (the section heading in merged mode), source path, reason codes, reason,
number of pictures, last modified, size, SHA-256, note. Characters some systems do not allow in names become
`_`; the list keeps the real path. A document inside an archive is taken out of it, as
`sources/pack.zip/a/report.docx`; when one member cannot be opened (encrypted, over the limits, damaged) the archive is
taken whole, once, and its other members are not taken again. More than about 1 GB of files makes several
zips, `…-01.zip`, `…-02.zip`, each complete with its own list. Without a file to take there is no zip. Earlier
zips are never replaced or removed; the walk skips them when the output folder lies in the source folder.

**It never harms the conversion.** Packing comes last. When it fails (disk full, output folder not writable) the
conversion stands, no unfinished zip stays, the summary, the report and `STAT sources_failed 1` say so, and
the files are noted in `.doc2kb_sources_pending`; the next run into the same output folder packs them, also
when it has nothing new to convert. The same file covers a cancelled run with one file per document. A source
file that cannot be read any more is listed in the report.

**Switch**: on by default for folder batches, chosen files and incremental tasks; `--no-sources` (`-S`) and
the page's option turn it off. Library calls with a `writer` (5.6) never pack.

---

## 4. Pictures

### 4.1 Export and anchors

- Pictures go to a separate folder that **mirrors the source folder structure**, which keeps them findable
  by project and avoids name clashes between documents.
- Spaces, brackets and full-width brackets in the mirrored path become underscores, so the path is safe in
  scripts and links. **The Markdown file name keeps the original readable name.**
- An **anchor** marks each picture's position in the text, such as
  `[Image 001: section name, see <relative path>]`
- An option skips exporting pictures: the **anchor stays**, with "image file not exported in this run"
  instead of the path, so a reader knows a picture was there.

### 4.2 Orphan pictures (heuristic)

Definition: an **orphan picture** has no text around it that describes it. Its information exists **only in
the picture**; without it the knowledge base misses that part. Conversely, when the text already lists the
fields and rules shown in a picture, the picture is redundant.

Method: look for referring phrases in the text before and after the picture ("as shown below", "see
figure", "the screen looks like this", and the Chinese equivalents). A hit means "described".

**Tell the user that this is a heuristic and can be wrong**, and:

- **never delete pictures for the user**. Export all of them; only mark likely orphans and list them first.
  Exporting costs nearly nothing; a wrong deletion loses information for good.
- typical mistake: text that says "the names contain the keywords in the picture" counts as "described"
  because it mentions the picture, yet that is exactly the picture that must be looked at (the keyword
  list exists only there).

### 4.3 Contact sheets

To browse many pictures at once, an option tiles them into a grid, each tile labelled with its number
(the same numbers as the image list, so people and an AI can refer to them).

**Tell the user the cost**: an AI usually scales an image down to a maximum long edge, so tiling shrinks
each picture by the grid density. A 4×4 sheet leaves each picture about a quarter of its long edge, and
body text in screenshots becomes unreadable. **A contact sheet is an index, not a replacement**; to have
an AI read a picture closely, give it the single picture.

### 4.4 Picture resolution for an AI

When pages are rendered as images for an AI to read, note that it scales images to a maximum long edge
(around 1500 pixels, varying by product):

- render so the page's long edge lands near that limit; more is waste (slower upload, more cost, no gain)
- use a lossless format: lossy compression rings around text edges and hurts recognition
- **do not stitch pages into long images**: scaled as a whole, each page's text blurs. One page per image
  works best.

---

## 5. Output

### 5.1 Three shapes

**Merged (default)**: the output folder gets **one** Markdown file named after the source folder:

1. first an **index part**: metadata, a document table, each document's opening text and outline
2. then the **text part**: the documents one after another, each under a top-level section heading

Headings inside each document are demoted by one level so they sit under the section heading. Each
section starts with the original path, the document's last-modified time and the extraction time.

**One file per document**: one Markdown file per source document, plus a separate index file.

> Why: merged output is easy to hand to an AI in one go; one file per document is easier to manage.
> Merged is the default because handing over is the main use.

### 5.1a Batches and volumes

A folder batch is processed in **batches** of a fixed number of files (`--batch-size`, default 1000; 0 =
one batch). Batches are taken in processing order over the files of the run, including copies left out
as identical bytes.

- **Memory and time stay flat**: a batch's texts leave memory when it ends, and the batch report is
  written after each batch, not after each document. A run of tens of thousands of documents takes time
  in proportion to its size.
- **Merged mode, more than one batch**: each batch is one **volume**, `<name>-01.md`, `<name>-02.md`, …
  (two digits, more when needed), each with the index part of its own documents, plus an **index of all
  volumes**, `<name>-index.md` (`-索引` in Chinese), that names the volume holding each document. A batch
  left without a document (all duplicates, failed or moved) gives no volume. With one batch the output is
  the single `<name>.md` as before.
- **Duplicates across batches**: duplicate handling (3.8) and the fingerprint file (6.3) run over the whole
  run after the last batch, so the result is the one an unbatched run gives; only the split into volumes
  differs.
- **Continuing an unfinished merged run**: each finished batch is saved (texts included) in a work folder
  in the output folder, `.doc2kb_work/<name>/`, with a state file listing every batch, its files and their
  size and modification time. The merged files are written at the end, and the work folder is removed
  when the run finishes. A run with the same output folder and name continues from that state:
  - a batch whose files are all still there and unchanged is kept as it is;
  - a batch with files removed, unticked or changed is done again with the files left, keeping its place
    and volume number; a batch with no file left is dropped;
  - files in no earlier batch form new batches after the last one;
  - other options (language, attachments and their length, pictures, duplicates, contact sheets) than the unfinished
    run's start again from the first batch, and `--force` always does;
  - the report says how many batches and files were kept.
- **One file per document**: the files are written as before; batches only set when the report is written
  and when memory is released. An unfinished run continues by skipping existing output as before.

### 5.2 File names

- merged: `<source folder>.md`; with more than one batch `<source folder>-01.md`, `-02.md`, … and
  `<source folder>-index.md` (5.1a)
- per document: `<source document>.md`; clashing names get a number suffix and the report gives the
  original path
- incremental: `<source folder>_YYYYMMDD_<suffix>.md`; a second run on the same day adds the time, as in
  `<source folder>_YYYYMMDD-HHMM_<suffix>.md`
- source files (3.10): `<merged name or source folder>_sources_YYYYMMDD-HHMM.zip`, with `-01`, `-02`, … when there
  are several and `_2` for a second run in the same minute
- long attachments (3.5): `attachments/<document>-<n>-<attachment>.md` (`附件/` in Chinese); in merged and
  incremental runs `attachments/<merged file name>/…`. A document removed as a duplicate takes its
  attachment files with it.

Labels inside the output (headings, notes, table headers) follow the chosen language (English or Chinese).

### 5.3 Metadata header

Each Markdown file starts with a metadata block holding:

- the source file name
- the **document's last-modified time** and **where it came from** (see 5.4)
- the extraction time
- one sentence telling "document last modified" and "extracted" apart, and saying that the authoritative
  version is given by the revision history in the text

> Why: an assistant reading the knowledge base must judge how current it is. The two times mean entirely
> different things and are easily confused without the note.

### 5.4 Three kinds of time

| Time | Source | Meaning |
| --- | --- | --- |
| document property time | metadata inside the document | how current the **content** is; copying and downloading do not change it |
| file system time | the file's modification or change time | when the **file changed on this machine**; copying refreshes it |
| extraction time | when the tool ran | when the knowledge base was made |

Rules:

- The "document last modified" in the header **prefers the document property time**; without it, fall
  back to the file system time and **say that it is unreliable** (copying may have changed it).
- In index and report tables, fallback times get a visible mark (such as `※`).
- Handle time zones: document metadata is usually stored in UTC and shown converted to local time; accept
  explicit offsets as well.
- Legacy Office files: the last saved time of the summary information, otherwise its creation time.

### 5.5 Reports and index

The **index file** (or the index part of a merged file) is what an AI reads first to decide which document
answers a question:

- a document table: name, last-modified time, original path, characters, pictures
- **sorted by document last-modified time, newest first**
- each document's opening text (the first characters, taken mechanically) and its level 1 and 2 headings
- a clear statement that opening text and headings are extracted mechanically, not summarised

**Batch report**: per document characters, tables, pictures, orphan pictures, status and original path, and
the lists: done, skipped, failed (with reason), needing a new format, excluded by date. It states the
number of volumes and the batches kept from an unfinished run (5.1a), and is written after every batch, so
a cancelled run keeps the list of what it finished.

**Image list**: per document, orphan pictures marked and listed first.

### 5.6 Library use

Other tools import the parsing engine to write output of their own while keeping its walking, filtering,
duplicate handling and reports:

- `build_parser()` returns every command-line option; a caller adds its own and parses with it.
- `run_batch(args, writer=None)` and `run_files(args, writer=None)` run a folder or named files as the
  command line does. With `writer`, the writer replaces the merged or per-document output (and the index);
  everything before it (date filter, duplicates, fingerprint file, archives) and the batch report run as
  usual.
- `writer(entries, md_dir, ts, src_root, out_name)` gets the converted documents (dicts with `rel`, the path
  below the source folder, `body`, the Markdown text, and `stat`: status, output name, characters,
  pictures, document time and its source) and returns `(path, file_of, finish)`: the main output file or
  None; a map from `rel` to the output file holding that document, which fingerprint lines name; and
  `finish(report_path)` or None, called after the summary to print the writer's own lines.
- With more than one batch (5.1a) the writer is called once per volume, with that volume's documents and
  `out_name` carrying the volume number (`<name>-01`, …); the `file_of` maps are combined and each
  `finish` is called in turn.
- `doc_authors(path)` returns `(author, last modified by)` as recorded in a document: the core properties
  of docx, xlsx, pptx and vsdx, the summary information of legacy Office files, the PDF Author entry (with
  pdfinfo) and the sender of a mail; an empty string where there is none.

---

## 6. Run modes

### 6.1 Browser interface

`doc2kb_web.py` serves `doc2kb.html`; the desktop launcher `文档转知识库.desktop` (its file name matches `Name[zh_CN]`, so it does not clash
with other tools' launchers when sent to the desktop), on Windows `文档转知识库.pyw` (run by pythonw, no
console) or `文档转知识库.bat` (for when .pyw files are not associated with Python: tries `py -3`, then
`python`, needs 3.8 or later, starts `doc2kb_web.py` with the pythonw beside it, or minimised with python when
there is none; without Python it says so and waits for a key), and `doc2kb.sh` without arguments start it. Four tabs:

1. **Folder batch**: choose the source folder -> optional date filter -> scan -> **confirm or untick
   the file list** -> output folder -> options -> run -> result
2. **Chosen files**: add documents or archives from one or more folders -> output folder -> options ->
   run -> result. Chosen files are always converted again.
3. **Incremental tasks**: manage and run incremental tasks (see 6.3)
4. **Duplicate clean-up**: run the clean-up tool on a merged or incremental md: a dry run with its
   report first; the clean-up itself only after a dry run of the same file found duplicates, with a
   confirmation that names the number of sections and the backup

The walk skips hidden folders, lock files (the office suite's temporary files) and the tool's own output
folders (or it nests into itself).

Options at least: merge, convert attachments (with the length above which an attachment gets its own
file), export pictures, contact sheets, keep every copy, collect source files (3.10).

**One failing file never stops a batch.** Record the reason in the report and continue. Failure types to
handle: damaged, encrypted, wrong format, parse error.

**Incremental skip** (folder batch): an existing output is skipped by default, with a "redo everything"
option. Skipped entries **still appear in the index and report**; otherwise after an incremental run the
summary files hold only the few new documents, the history vanishes and the user thinks the knowledge base
shrank.

- **Service**: listens on a random port of 127.0.0.1 only. The address carries a one-time token; every
  API call must send it, and the Host and Origin headers must name this server. Closing the page tells
  the service (sendBeacon); it exits a few seconds after the last page closed. A heartbeat timeout is
  only a fallback and is long enough for a page left in the background. A running task is finished
  before the service exits. Without a browser or without the page file the user is told through zenity
  or notify-send when one of them exists. Values from requests are logged escaped, so they cannot start
  log lines of their own.
- **Paths** are chosen in a folder list the service provides (or typed): conversions need the real
  paths, which a browser file picker does not give. A path typed while the list loads is kept.
- **One task at a time**, run as a child process with the same options as the command line. Progress
  comes from the converter's `[i/n]` lines and its `BATCH<TAB>k<TAB>n` lines (shown as "batch k of n");
  an incremental tasks run shows "task k of n" with its name, always, even for one task, and under it
  the batch and document of that task's conversion (until the conversion starts: that the changed
  documents are being found); the result from exit codes, STAT and FAILED lines and the reports.
- **Large folders**: the folder batch takes "files per batch" (5.1a, default 1000). When every scanned
  file is ticked the list of files is not sent (the converter finds the same files); requests may be up to
  32 MB. A long file list is built in steps so the page keeps responding, and the start button waits for
  it.
- **Reloading the page** shows the current or latest task again: its tab, the settings it ran with
  (folders and options; a folder batch is scanned again to list the files), its progress and cancel
  button while it runs, and its result once it ended.
- **Defaults**: output folder `<source>/_doc2kb` (`_知识库` in Chinese; for chosen files the folder of the
  first file), merge on, attachments converted (own file above 20000 characters), **pictures not
exported**, duplicates kept once, source files collected.
- **Only this run counts**: a report older than the run is never shown as its result; a program that
  fails shows its exit code and output.
- **Files that cannot be processed do not stop the rest**: unsupported legacy formats are listed and left out; PDF
  files are left out and listed when pdftotext is missing.
- **Confirmation** names what would be replaced: existing merged files (volumes and the index of all
  volumes included), the md files of chosen files, or the number of md files a "convert everything again"
  run replaces. In merged mode the same choice reads "continue an unfinished merged run" (default) or
  "start again from the first batch"; starting again over an unfinished run is confirmed, since its
  finished batches are deleted.
- **Cancel** interrupts the running program and the programs it started (SIGINT first, so temporary
  folders are removed) and states what is left: in merged mode no merged file, but the finished batches,
  which a later run with the same folders and options continues from (the report lists the documents
  finished before); in per-document mode the md files written so far, which a later run that
  skips existing output reuses; incremental tasks not reached do not run.
- **Page**: English or Chinese like the rest of the tool; works with the keyboard (arrow keys, Home and
  End move between tabs); status lines are announced to screen readers; light and dark colour schemes;
  no horizontal scrolling at 360 px; text from files is written as text, never as markup; nothing is
  loaded from the network.

#### Upgrade in place

The tool folder is upgraded where it is, so its path (and every desktop link to the launcher) stays the
same. The work is done by `tool_upgrade.py`, an unchanged copy of a shared upgrade module whose version and
SHA-256 are in `TOOL_UPGRADE_VERSION`; it is never edited here.

- Entry points: the page's Upgrade panel (beside Quit) and `doc2kb_web.py --upgrade ZIP|FOLDER` (shows the
  check and asks, `--yes` skips the question) and `--rollback`; `doc2kb.sh --upgrade` / `--rollback` pass
  them on.
- Check: the chosen zip or folder must have the top folder `doc2kb`, a readable `VERSION`, and
  `doc2kb_web.py`, `doc2kb_core.py`, `doc2kb_inc.py`, `doc2kb.sh`, `doc2kb.html` and a launcher. Entries with `..`, an absolute
  path, a symbolic link or a device file, more than 5000 entries or more than 400 MB unpacked, and a folder
  above the tool folder that is not writable are refused with the reason, and nothing changes. The page
  shows current version → new version, the CHANGELOG sections between the two, the kept files and the extra
  files; a lower or equal version is called out as a downgrade or reinstall.
- Apply: unpack next to the tool folder into `.doc2kb.升级中`, copy the files listed in `upgrade-keep.txt`
  (`doc2kb_web.log` and its older parts; the incremental tasks are in `~/.config/doc2kb`, outside the folder), keep execute
  bits, then rename the old folder to `.doc2kb.上一版` (only one is kept) and the new one into place. Any
  failure restores the folder. Extra files (neither kept nor in the release) stay with the previous version.
- Roll back swaps `.doc2kb.上一版` and the tool folder.
- On Windows files in use cannot be renamed. The check and the unpacking are the same; then a separate process,
  running from the system temporary folder, waits for the service to quit, moves the contents one by one
  (retrying while a file is in use), restores them on any failure, starts the service again and writes
  `tool_upgrade.log`. The restarted page shows the reason when it failed. Top folders named `win-…` (the Python
  and poppler of the Windows package) are kept when the new release has none.
- The page: a running task is waited for and no task starts meanwhile; stage text is shown with the buttons
  disabled; an uploaded zip is written only to the system temporary folder and removed afterwards; the
  endpoints check the token, Host and Origin like the others. Afterwards the server runs itself again on the
  new version with the same port and token, and the page reconnects and reloads.

### 6.2 Command-line mode

Arguments mean command-line mode, with no dependency on a desktop. It must work in a scheduler's minimal
environment without a display session. The mode is implemented once, in `doc2kb_inc.py`, so Linux and
Windows behave the same; `doc2kb.sh` with arguments starts it with every argument unchanged, and the browser
interface's incremental tasks run it the same way.

**Option names**: input methods and copying from web pages can turn two hyphens into a dash (—). They
look alike but are different characters, and parsing fails with an unclear "unknown option: —days".

Two remedies, both required:

1. **a one-letter short option for every long option**; type short options by hand
2. **turn dashes back into two hyphens** while reading the options, so mistakes still run

For the same reason, help texts and documentation show short options in examples.

### 6.3 Incremental tasks

For scheduled runs: process only documents changed "since the last run" or "in the last N days".

**Two time ranges**:

- **watermark (default)**: documents changed after the last successful run. The watermark (time of the
  last run) is stored in the output folder.
- **window**: documents changed in the last N days, ignoring the watermark.

**The watermark must be able to start itself**: if window mode did not write it, watermark mode could
never start. So **every successful run moves the watermark**; only watermark mode reads it. After one window run,
plain runs carry on by themselves.

On a first run without a watermark, do not take the whole history at once; ask the user for a starting
range (and exit with a distinct code, so a caller can start with a default range).

**Which time decides (essential)**: a file copied into the folder keeps its document property time,
which can be older than the watermark; deciding by that time would **miss newly copied files**. Use
**the later of two times**:

- file system modification time (content rewritten)
- file system change time (file copied in or moved)

so both new files in the folder and edited files are found. A document inside an archive has the
archive's times.

**Do not open files to decide**: every run checks every file of the folder, so reading the property time
(unpacking a member, starting `pdfinfo` for a PDF) would make a run with nothing new as slow as the folder
is large. The property time adds nothing here: a file is written after its content was last edited, so the
property time is the latest only when a clock was wrong or the time was recorded without its zone.

**Keep them apart**: this "detection time" is only for **filtering**; the "document last modified" in the
header remains the document property time (how current the content is).

**Boundary duplicates**: the watermark is precise to the minute, so files changed in the same minute as the
last run would be processed twice. Also record the last run's "path + change time" list and leave those out.

**Output behaviour**:

- each run merges what is new into **one** dated file; more files than one batch (`-b N`, default 1000,
  5.1a) give dated volumes `…-01.md`, `…-02.md` and an index of all volumes. A name counts as taken when
  the plain file or a first volume exists, so a second run on the same day gets the time in its name and
  never overwrites earlier volumes; a run interrupted earlier that day reuses its name and continues with
  its first unfinished batch
- started by the browser interface (environment `DOC2KB_PROGRESS=1`), the script passes the converter's
  `[i/n]` and `BATCH` lines on as they come; otherwise (cron) its output stays the short summary
- **nothing new: exit quietly**, write no empty file, exit code success. A new file in a format the tool cannot
  read, or files an earlier run could not pack (3.10), still give a zip of source files and a line saying so
- a run log records each run's mode, start, number scanned, number new, output file and duration;
  **a run with nothing new also gets a line** (to show the schedule really runs)
- each batch's report and image list are named after the batch, so the next run does not overwrite them
- on failure **the watermark does not move**; the next run retries the range and nothing is missed
- **a single file failing** (the batch itself succeeds): the watermark moves, but that file is not recorded
  as processed; it goes to a retry list and is processed again next run even though it is older than the
  watermark. After 3 failures in a row it is given up and logged; it comes back once the file changes.
  A batch left with only failing retries writes no empty incremental file, only the report.

**Across runs**: when a folder is moved or renamed, every path and change time changes, the processed
list (keyed by path) no longer matches, and the documents look new although their text is already filed.

Remedies:

- the output folder keeps a **text fingerprint file**: one line per filed document with "text fingerprint,
  original path, output file holding the text"
- the text fingerprint looks at the text only and normalises the metadata header, heading levels (demoted
  when merged), picture anchor paths and whitespace, so a single document's md and its section in a merged
  file give the same value; the file can therefore be rebuilt from earlier output
- in an incremental run, documents whose fingerprint is known are **not written again**; the incremental
  file's index lists them in a path table (current path, old path, file holding the text) and the report
  has a section for them; the moved documents get a new line so the table points to the latest location
- a batch with only such documents still writes an incremental file holding just the table, so the
  knowledge base learns where the documents went
- the decision comes after parsing, so skipped files are still parsed in full (the same cost as in 3.8)
- a separate clean-up tool removes duplicate sections from merged or incremental files made before this
  existed, by the same fingerprint, and builds the fingerprint file; it backs up the file before rewriting,
  writes a report, and never deletes source files or pictures

**Several tasks**: the browser interface keeps several incremental tasks (name, source folder, output
folder) with add, edit, delete, preview (dry run), run the ticked ones and run all. Tasks are stored as
plain text (`~/.config/doc2kb/watch_tasks.conf`, one task per line: name, source, output, separated by
tabs) for direct editing; names are unique. A task without a watermark runs with a number of days the
user sets on the page (default 30) instead of failing. Changing a task's output folder leaves its
watermark and fingerprint file in the old folder, so the page says so before saving. Each task's result
gives the meaning of its exit code and where its log is.

### 6.4 Date filter

Full runs also support "only documents changed after a date". Excluded files do not appear in the
confirmation list, but the report lists them in a section with the date used, the files and their times, so
the user can check nothing was excluded by mistake.

---

## 7. Robustness

### 7.1 Characters and paths

- non-ASCII paths and paths with spaces and brackets work throughout
- configuration and list files are tab-separated (tabs almost never occur in names)
- column separators inside Markdown table cells are escaped

### 7.2 File name encodings (must be handled, or whole batches stop)

Chinese file names copied from Windows are often GBK. Read on Linux, those non-UTF-8 bytes appear as
**surrogate characters**. Writing such a string to a UTF-8 file or to standard output raises a
"surrogates not allowed" encoding error.

Because a failed run does not move the watermark, one such file would make every later scheduled run
fail the same way.

Requirements:

1. **Keep "for opening the file" and "for display and output" apart.** Open files with the string the
   system returned; write repaired strings into output, logs and standard output.
2. **Repair path component by component.** Paths mix UTF-8 folder names with GBK file names; decoding the
   whole string with one encoding garbles it. Split at separators and repair each part.
3. Order: if the string encodes, keep it; otherwise take back the raw bytes and try the common Chinese
   encodings; replacement characters only as the last resort. A correct repair shows the real file name,
   not a row of question marks.
4. **Every write and print has a fallback**: text output tolerates encoding errors, and standard output and
   error are configured to replace what they cannot encode. That is the second line of defence: a missed
   repair shows replacement characters instead of crashing the run.

### 7.3 Shell pitfalls

If the entry script is written in a shell, mind these; in other languages the equivalent logic errors
still apply.

1. **Use a full shell (bash).** A minimal shell fails on arrays and pattern matching.
2. **"No match" exit codes**: text search tools return non-zero when nothing matches. That is a normal
   result; treating it as failure ("on error, fall back to all") triggers the fallback exactly when
   everything was filtered correctly, and incremental de-duplication then takes every file as new.

3. **Counting and empty values**: handle the output and exit code of counting commands on zero results, so
   a variable never holds several lines and breaks a numeric comparison.
4. **Pipes swallow exit codes**: when a run feeds a progress display, its result cannot come back through
   standard output; write it to an agreed temporary file. Likewise, parse machine-readable lines (such as
   `STAT<TAB>key<TAB>value`) rather than human messages, which change with the language.

### 7.4 Environment checks

Check required capabilities at start and give **clear, actionable** messages when one is missing (what is
missing, what to install, or which alternative to use) instead of failing halfway.

---

## 8. Acceptance scenarios

### 8.1 Parsing

1. Word processing: correct heading levels (several style naming conventions), complete tables, pictures
   from both reference mechanisms
2. Embedded spreadsheets are expanded inline, every sheet present
3. Embedded sub-documents are expanded recursively with demoted headings
3a. Attachments in every carrier are converted: a legacy workbook and an OLE package in a docx, objects in
    pptx, xlsx, doc and ppt (after their slide), files attached to a PDF, mail attachments including a zip
    and an attached mail (not merged into the body); `.msg` is listed as needing a new format; a fourth
    level of nesting gets a gap note; every attachment appears in the list
3b. An attachment longer than the limit is in its own file under `attachments/` (merged: under
    `attachments/<name>/`), linked from the text and the list; a short one stays in the text
4. An attachment referenced several times is expanded once, with a pointer at the other positions; across
   a run (two mails with the same attachment, also in a merged run of several volumes) it is converted in
   full once and the copy's own file is not kept; when one of two documents with the same text is dropped,
   the kept one holds the attachment in full; with attachments switched off they are only listed
5. A spreadsheet with thousands of empty rows: no empty rows and no trailing empty columns in the output
6. Presentations: text and pictures of every slide; slides drawn with shapes are warned about
6a. Mail: MIME-encoded subject decoded; rich-text-only body reduced to plain text; attachments listed and
    converted, no section without attachments; signature icons dropped, real diagrams kept;
    damaged or empty mail does not crash
6b. Duplicates: copies with the same content but different bytes are found (anchor paths and file-name
    headings normalised); the newest is kept; the same text with a different number of pictures is **not**
    a duplicate; the left-out copies' md and picture folders are removed; the report and the kept copy both
    record it; with the switch off every copy is kept
6c. Identical bytes: a copy (also one inside an archive) is not parsed; the copy outside the archive is
    kept; the report and the kept copy record it like a text duplicate
6d. Archives: documents in zip and tar.gz archives and in a zip inside a zip are converted with paths like
    `pack.zip/inner.zip/x.pptx`; a member named `../../x.xlsx` is written nowhere outside the temporary
    folder; GBK zip names are readable; encrypted members, damaged archives and `.7z` are listed as failed
    with a reason; no temporary files remain after the run
7. Legacy binary formats: `.doc`, `.xls` and `.ppt` are converted (shared strings cut across records,
   dates, formula text, a table cell with two paragraphs, field results, slides in slide-list order without
   older copies); encrypted ones are listed as failed; `.msg` and `.vsd` are listed under "need a new format
   first"
7a. Visio: pages in page-list order with a background page marked; shape text with field values, group
    children and master text; labelled shape data without hidden rows; connections as `A → B (text)`;
    pictures exported; a stencil read by masters
8. Damaged or encrypted files: no crash, listed as failed, other files unaffected

### 8.2 Output structure

9. Merged mode writes one file, index first and text after, with no heading level clashes
9a. A merged run of more batches writes one volume per batch and an index of all volumes; the documents
    and their text are those of an unbatched run, and the time per document does not grow with the run
9b. A cancelled merged run, started again, keeps its unchanged finished batches, redoes changed ones and
    adds new files as new batches
10. Every picture anchor points to a path that exists
11. With pictures skipped no picture folder is created, the anchors remain, and the image list is still
    written and says so
12. The metadata header names the time source correctly (document properties / file system with the
    unreliability note)
13. Time zones are converted correctly (UTC metadata shown as local time)

### 8.3 Incremental logic

14. A first run without a watermark explains what to do and does not take the whole history
15. After one window run, plain runs carry on
16. **A document copied in whose own time is long past is detected** (time basis check)
17. An edited file is detected
18. Repeated runs without changes exit quietly and write no empty file
19. Incremental files from successive runs **do not overlap**
20. After an incremental run, the index and report still contain the earlier documents

### 8.4 Environment and robustness

21. The command-line mode works without a desktop and with a minimal environment
22. Short and long options both work; dash forms are corrected
23. Non-ASCII paths and paths with spaces and brackets work throughout
23a. **GBK-encoded Chinese file names**: scanning, parsing, writing and printing never crash; output and
     reports show the correct names, not question marks; such a file does not affect the rest of the batch
23b. Browser interface: requests without the token or with another Host or Origin are refused; the
     service listens on 127.0.0.1 only and exits after the last page closes, never during a run;
     `doc2kb.sh` without arguments starts it
23c. **Windows** (10 / 11, Python 3.8 or later, standard library only): the same files. The incremental
     mode is `doc2kb_inc.py` (what `doc2kb.sh` runs with arguments, with the same options, messages, output
     files and exit codes), fit for the Task Scheduler; the file system change time is the creation time
     there. The browser interface takes paths with `\` and drive roots, opens the output folder in Explorer,
     shows messages without a console in a message box, keeps the tasks in `<user folder>\.config\doc2kb`,
     and cancels a run with CTRL_BREAK to its process group (taken as an interrupt, so temporary folders
     are removed), then ends the process tree. Upgrade and roll back: see Upgrade in place. The Windows
     package adds Python (`win-python`) and poppler (`win-poppler`); poppler's commands are taken from there
     first, otherwise PDF needs them on PATH
24. Large batches (dozens of documents, several folder levels, many identical names) are handled correctly;
    outputs with the same name do not overwrite each other

---

## 9. Out of scope

- **No OCR**: scans only get a "no text layer" note
- **No summarising**: the index's opening text is taken mechanically, not written by an AI
- **No deleting pictures for the user**: likely orphans are marked; all pictures are exported
- **No rich-text fidelity**: layout is not reproduced, only the information
- **No pictures inside the output text**: the output is plain text; pictures are separate files

---

## 10. Glossary

| Term | Meaning |
| --- | --- |
| orphan picture | a picture no surrounding text describes; its information exists only in the picture |
| watermark | the time of the last successful run, kept by incremental mode |
| inline | convert an attachment and put its text into the document at its position |
| anchor | the text marker of a picture's position |
| hard gap | content known to be unreadable automatically; needs a manual step |
| encoded word | non-ASCII text in a mail header encoded with Base64 or similar |
| detection time | the time used to filter incremental runs (the later of the two file system times) |
| document property time | the time recorded in the document's metadata; how current the content is |
