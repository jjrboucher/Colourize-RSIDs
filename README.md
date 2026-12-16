# MS Word - Colourize text based on rsidR values

**Version 2.0**

Version 2.0 was signed off on 16 December 2026. It was developed through interim builds numbered 2.0-dev.1 to 2.0-dev.6, each with its own version in the title bar, the report and the logs; version 2.0 is build 2.0-dev.6 with only its version labels changed.

## VALIDATE YOUR FINDINGS

This application assists with identifying visible text associated with Microsoft Word `w:rsidR` revision-save identifiers. Always validate findings you intend to rely on by examining the underlying OOXML: `word/document.xml` for the body, and the header, footer, note and comment parts for text held there. RSID analysis is corroborative and should not be treated as conclusive authorship attribution.

## Overview

Open a `.docx` file and the application identifies active `rsidR` values, lists them in the left pane, and shows their occurrence counts in descending order. It then asks whether to generate the RSID report, as a Word document, an HTML report or both, which helps you decide which values to colour. Colours can be assigned by hand, automatically with **Auto-colour**, or both. The document preview updates immediately.

The ribbon has three buttons: **Open Document**, **Save As...**, and **Generate Report**, which becomes **Open Report** once a report has been generated for the open document.

The application uses an **effective rsidR** rule for visible text: a run's own `w:rsidR` takes precedence; if the run does not carry one, the containing paragraph's `w:rsidR` is used. Text in a text box uses the text box paragraph's `w:rsidR`, not that of the paragraph the box is anchored to. The preview, the RSID report and the saved colourized document all use this same rule, in every part of the document.

## Parts of the document covered

From version 1.6 the application reads, previews, reports and colours the visible text in every main part of the document:

| Text | Stored in | Shown in preview and report as |
|---|---|---|
| Body paragraphs | `word/document.xml` | Body |
| Table cells | `word/document.xml` | Body – Table 1, row 2, cell 3 |
| Text boxes | `word/document.xml`, inside the paragraph that anchors the box | Body – Text box in paragraph 16 |
| Figure and table captions | The paragraph that holds the caption | Caption (Figure), Caption (Table), or Caption |
| Headers and footers | `word/header1.xml`, `word/footer1.xml` and so on | Header (section 1, default) |
| Footnotes and endnotes | `word/footnotes.xml`, `word/endnotes.xml` | Footnote 1, Endnote 1 |
| Comments | `word/comments.xml` | Comment 0 – author name |

A caption is recognised by the SEQ field that Word's **Insert Caption** creates, which also gives its label (Figure, Table, Equation or a custom label), or by the Caption style alone. Word places the caption of a floating picture inside a text box, and those captions are covered too.

## Assigning colours by hand

Select a row's colour swatch or rsidR label to open the colour picker. Manual colouring is always available, so an examiner with a colour-vision deficiency can choose colours they can tell apart. A colour picked by hand always takes priority over an automatic colour.

- **Reset** steps back one level. A hand-picked colour returns to the automatic colour while Auto-colour is on, otherwise to no colour. An automatic colour is removed, and Auto-colour leaves that value uncoloured until Auto-colour is turned off and on again or another document is opened. While Auto-colour is on, two clicks of Reset therefore remove a hand-picked colour completely.
- **Clear All** removes every colour, manual and automatic, and turns Auto-colour off.

## Auto-colour

Tick the **Auto-colour** checkbox (below the rsidR pane header) to give every rsidR value that has no hand-picked colour an automatic colour. Untick it to remove the automatic colours; hand-picked colours stay. Turning Auto-colour off and on again also colours any values you had reset. Auto-colour stays on when another document is opened and is applied to that document too.

Automatic colours are worked out from the rsidR value itself:

- the hue comes from an MD5 hash of the rsidR value, so similar values do not get similar colours;
- the colour is darkened until it has at least 4.5:1 contrast against a white page (the WCAG level for body text);
- the same rsidR value gets the same colour in every document and every session.

Automatic colours differ by hue alone, and with many rsidR values some will look alike; two values can occasionally get the same colour. Identify values by their hexadecimal value, not by colour, and pick colours by hand for the values that matter to your analysis.

## rsidR pane, scrolling, and filtering

The rsidR pane includes a persistent vertical scrollbar. Use the scrollbar or mouse wheel to move through all active values. Occurrence counts include every part of the document. The filter box can also locate a specific rsidR value; filtering does not remove or change colour assignments. Auto-colour applies to every value, including values hidden by the filter.

The status bar shows how many rsidR values have a colour and, when automatic colours are in use, how many are automatic and how many are manual.

## Document preview

The preview shows the text of each part under its own heading: Body, then each header and footer, then Footnotes, Endnotes and Comments. Within a part, a bold line names each note or comment, and a bracketed note marks text in a table cell, a text box or a caption, for example *[Table 1, row 2, cell 3]*. Coloured text is shown bold in the preview only; the saved copy changes the colour and nothing else.

## Saving a colourized version

Use **Save As...** to create a colourized copy. The save dialog suggests a new name in the source document's folder, made from the source name and the UTC date and time (for example `Contract_colourized_20261212-210313.docx`), so each copy is kept with its own log. If you choose an existing file, the dialog asks before replacing it. Version 1.7 removed the Save button, which replaced the last copy saved without asking.

The application writes a copy of the package in which each part containing coloured text is replaced, and every other part is copied unchanged. The source file is not changed, and the application refuses to save over it.

After saving, a window lists the files created: the colourized document and its colourization log. It also lists the RSID report if one has been generated for the document, or says that none has been generated yet. **Open Folder** opens the folder of the colourized document, with the file selected on Windows and macOS, and closes the window. **Close** (or Esc) closes it.

From version 1.6 the save routine edits the XML structure of each part rather than matching text patterns. Each coloured run gets a direct colour that replaces any colour it already had, including a theme colour; its other formatting is kept.

Formatting changed in a later session, such as a word made bold or highlighted, is not colourized: the text keeps the colour of the session in which it was typed. The report lists these formatting edits so that a qualified examiner can examine them manually (see [Edits not colourized](#edits-not-colourized)).

Colourized copies saved with earlier versions may be missing colour:

| Saved with | Colour may be missing from |
|---|---|
| v1.3 | All text that inherits its rsidR from its paragraph |
| v1.4 and v1.5 | Paragraphs that follow an empty paragraph |
| v1.5.1 and earlier | Headers, footers, footnotes, endnotes and comments; text in text boxes, and text after a text box in the same paragraph |

Where such a copy is relied on, save it again from the original source file with the current version and keep the new colourization log.

## rsidR Report

The report can be generated in two ways: choose **Generate** in the **Generate RSID Report** window shown after a document opens (or **Not now**), or use **Generate Report** at any time, which shows the same window.

From version 2.0 that window asks which formats to write: **Word document (.docx)**, **HTML report** (a folder that opens in a web browser; see [HTML report](#html-report)), or both. Both hold the same content. The window remembers the last choice until the application is closed; the first time, only the Word document is ticked.

The save dialog suggests a name in the source document's folder, made from the source name and the UTC date and time (for example `Contract_rsid_report_20261212-210606.docx`). The HTML report goes in a new folder with `_html` added to that name (for example `Contract_rsid_report_20261212-210606_html`); if the folder exists, a number is added, so an earlier report is never written over. The report cannot be saved over the source document. After saving, a window names the Word report and the HTML report's `index.html`, with **Open Folder** and **Close** buttons.

From v1.9.1 a **Generating RSID Report** window shows a progress bar and the current step while the report is built, for example *Finding page numbers in Word: paragraph 120 of 480*. While it is open the main window takes no input: another document cannot be opened or saved and the main window cannot be closed, so the report always belongs to the open document. The window closes when the report is saved. It may stop updating for a few seconds while Microsoft Word starts.

The report is a Word document, an HTML report or both, with the same content. From v2.0 it also holds everything the examination log recorded up to v1.9.2, and no examination log is written. It opens with:

- **Examination Details**: when the report was generated and when the source document was opened and hashed, the application version, Python version, platform, computer name and operating-system user.
- **File Under Examination**: file name, path, size, SHA-256 and MD5 taken when the document was opened, and the result of hashing the file again when the report is generated. If the file changed after it was opened, the report says so and gives the new hashes; the report still describes the file as it was when opened.
- **Document Metadata**: the properties stored in `docProps/core.xml` and `docProps/app.xml`, including Last printed from v2.0.
- **Metadata Consistency Checks** (from v2.0): compares the revision number with the number of session values, total editing time with the time from created to last modified, last printed with created, author with last modified by, and each date with the time of the report, and marks each **Consistent** or **Check**. A Check is a reason to look closer, not proof.
- **Editor and Session Record Check** (from v2.0): signs that a program other than desktop Word wrote the document: no session values at all (LibreOffice, OpenOffice, TextEdit, or removed), all values 00000000 (Google Docs), `word/document2.xml`, values not starting 00 or AppVersion 00.0001 (Word Online), the fixed values 002764DB and 00506824 (Hancom Office), or another Application. The status bar also shows a warning when the document opens.
- **Parts Examined**: each part read and how many paragraphs with text it holds.
- **rsidR Values Discovered**: each active rsidR value with its occurrence count, as in the rsidR list, with the document root value marked.
- **Package Integrity Checks** (from version 2.0): parts whose ZIP date is not 1 January 1980, as Word writes every part, and a `w:rsids` table out of ascending order, with duplicates or malformed values, or without the root value. Each is marked **Consistent** or **Check**; a pass is not proof of integrity.
- **Session Classification** (from v2.0): every session value in `word/settings.xml`, the parts examined, `word/styles.xml` and `word/numbering.xml`, classed as Text, Text pasted from another document, Tracked deletion, Paragraph marks or runs without visible text, Formatting only, Other attributes only, Styles or numbering only (probably from the template), or Not found, with where it appears.
- **Session Ordering Hints** (from version 2.0): the first session (the document root), the session at Word's hidden `_GoBack` bookmark where the cursor was at the last save (a strong candidate for the last session), and pairs of sessions where the first came no later than the second, with the reason: formatting or tracked deletion after typing, template values before the root, or recorded dates that do not overlap. Sessions shown both before and after each other are reported as conflicting. This is a partial order, never a full sequence.
- **Summary of Findings**: counts of tracked changes, comments, dated events (with the earliest and latest date), pasted passages (with each `w:rsidRPr` value not in `word/settings.xml`), and each kind of edit not colourized.
- **Locations and Page Numbers**: how to read the Location, Page # and Paragraph # columns.

The next six sections, on landscape pages, are **Session Profile**, **Timeline**, **Text Pasted from Another Document**, and from v2.0 **Language and Font by Session**, **Hidden or Hard-to-See Text** and **File Paths and Links** (see below). Then come the section **Edits Not Colourized by This Application**, and **Text by rsidR Value**, where each active rsidR value has a table with four columns:

- **Location**: the part holding the text and, where relevant, its table cell, text box or caption.
- **Page #**: for body text, its page; for a text box, the page of the paragraph it is anchored to; for a footnote, endnote or comment, the page of its reference mark in the body. Headers and footers appear on several pages and show a dash.
- **Paragraph #**: body paragraphs are counted from the start of the document, including table cells; for a text box, header, footer, note or comment, paragraphs are counted within that item.
- **Extracted Text Segments**: the text with that effective rsidR value.

Page-number resolution uses Microsoft Word automation through `pywin32`; when Word automation is unavailable, page numbers show `?`. Page numbers come from Word's own paragraph count; spot-check them against the document, particularly after tables.

### Session Profile

From v1.9 the report has a **Session Profile**: one row for each rsidR value with recorded activity, most text first. Word gives a new value to each save after an edit, so a row describes one save interval, not necessarily one sitting. The document root value (`w:rsidRoot`) is marked *(root)*, and a value that appears on text but is not in `word/settings.xml` is marked *(not in settings.xml)*.

| Column | What it counts |
|---|---|
| Characters, Words | Visible text whose effective rsidR is this value. Words are pieces of text separated by spaces; a word typed across two sessions counts in both. |
| Paragraphs created | Paragraph marks with this `w:rsidR`, including paragraphs without text. |
| Places | Separate stretches of this session's text, counted within each paragraph. |
| Largest stretch | The longest continuous stretch of this session's text, in characters. |
| Parts, Pages | The parts holding its text, and the first and last page (when Word is available). |
| Formatting changed | Passages of text (`w:rsidRPr`, adjacent runs combined) and paragraphs (`w:rsidP`) last formatted in this session. |
| Matching rsidRPr | Characters in runs whose `w:rsidRPr` equals their rsidR. Consistent with text pasted in this session, but it also occurs in ordinary typing, so on its own it is weak evidence. |
| Typed here, later deleted | From version 2.0: characters typed in this session (their effective rsidR) that were later deleted with Track Changes. |
| Deleted in this session | Characters deleted with Track Changes on in this session (`w:rsidDel`). Deletions made without Track Changes leave no record. |
| Dated events | Tracked changes and comments linked to this session: the number of events, then the earliest and latest date as recorded, for example *4 events, from 2026-12-14T08:30:00Z to 2026-12-14T09:54:00Z*. |

The profile gives counts; their reading is for the examiner. A long document with few sessions, or a large stretch from one session followed only by small edits, is consistent with text brought in from elsewhere.

### Timeline

From v1.9 the report has a **Timeline** of the dates recorded by tracked changes (made with Track Changes on) and comments: text inserted, deleted or moved, formatting changed, comments, replies and comments marked done. Each row gives the date as recorded (`w:date`), the UTC date where Word also wrote one (`w16du:dateUtc` for tracked changes, `word/commentsExtensible.xml` for comments), the author, the session of the text concerned (rsidR, or rsidDel for deletions), the location, page and text. Rows are in order of the date as recorded.

Word can write local time in `w:date` even though the value ends in Z: in a test document a comment's `w:date` was 15:26Z and its UTC date 20:26Z. Treat the time zone of `w:date` as unconfirmed and compare it with the UTC date where both exist. All dates come from the computer's clock and can be wrong or altered. Accepting or rejecting tracked changes removes their records, and edits made without Track Changes have no date.

From version 2.0 the Timeline also lists other dates, with a **What the date shows** column: the document's created, last saved and last printed dates; EXIF dates in JPEG pictures and the tIME date in PNG pictures, with the camera make and model; created and last saved dates inside embedded Office files (embedded OLE objects are listed but not read); the values last shown by DATE, TIME, SAVEDATE, PRINTDATE and CREATEDATE fields, using the field's date picture to tell day from month; dates chosen in date content controls; and dates written in the text, by the session that typed them. Most give only an earliest possible date for the session that added the item. Written dates whose day and month cannot be told apart, such as 12/11/2026, are listed at the end as not in date order.

### Text pasted from another document

From v1.9 the report lists, under **Text Pasted from Another Document**, text whose `w:rsidRPr` value is not in the `w:rsids` table of `word/settings.xml`. When formatted text is copied from another Word document, Word keeps the session value of its formatting but does not add it to this document's table (Didriksen 2014; Joun et al. 2021), so this text was most likely pasted from another Word document. The table gives the session it was pasted in (its rsidR) and the source session value.

Only text that carried a `w:rsidRPr` in its source keeps one. Text pasted as plain text (Keep Text Only), text whose formatting was replaced on pasting, and text never reformatted in its source arrive without one, so an empty table does not show that nothing was pasted.

Version 1.8 listed such text under **Text formatted in a different session**, as if the value were a later formatting session of this document. Generate the report again with v1.9 for any document where a v1.8 report listed `w:rsidRPr` values that are not in `word/settings.xml`.

### Language and Font by Session

From v2.0, for each rsidR value, the characters of visible text in each language (`w:lang`) and font. Word tags text with the keyboard language in use when it was typed, so a session in a language used nowhere else in the document can point to typing on another computer or keyboard (Didriksen 2014). The Notes column marks a language other than the document's main one and a font used by no other session. A value set directly on the text is marked *direct*; otherwise it comes from a style or the document defaults. Theme fonts are shown by role, not by name.

### Hidden or Hard-to-See Text

From v2.0, text that Word may not show or that a reader may not see: hidden text (`w:vanish`), white text on a white or unshaded background, text the same colour as its highlight or shading, and text smaller than 3 points, with the session and the reason. Direct formatting, character and paragraph styles and the document defaults are checked; table and cell shading, theme colours other than white and coloured shapes behind text boxes are not. The preview shows all of this text. In the colourized copy, white or same-colour text takes its new colour and becomes visible, while hidden text stays hidden unless Word is set to show it: text visible in the copy but not in the source was not added by the application.

### File Paths and Links

From v2.0, file paths and addresses stored in the document: the attached template, links to other files and web addresses (external relationships), file names kept with pictures, and fields that insert or link another file (INCLUDEPICTURE, INCLUDETEXT, LINK, HYPERLINK, DDE), with where each is and the session of the text holding it. The Notes column says whether each is a local path, a network path or a web address, and names any user folder such as `C:\Users\name`. A path can show the user name, computer or network share in use when it was added (Didriksen 2014).

### Edits not colourized

The application deals with the text: it colours text by the session in which it was typed. Word also records sessions that changed formatting or added paragraphs without text, for example a word typed in one session and made bold in another. The application does not colourize these edits. Formatting applied in a different session is for a qualified examiner to examine manually.

To support that examination, the report has a section, **Edits Not Colourized by This Application**, that lists these edits in four tables:

- **Text formatted in a different session**: runs whose `w:rsidRPr` differs from their effective `w:rsidR`, with the text, the session it was typed in and the session it was formatted in. From v1.9, text whose `w:rsidRPr` is not in `word/settings.xml` is listed under Text Pasted from Another Document instead.
- **Paragraph formatting changed in a different session**: paragraphs whose `w:rsidP` differs from their `w:rsidR`, for example a heading style applied later, with the paragraph's style.
- **Paragraphs without text**: blank lines, and paragraphs holding only a picture, shape, object, or a page, column or section break, with the session that added each.
- **Sessions that left no visible text**: rsidR values in `word/settings.xml` that are not the effective rsidR of any visible text, with the attributes where each appears. A value found nowhere may belong to text later deleted, or to a session that left nothing in the document.

These attributes record only the last session in which formatting changed, and they do not say what changed (for example bold or a different font). Their absence does not prove that no later formatting took place. Paragraph formatting can change for routine reasons, such as applying a style. Formatting changes recorded by Track Changes are not listed in these tables; from v1.9 the dated ones appear in the Timeline.

### Open Report

Once a report has been generated for the open document, **Generate Report** changes to **Open Report**, which opens that report: the HTML report's `index.html` in the default web browser when one was written, otherwise the Word report in Word. The report does not depend on colours, so generating it again for the same document with the same version gives the same content; only the generation time, and possibly the page numbers (which depend on Word), can differ.

- Opening a document, even the same one again, resets the button to **Generate Report**. Use this to produce a new report, for example if the first one had no page numbers because Word was not available.
- If the report has been moved, renamed or deleted, **Open Report** says so and offers to generate a new one.
- The application does not look for reports made in earlier sessions. Each report records the source document's MD5, which shows which document it belongs to.

### HTML report

From version 2.0. The HTML report holds the same sections, tables and text as the Word report, one page per section, in a folder. Open `index.html` in any web browser. Each page carries its own styles, script and data: the report works offline, loads nothing from the network, and can be copied or archived as a folder. Every page shows the source document, its SHA-256 and the version that generated the report, and lists the sections on the left, grouped as Examination, Sessions, Findings and Text.

- **Overview** (`index.html`): the source document and its hashes; *Start here* links to the Summary of Findings, Session Map, Timeline, Session Profile and Text by rsidR Value; one card for each line of the Summary of Findings, linked to the section with the details; a card for every section; and **Report files and logs**.
- **Locations and Page Numbers** is not a page of its own in the HTML report: from version 2.0 it is shown, folded, above each table with Location or Page # columns.
- **Tables**: columns are sized from what they hold, so dates and session values are not broken and no column is crushed. Search (with a count of matching rows), sort by clicking a column heading (numbers sort as numbers), and save the rows shown as CSV. Long tables are shown 100 rows at a time. Results marked Check or Consistent carry a symbol as well as a colour.
- **Session values** in any table or paragraph link to their text in Text by rsidR Value.
- **Text by rsidR Value**: a list of values with the number of rows of text for each and a box to find one; the text of one value is shown at a time, and the page address names the value, so it can be bookmarked.
- **Session Map** (HTML only): the document drawn by session. The top strip is the document in reading order, coloured by session; below it, one row per session in grey, so it reads without colour, with ticks for findings (P pasted, T tracked change, C comment, H hidden, F formatting, D date, L path or link, A other language, G `_GoBack`). Filter by class, finding, size, page range, or sessions that wrote a block of pages; order rows five ways; drag across the strip to zoom; click a row to select a session; hover for details. Pages come from Word; without Word they are counted from the page breaks Word saved in the document (`w:lastRenderedPageBreak`); with neither, the map is drawn by paragraph. The page says which.
- **Report files and logs**: the Word report and every HTML page with the SHA-256 and size of each as written (`index.html` cannot list its own hash). When a colourized copy is saved while the document is still open, `index.html` is written again and lists the copy and its colourization log, with their SHA-256.

The colourized copy and the colourization log are the same whichever formats are chosen. In tests a 298-page document with 287 session values produced a 3.6 MB folder.

### Searching the text of all sessions

From version 2.0 (HTML report only), the Text by rsidR Value page has a **Search all tables** box at the top, above the list of values. **Search this table** still filters the rows of the session shown.

- Type a word or phrase and press Enter or **Search**. The search is not case-sensitive, any run of spaces matches any run of white space, and **Whole words only** skips matches inside longer words.
- It searches the whole text of each paragraph, so it finds a phrase typed partly in one session and partly in another, and does not find false phrases made by joining the separate pieces of one session's text.
- **Include text deleted with Track Changes** (from version 2.0, on by default) also searches deleted text, shown struck through. Clear it to search only the text as it is now.
- The results list each session that typed the text, with the number of matches typed wholly and partly in it, how many are in deleted text, the matches in text deleted in that session, the dates recorded by its tracked changes and comments, and the first match in context. Matches typed across sessions are listed separately as *found across sessions A and B*, and matches in deleted text are listed there too, with the session that deleted them.
- Click a session value to show its table limited to the paragraphs with matches, each match marked; **Show all rows** and **Back to search results** are above the table. The page address holds the search, so it can be bookmarked.

### Text deleted with Track Changes

When text is deleted with Track Changes on, Word keeps it as deleted text (`w:delText` inside `w:del`), with the session that typed it (its effective rsidR, the run's `w:rsidR` or else the paragraph's) and the session that deleted it (`w:rsidDel`). Version 1.9.2 and earlier, and development builds up to 2.0-dev.5, read only the text that is in the document now (`w:t`), so the report missed this text except in the Timeline. From version 2.0 every part of the report reads it and labels it as deleted:

- **Text by rsidR Value** (Word and HTML) has a fifth column, **Tracked deletion**. Deleted text is listed under the session that typed it (*Deleted in X (tracked)*) and under the session that deleted it (*Deleted in this session; typed in Y (tracked)*). Text moved with Track Changes is listed at its old place as *Moved away*. A session that only deleted text now has a table.
- **Search all tables** includes deleted text unless the option is cleared.
- **Session Profile**: *Typed here, later deleted* and *Deleted in this session*, in characters.
- **Session Classification**: a session whose only text was deleted is classed *Text later deleted with Track Changes (typed in this session)*.
- **Text Pasted from Another Document**, **File Paths and Links** (deleted fields) and **Language and Font by Session** (in the Notes column) include deleted text, marked as such.
- **Summary of Findings** has a row for text deleted with Track Changes; **Sessions that left no visible text** and **Paragraphs without text** say when a session's text or a paragraph was deleted.
- **Session Map** flags sessions that typed or deleted such text (X); the strip shows the document as it is now.
- The **preview** shows deleted text struck through, in the colour of the session that typed it.
- **Hidden or Hard-to-See Text** does not check deleted text. The **Timeline** is unchanged: it already listed each dated deletion.
- The **colourized copy** is unchanged: deleted text was always coloured by the session that typed it. The colourization log adds *Deleted runs coloured*.

Text deleted with Track Changes off leaves no trace, and once tracked changes are accepted the deleted text is gone from the file.

Regenerate every report made with an earlier version or development build (Word or HTML) for a document with tracked deletions. Colourized copies need not be saved again.

### Guide references

From version 2.0 each report section points to the section of the user guide (`MS_Word_rsidR_colorizer_guide.pdf`) that explains it: a footnote on the section heading in the Word report, and a note numbered 1 at the foot of each HTML page. Each gives the guide section by number and title and the guide version, for example *See section 6.7, "Metadata Consistency Checks", in the user guide (MS_Word_rsidR_colorizer_guide.pdf) for version 2.0.* From this build the guide keeps the numbers of its existing sections and adds new ones at the end, so the references stay correct.

### Earlier report issue

Version 1.4 could show page numbers from the first document opened in a session on a report for a later document. Version 1.5 fixed this. Regenerate any v1.4 report produced after more than one document had been opened in the same session.

## Recommended workflow

1. Open the original document. When asked, generate the RSID report as a Word document, an HTML report or both (or use **Generate Report** later).
2. Review the RSID report: the Session Profile, Timeline and Text Pasted from Another Document sections, then the text for each rsidR value.
3. Filter for rsidR values of interest.
4. Assign colours by hand, or turn on Auto-colour and then pick your own colours for the values of interest.
5. Save a colourized copy with **Save As...**.
6. Validate important findings in the XML part named by the report's Location column.

## Logging

Up to v1.9.2, opening a document created an examination log with the file hashes, document metadata, the parts examined, the rsidR values found and counts of the report's findings. Everything in it came from the source document as opened, so from v2.0 it is part of the RSID report (see [rsidR Report](#rsidr-report)) and no examination log is written. Nothing is recorded about the source document until a report is generated or a colourized copy is saved, so generate the report for every document examined.

Saving a colourized copy creates a colourization log. It records source/output hashes, original metadata, assigned rsidR values, the associated hex/RGB colours, and whether each colour was assigned **Auto** or **Manual**. It also records whether Auto-colour was on and the method used to produce automatic colours. From v1.6 the summary gives two counts:

- **Occurrences**: the number of `w:rsidR` attributes holding the coloured values, across all parts;
- **Text runs coloured**: the number of runs with visible text actually coloured in the saved file, in total and for each part.

These replace the **Affected runs** figure used up to v1.5.1, which was the occurrence count and could overstate how much text a colourized copy contains.

The report and the colourization log record the application version. Retain them with the analytical work product where reproducibility is required. Keep each colourized copy under its own name, as Save As suggests, so every copy has a matching colourization log.

## Known limitations

- **Results differ between versions.** From v1.6, occurrence counts include headers, footers, notes and comments, so they are higher than in earlier versions for the same document. Text-box paragraphs are no longer counted twice or included in body paragraph numbers. Compare counts, paragraph numbers and colours only between outputs produced by the same version.
- **List numbers and bullets.** Automatic list numbers and bullets are not coloured: Word takes their colour from the paragraph mark, which the application does not change.
- **Charts, SmartArt and embedded objects.** Text in these is not read or coloured.
- **Formatting changed in a later session.** Bold, highlight, a font or a style applied in a later session is not colourized; the text keeps the colour of the session in which it was typed. The report lists these edits so that a qualified examiner can manually examine the formatting applied in a different session.
- **Similar automatic colours.** See [Auto-colour](#auto-colour).
- **Occurrence counts.** A non-zero rsidR occurrence count does not guarantee visible coloured text. Some identifiers relate to structure or formatting rather than a text-bearing run.
- **Session order and dates.** Hexadecimal rsid values are not in time order: a later session can have a smaller value. A session is a save interval, and saving to RTF, sending from Word by email, and AutoSave can add values without an edit by the author. Dates come only from tracked changes, comments and document metadata, and depend on the computer's clock.

## Dependencies

- Python 3.11 or later
- `python-docx>=1.1.0` (this also installs `lxml`, which v1.6 uses to read and write the document parts)
- `pywin32>=306` on Windows for Microsoft Word page-number automation
- Tk/Tkinter for the graphical interface

Install Python dependencies with:

```text
pip install -r requirements.txt
```

On Debian/Ubuntu, Tkinter may need to be installed separately:

```text
sudo apt-get install python3-tk
```

## Recent changes

### Version 2.0

- Version 2.0, signed off on 16 December 2026, is build 2.0-dev.6 with only its version labels changed. The development builds that led to it:
- Build 2.0-dev.6 (bug fix): text deleted with Track Changes is now read throughout the report and labelled as deleted, with the sessions that typed and deleted it; Search all tables can include or leave it out. See [Text deleted with Track Changes](#text-deleted-with-track-changes).
- Build 2.0-dev.5: Search all tables on the HTML report's Text by rsidR Value page finds every session that typed a word or phrase, including phrases typed across sessions.
- Build 2.0-dev.4: footnotes (Word) and page notes (HTML) point each report section to the guide section that explains it; HTML table columns are sized from their contents; Locations and Page Numbers is folded above the tables it explains in the HTML report.
- Build 2.0-dev.3: the report can be written as a Word document, an HTML report or both. The HTML report is a folder with an overview page, one page per section, searchable and sortable tables, links from session values to their text, and the interactive Session Map; its index lists later colourized copies and their logs. Open Report opens the HTML report when there is one. The Word report is unchanged.
- Build 2.0-dev.2: new Package Integrity Checks and Session Ordering Hints sections; the Timeline adds document properties, picture and embedded-file dates, date fields, date pickers and dates written in the text.

Build 2.0-dev.1:

- The examination log is merged into the RSID report, which now opens with Examination Details, File Under Examination (with the hashes checked again when the report is generated), Document Metadata, Metadata Consistency Checks, Editor and Session Record Check, Parts Examined, rsidR Values Discovered, Session Classification, Summary of Findings, and Locations and Page Numbers. No examination log is written.
- New report sections: Language and Font by Session, Hidden or Hard-to-See Text, and File Paths and Links.
- The status bar warns when a program other than desktop Word appears to have saved the document.
- The saved colourized copy is unchanged. The colourization log adds Last printed to the original metadata.
- Build 1.10, made for review on 16 December 2026, was the first part of this work and was not released.

### Version 1.9.2 (bug fix)

- In the Session Profile, the Dated events column now reads *4 events, from … to …* instead of *4: … to …*, so the number is clearly a count of tracked changes and comments.

### Version 1.9.1 (bug fix)

- While the report is generated, a window shows a progress bar and the current step; before, the application appeared frozen. Open Document, Save As, Generate Report and closing the main window are unavailable until the report is saved.
- Report content is unchanged from v1.9 apart from the version number.

### Version 1.9

- New report section, Text Pasted from Another Document: text whose `w:rsidRPr` is not in `word/settings.xml`, with the session it was pasted in. This text is no longer listed as Text formatted in a different session.
- New report section, Session Profile: a row of counts for each session.
- New report section, Timeline: tracked changes and comments in date order.
- The examination log has matching sections. The saved colourized copy is unchanged from v1.8.

### Version 1.8

- The RSID report now opens with a section, Edits Not Colourized by This Application, listing text formatted in a different session, paragraph formatting changed in a different session, paragraphs without text, and sessions that left no visible text.
- The examination log counts these edits.
- The rsidR tables in the report now sit under a Text by rsidR Value heading.

### Version 1.7.2

- After Save As, the files-created window also lists the RSID report generated for the document, or says that none has been generated yet.

### Version 1.7.1 (bug fix)

- Reset now removes an automatic colour. Before, it re-applied the same automatic colour while Auto-colour was on, so it appeared to do nothing. A hand-picked colour still returns to the automatic colour first.

### Version 1.7

- Removed the Save button; Save As is the only way to save, so a colourized copy is never replaced without asking.
- Save As and the report suggest a new name with the UTC date and time, in the source document's folder.
- After Save As or a report, a window lists the files created, with Open Folder and Close buttons.
- When a document opens, the application asks whether to generate the RSID report.
- Generate Report becomes Open Report once a report exists for the open document.
- The report cannot be saved over the source document.

See `ChangeLog.md` for the full history.

## Executable version

If a packaged `.exe` is provided, it can be used instead of running the Python script directly. The `.exe` must be rebuilt from the 2.0 script to include these changes; check that its title bar shows v2.0.
