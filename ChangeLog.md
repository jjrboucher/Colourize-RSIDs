# Change Log

Newest version first.

## v2.0 (2026-12-16), release

* Version 2.0 signed off. It is build 2.0-dev.6 with only its version labels changed: the version shown in the title bar, the report, the HTML pages, the guide references and the colourization log is now 2.0, and three sentences of the report that said "from build 2.0-dev.6" now say "from version 2.0". It includes every change listed under v2.0-dev.6 to v2.0-dev.1 and v1.10 below.
* Checked against build 2.0-dev.6 on all nine samples: the colourized copies are byte-identical; the Word reports, HTML pages and colourization logs differ only in the version, those three sentences, the generation time, the file paths of the test run and, in the HTML overview, the sizes and SHA-256 of the pages (which change with the version text).
* Reports made with 2.0-dev.6 have the same findings as version 2.0 and need not be generated again, except to have 2.0 recorded as the version. Reports made with earlier builds or versions for documents with tracked deletions should be generated again (see v2.0-dev.6).
* User guide: describes the features as from version 2.0; section 8.1 lists the development builds. Section numbers are unchanged.
* Updated the application title, logs, user guide, README.md and the infographic to version 2.0.

## v2.0-dev.6 (2026-12-16), development build of version 2.0

* Includes the changes listed under v2.0-dev.5 and earlier builds.
* Bug fix: text deleted with Track Changes was missing from most of the report. Word keeps tracked deletions in the document as deleted text (`w:delText`, and `w:delInstrText` for field codes), not as ordinary text (`w:t`). Earlier builds read only `w:t`, so a word deleted with Track Changes was not in Text by rsidR Value (Word and HTML), not found by Search all tables, and not counted in the other sections, although the Timeline listed the deletion. For example, a document holding "forgery" once as visible text and three times as tracked deletions gave one match; it now gives four, three marked as deleted.
* Text by rsidR Value (Word and HTML) has a fifth column, Tracked deletion, and an introduction. Deleted text is listed under the session that typed it (its effective rsidR, the same rule as for visible text) as "Deleted in X (tracked)", and under the session in its `w:rsidDel` as "Deleted in this session; typed in Y (tracked)". Moved text (`w:moveFrom`) is "Moved away". Sessions that only deleted text now have a table.
* Search all tables (HTML) has an option, Include text deleted with Track Changes, on by default and kept in the page address. Deleted text is struck through in the results; the per-session table adds Of these, in deleted text, and Matches deleted in this session; matches in deleted text are listed with those typed across sessions, with the session that deleted them.
* Session Profile: new column Typed here, later deleted, tracked (characters); the column Deleted, tracked is renamed Deleted in this session, tracked (characters), with the same count.
* Session Classification: new class Text later deleted with Track Changes (typed in this session), for sessions whose only text was deleted (before, they were classed as Paragraph marks or runs without visible text).
* Text Pasted from Another Document: pasted text later deleted is listed, with a seventh column, Tracked deletion. File Paths and Links reads fields deleted with Track Changes and marks them. Language and Font by Session lists deleted text by language in the Notes column, not in the counts. Sessions that left no visible text and Paragraphs without text say when the text or the paragraph was deleted. The Summary of Findings has a row for text deleted with Track Changes. The Session Map flags sessions that typed or deleted such text (X).
* Hidden or Hard-to-See Text still leaves deleted text out, on purpose; the Timeline is unchanged.
* Preview: deleted text is shown struck through, in the colour of the session that typed it, and paragraphs holding only deleted text are shown.
* Colourized copy: unchanged. Deleted text was always coloured by the session that typed it; the colourized copies of all earlier samples are byte-identical to v2.0-dev.5. The colourization log adds a line, Deleted runs coloured, counting the deleted runs it coloured.
* Which reports to generate again: every Word and HTML report made with any earlier version for a document with tracked deletions, since their Text by rsidR Value, profile, classification and summary left that text out. Reports for documents without tracked deletions have the same findings; only their layout changes (the extra column). Colourized copies need not be saved again.
* User guide: new section 6.19, Text Deleted with Track Changes; sections 6.2, 6.4, 6.6, 6.9, 6.10, 6.12 and 6.18 updated. Existing section numbers are unchanged.
* Tested on all samples and on a new sample, v206_sample.docx, with tracked deletions in the body, a table, a comment and a footnote, a deleted paragraph mark, a move, a deleted INCLUDEPICTURE field with a user path, deleted pasted text, deleted French text, and a session that only deleted text. Every item is reported. The HTML search was checked in headless Chrome and the preview with the real window under a virtual display on Linux. The sample was not made or opened in Word (LibreOffice cannot open it, as with v202_sample.docx), and nothing was tested on Windows or with Word page-number lookup.
* Updated the application title, logs, user guide and README.md to build 2.0-dev.6.

## v2.0-dev.5 (2026-12-16), development build of version 2.0

* Includes the changes listed under v2.0-dev.4 and earlier builds.
* HTML report: added **Search all tables** at the top of the Text by rsidR Value page, above the list of values, with Search, Clear and Whole words only. It searches the whole text of every paragraph (not each session's joined pieces) and credits each match to the sessions that typed its characters. Results give the number of matches, paragraphs and sessions; a row per session with matches typed wholly and partly in it, its tracked-change and comment dates and the first match in context; and, separately, matches typed across more than one session ("found across sessions A and B"), up to 500. The list of values shows only the sessions with matches. Clicking a session shows its table limited to the paragraphs with matches, with each match marked, Show all rows, and Back to search results. Search this table is unchanged. The search is kept in the page address.
* HTML report: Text by rsidR Value now always has the list of values and one value shown at a time; before, a document with 12 values or fewer showed all tables on one page.
* The HTML Text by rsidR Value page holds each paragraph's text once more for the search, so it is about twice as large (4.2 MB for the 298-page sample, from 2.1 MB).
* Its guide reference now points to the new guide section 6.18, Searching the Text of All Sessions. Existing guide section numbers are unchanged.
* The Word report, the colourized copy and the colourization log are unchanged apart from the version: the colourized copies of all samples are byte-identical to v2.0-dev.4.
* Tested in headless Chrome on the 298-page sample and v202_sample.docx: match counts agree with a separate count in Python (for example 8,174 matches of "ter", none as a whole word), and a phrase typed across two sessions in v202_sample.docx is reported as found across them. Not tested in other browsers.
* Updated the application title, logs, user guide and README.md to build 2.0-dev.5.

## v2.0-dev.4 (2026-12-16), development build of version 2.0

* Includes the changes listed under v2.0-dev.3, v2.0-dev.2 and v2.0-dev.1.
* HTML report, bug fix: table columns were sized by the browser, which could crush a column to a few characters when the column beside it held long text (seen in the Summary of Findings, where the Finding column broke inside words). Columns are now sized from their contents: each keeps at least the width of its longest word (up to 24 characters), so dates and session values are never broken, and the long-text columns share the rest. The table scrolls sideways only when every column is at that minimum. Regenerate the HTML report of any document reported with v2.0-dev.3 if its tables are hard to read; the content is the same.
* HTML report: Locations and Page Numbers holds only the explanation of the Location, Page # and Paragraph # columns, so its page looked empty. It is no longer a page of its own: the explanation is shown, folded, above each table that has those columns. The Word report keeps it as a section.
* Guide references: each report section now points to the guide section that explains it, by number and title, with the guide version. In the Word report this is a real footnote on the section heading (`word/footnotes.xml`); in the HTML report, a note numbered 1 at the foot of each page, including the overview.
* User guide: new section 6.17, Guide References in the Report. From this build the guide keeps the numbers of its existing sections and adds new ones at the end, so references in reports stay correct. Every reference the application writes was checked against the headings of the guide PDF.
* The Word report is unchanged apart from the footnotes, the version and the generation time. The colourized copy and the colourization log are unchanged apart from the version: the colourized copies of all samples are byte-identical to v2.0-dev.3.
* Tested on all samples, including the 298-page sample. The Word report with footnotes was opened in LibreOffice, which shows them at the foot of the page; it was not opened in Microsoft Word. HTML pages were checked in headless Chrome at three window widths. Not tested on Windows, with Word page-number lookup, or in other browsers.
* Updated the application title, logs, user guide and README.md to build 2.0-dev.4.

## v2.0-dev.3 (2026-12-16), development build of version 2.0

* Includes the changes listed under v2.0-dev.2 and v2.0-dev.1.
* The question asked after a document opens, and Generate Report, now show a Generate RSID Report window with two checkboxes, Word document (.docx) and HTML report (a folder; opens in a web browser), and Generate and Not now buttons. Generate needs at least one format. The choice is remembered until the application is closed; the first time, only the Word document is ticked.
* Added the HTML report. It is written to a new folder named after the report with `_html` added, numbered if that folder exists, so no earlier report is written over. It holds `index.html` and one page per report section. Each page carries its own styles, script and data, works offline and loads nothing from the network. The colours follow Word's blues, and nothing relies on colour alone: Check and Consistent carry symbols, the current section is marked, and the Session Map draws sessions in grey rows as well as in colour.
  * Overview (`index.html`): source hashes; links to the Summary of Findings, Session Map, Timeline, Session Profile and Text by rsidR Value; a card for each line of the Summary of Findings, linked to its section; a card for each section; and Report files and logs, listing the Word report and every page with its SHA-256 and size as written.
  * Tables can be searched, sorted by any column, paged 100 rows at a time and saved as CSV. Session values link to their text.
  * Text by rsidR Value has a list of values to pick from, one value shown at a time, with the value in the page address.
  * Session Map, the interactive view mocked up in build 2.0-dev.2, is built in: filters by class, finding, size, page range and blocks of pages; drag to zoom; hover for details; click to select. Pages come from Word, or else from the page breaks Word saved in the document, or the map is drawn by paragraph; the page says which.
* After Save As, if an HTML report was generated for the open document, `index.html` is written again and lists the colourized copy and its colourization log, with their SHA-256. The files-created window lists both report formats.
* Open Report opens the HTML report's `index.html` in the default web browser when one was written, otherwise the Word report.
* The Word report is unchanged apart from the version and generation time: for five samples, every paragraph and table cell matches the v2.0-dev.2 report. The colourized copy and the colourization log are unchanged apart from the version: the colourized copies of all samples are byte-identical to v2.0-dev.2.
* Every table row and cell in the HTML report matches the Word report (10,784 rows for the 298-page sample, which took 11 to 14 seconds to report in both formats without Word). Pages were checked in headless Chrome. The Generate RSID Report window was tested with the real window under a virtual display on Linux. Not tested on Windows, with Word page-number lookup, or in browsers other than Chrome.
* Updated the application title, logs, user guide and README.md to build 2.0-dev.3.

## v2.0-dev.2 (2026-12-16), development build of version 2.0

* Includes the changes listed under v2.0-dev.1.
* Added a report section, Package Integrity Checks, after Editor and Session Record Check: parts whose ZIP date is not 1 January 1980 (Word writes that date for every part), and a `w:rsids` table out of ascending order, with a value listed twice, with a value not of 8 hexadecimal digits, or without the root value. Each is marked Consistent or Check. Sources: Didriksen 2014, 4.6.2; Joun et al. 2018; Spennemann & Singh 2024.
* Added a report section, Session Ordering Hints, after Session Classification. It names the first session (`w:rsidRoot`) and the session at Word's `_GoBack` bookmark, and lists pairs of sessions where the first came no later than the second: formatting (`w:rsidRPr`, `w:rsidP`) or tracked deletion (`w:rsidDel`) after typing, values only in styles or numbering before the root, and sessions whose recorded dates do not overlap, each with the reason, count and first place. Pairs shown both ways are reported as conflicting. Text pasted from another document is left out.
* The Timeline now also lists the document's created, last saved and last printed dates; EXIF dates in JPEG pictures and tIME dates in PNG pictures, with camera make and model; created and last saved dates inside embedded .docx, .xlsx and .pptx files (embedded OLE objects are listed but not read); values shown by DATE, TIME, SAVEDATE, PRINTDATE and CREATEDATE fields, using the field's date picture to tell day from month; dates chosen in date content controls; and dates written in the text. A new column, What the date shows, says how each bears on when a session took place. Written dates whose day and month cannot be told apart are listed at the end as not in date order. The Session Profile's Dated events still counts tracked changes and comments only.
* The Summary of Findings adds rows for package checks, ordering hints and other dates.
* The saved colourized copy and the colourization log are unchanged from v2.0-dev.1 apart from the version: the colourized copies of all seven earlier samples are byte-identical.
* Tested on the earlier samples and on a new hand-built sample, v202_sample.docx (a JPEG with EXIF dates, an embedded Word file, SAVEDATE and CREATEDATE fields, a date picker, a written date, a _GoBack bookmark, formatting across two sessions both ways, an out-of-order table with a duplicate, and one part with a real ZIP date). Every item was found. The sample was not made or opened in Word, and nothing was tested on Windows or with Word page-number lookup.
* Updated the application title, logs, user guide and README.md to build 2.0-dev.2.

## v2.0-dev.1 (2026-12-16), development build of version 2.0

Version 2.0 is not yet signed off. Interim builds are numbered 2.0-dev.1, 2.0-dev.2 and so on, and the version shown in the title bar, the report and the logs names the build, so two different builds never share a version. The final build will be 2.0.

* Includes the changes listed under v1.10 below.
* Added a report section, Metadata Consistency Checks, after Document Metadata. It compares the revision number with the number of session values in `word/settings.xml` (more than 3 extra values is consistent with Save As or a template), total editing time with the time from created to last modified (more editing time than the gap suggests a reset created date or a changed clock), last printed with created (an earlier print date was carried over from another file), author with last modified by, and each date with the time of the report. Each is marked Consistent or Check. Sources: Joun et al. 2021; Spennemann et al.; Ripa report.
* Added a report section, Editor and Session Record Check, listing signs that a program other than desktop Word wrote the document: no session values at all, all values 00000000, `word/document2.xml`, values not starting 00, AppVersion 00.0001, the Hancom values 002764DB and 00506824, and an Application other than Microsoft Word, or none. The status bar shows a warning with the number of signs when the document opens.
* Added a report section, Session Classification, after rsidR Values Discovered. Every session value found in `word/settings.xml`, the parts examined, `word/styles.xml` and `word/numbering.xml` (including the `w:rsid` elements Word writes in styles) is classed as Text, Text pasted from another document, Tracked deletion, Paragraph marks or runs without visible text, Formatting only, Other attributes only, Styles or numbering only (probably from the template), or Not found in any part examined, with where it appears.
* Added three report sections on landscape pages after Text Pasted from Another Document:
  * Language and Font by Session: characters in each language (`w:lang`) and font for each rsidR value, resolved through character and paragraph styles and the document defaults, marking values set directly on the text, a language other than the document's main one, and a font used by no other session.
  * Hidden or Hard-to-See Text: hidden text (`w:vanish`), white text on a white or unshaded background, text the same colour as its highlight or shading, and text under 3 points, with the session and the reason. It states that the colourized copy makes white or same-colour text visible while hidden text stays hidden.
  * File Paths and Links: the attached template, external relationships (links to files and web addresses), file names kept with pictures, mail-merge sources, and INCLUDEPICTURE, INCLUDETEXT, LINK, HYPERLINK and DDE fields, each with its location, session, and whether it is a local path, network path or web address, naming any user folder.
* The Summary of Findings adds a row for each new section.
* Sessions that left no visible text now also lists where a value appears in `word/styles.xml` and `word/numbering.xml`.
* Document metadata, in the report and in the colourization log, now includes Last printed (`cp:lastPrinted`).
* The status bar says "No active rsidR values found" for a document without session values, instead of "No document loaded".
* The saved colourized copy is unchanged: the colourized copies of the four sample documents are byte-identical to those saved with v1.10.
* Tested on the four sample documents, on v19_sample.docx, and on three new hand-built samples: v20_sample.docx (Swedish text in a font used nowhere else; hidden, white, same-colour and 2-point text; text hidden by a character style; INCLUDEPICTURE and HYPERLINK fields and an attached template under a user folder; a web hyperlink; a session value only in styles.xml; inconsistent metadata), v20_zeroed.docx (all values 00000000) and v20_stripped.docx (no values, saved by "LibreOffice/7.6"). Every sign and check was found. The samples were not made or opened in Word, and nothing was tested on Windows or with Word page-number lookup.
* Updated the application title, logs, user guide and README.md to build 2.0-dev.1.

## v1.10 (2026-12-16)

* Correction note (2026-12-16): version 1.10 was made for review and not released. Its changes are part of version 2.0, starting with build 2.0-dev.1.

* The examination log is merged into the RSID report, and no examination log is written when a document is opened. Everything the log recorded came from the source document as opened; nothing in it depended on colours, Auto-colour or saving.
* The report now opens with these sections, before Session Profile:
  * Examination Details: when the report was generated, when the source document was opened and hashed, the application and Python versions, platform, computer name and operating-system user.
  * File Under Examination: file name, path, size, and the SHA-256 and MD5 taken when the document was opened. The file is hashed again when the report is generated, and the report states whether the hashes still match; if not, it gives the new hashes and states that the report describes the file as it was when opened.
  * Document Metadata: the properties from `docProps/core.xml` and `docProps/app.xml`, as the log listed them.
  * Parts Examined: each part, its description and how many paragraphs with text it holds. This replaces the one-line list of parts.
  * rsidR Values Discovered: each active rsidR value with its occurrence count, with the document root value marked.
  * Summary of Findings: the counts the log gave for the Timeline, Text Pasted from Another Document and Edits Not Colourized, with the earliest and latest dates recorded and each `w:rsidRPr` value not in `word/settings.xml`.
  * Locations and Page Numbers: the explanation of the Location, Page # and Paragraph # columns, which before had no heading.
* The source file name, MD5, generation time and version lines at the top of the report are replaced by the first two sections.
* Nothing is recorded about the source document until a report is generated or a colourized copy is saved. The question asked after opening a document says so.
* After Save As, the files-created window no longer lists an examination log.
* The colourization log and the saved colourized copy are unchanged from v1.9.2 apart from the version number: the colourized copies of the four sample documents are byte-identical to those saved with v1.9.2.
* Tested on the four sample documents, on a copy changed after opening (the report states that the hashes do not match), and with the real window under a virtual display on Linux. Not tested on Windows or with Word page-number lookup.
* Updated the application title, logs, user guide and README.md to version 1.10.

## v1.9.2 (2026-12-16), bug fix

* In the Session Profile section of the RSID report, the Dated events column read, for example, "4: 2026-12-14T08:30:00Z to 2026-12-14T09:54:00Z", where the number before the colon was easy to mistake for part of the date or a session number. It now reads "4 events, from 2026-12-14T08:30:00Z to 2026-12-14T09:54:00Z", "1 event, on …", or "N events, all on …" when every event has the same date. The note above the table says the column gives the number of events first.
* The examination log, preview, colours and the saved colourized copy are unchanged from v1.9.1. Reports for the four sample documents differ from v1.9.1 reports only in this column, the version and the generation time, and the colourized copies are byte-identical.
* Updated the application title, logs, user guide and README.md to version 1.9.2.

## v1.9.1 (2026-12-16), bug fix

* While the RSID report is generated, a Generating RSID Report window shows a progress bar and the current step: starting Word, each page-number lookup (every 10 paragraphs), each report section, each rsidR table, and saving. Before, the window appeared frozen with no feedback until the report was saved.
* While the window is open the main window takes no input: Open Document, Save As, Generate Report (including the menu command) and closing the main window do nothing, so the report always belongs to the open document. The files-created window, or an error message, appears after the progress window closes.
* The progress window can stop updating for a few seconds while Microsoft Word starts and opens the document, because that call does not return until Word is ready.
* Report content, logs, preview, colours and the saved colourized copy are unchanged from v1.9 apart from the version number. Reports for the four sample documents differ from v1.9 reports only in the version and generation time, and the colourized copies are byte-identical.
* Tested under a virtual display on Linux without Microsoft Word: the window appears, the bar advances, the other actions are ignored while it is open, and it closes before the files-created window. Not tested on Windows or with Word page-number lookup.
* Updated the application title, logs, user guide and README.md to version 1.9.1.

## v1.9 (2026-12-15)

* Added a report section, Text Pasted from Another Document, listing text whose `w:rsidRPr` value is not in the `w:rsids` table of `word/settings.xml`, with its location, page, paragraph, the session it was pasted in (its rsidR) and the source session value. Word keeps the formatting session value of text copied from another Word document but does not add it to the receiving document's table (Didriksen 2014; Joun et al. 2021). The section states that text pasted as plain text, text whose formatting was replaced, and text never reformatted in its source carry no such value.
* Such text is no longer listed under Text formatted in a different session.
* Added a report section, Session Profile, with one row for each rsidR value with recorded activity: characters, words, paragraphs created, separate places, largest stretch, parts, pages, formatting changed (passages and paragraphs), characters in runs whose `w:rsidRPr` equals their rsidR, characters deleted with Track Changes on, and dated events. The document root value (`w:rsidRoot`) is marked.
* Added a report section, Timeline, listing tracked changes (insertions, deletions, moves, formatting changes, table and section changes) and comments in order of the date as recorded (`w:date`), with the UTC date where Word also wrote one (`w16du:dateUtc`, or `word/commentsExtensible.xml` for comments), author, session, location, page and text. Comment replies and comments marked done are labelled from `word/commentsExtended.xml`. Adjacent changes of the same kind, author and date in one paragraph are combined.
* The three new sections follow the report heading, on landscape pages; Edits Not Colourized and Text by rsidR Value follow on portrait pages.
* Added Session Profile, Timeline (Tracked Changes and Comments) and Text Pasted from Another Document sections to the examination log.
* Preview, colours, occurrence counts and the saved colourized copy are unchanged from v1.8: the saved copies of the four sample documents are byte-identical to those saved with v1.8.
* Tested on the sample documents and on a new hand-built sample with text carrying an `w:rsidRPr` not in `settings.xml`, a tracked insertion, deletion and formatting change, and the sample's existing comment. The new sample was not made or opened in Word.
* Updated the application title, logs, user guide and README.md to version 1.9.
* Correction note (2026-12-15) for v1.8: the v1.8 table Text formatted in a different session also listed text pasted from another Word document with its formatting, presenting the source document's session value as a later formatting session of this document. Reports made with v1.8 that list `w:rsidRPr` values not in `word/settings.xml` should be generated again with v1.9. Colourized copies are not affected.

## v1.8 (2026-12-12)

* Added a section at the start of the RSID report, Edits Not Colourized by This Application, for edits the application records but does not colourize. It explains that the application deals with the text and that formatting applied in a different session is for a qualified examiner to examine manually, and lists the edits in four tables:
  * Text formatted in a different session: runs whose `w:rsidRPr` differs from their effective `w:rsidR`, with the text, the typing session and the formatting session. Adjacent runs with the same pair of sessions are combined.
  * Paragraph formatting changed in a different session: paragraphs whose `w:rsidP` differs from their `w:rsidR`, with the paragraph's style.
  * Paragraphs without text: blank lines and paragraphs holding only a picture, shape, object, or a page, column or section break, with the session that added each.
  * Sessions that left no visible text: rsidR values in `word/settings.xml` that are not the effective rsidR of any visible text, with the `w:rsid*` attributes where each appears, or "Not found in any part examined".
* The section states the limits: only the last formatting session is recorded, the attributes do not say what changed, their absence does not prove there was no later formatting, and formatting changes recorded by Track Changes are not analysed.
* Added an Edits Not Colourized section to the examination log, with a count of each kind of edit.
* The rsidR tables in the report now sit under a Text by rsidR Value heading (level 1), with each value as a level 2 heading.
* Tested on a document re-saved by Word in which a word was made bold, a word underlined, a word highlighted, a heading style applied and a blank line added; all five edits are listed.
* Preview, colours, occurrence counts and the saved colourized copy are unchanged from v1.7.2.
* Updated the application title, logs, user guide and README.md to version 1.8.

## v1.7.2 (2026-12-12)

* The files-created window shown after Save As now also lists the RSID report generated for the open document. If no report has been generated, it says so and points to Generate Report; if the report has since been moved or deleted, it says it can no longer be found.
* Updated the application title, logs, user guide and README.md to version 1.7.2.

## v1.7.1 (2026-12-12), bug fix

* Corrected Reset for automatically coloured values. While Auto-colour was on, Reset re-applied the same automatic colour, so it appeared to do nothing. Reset now steps back one level: a hand-picked colour returns to the automatic colour while Auto-colour is on (otherwise to no colour), and an automatic colour is removed.
* A value reset while Auto-colour is on stays uncoloured until Auto-colour is turned off and on again or another document is opened. Picking a colour for it by hand works as before.
* Updated the application title, logs, user guide and README.md to version 1.7.1.

## v1.7 (2026-12-12)

* Removed the Save button. Save replaced the last colourized copy saved without asking, while its earlier colourization logs stayed behind describing a file that no longer existed. Save As is now the only way to save; the system save dialog asks before replacing an existing file.
* Save As now suggests a new name in the source document's folder, made from the source name and the UTC date and time (`<source>_colourized_<YYYYMMDD-HHMMSS>.docx`), so each copy is kept with its own log by default.
* Added a "files created" window after Save As and after generating a report. After Save As it lists the colourized document, its colourization log and the examination log of the source document; after a report it lists the report. Open Folder opens the folder of the first file listed (with that file selected on Windows and macOS) and closes the window; Close or Esc closes it. This replaces the earlier message boxes.
* When a document opens, the application now asks whether to generate the RSID report, to help decide which rsidR values to colour.
* The report save dialog suggests a name in the source document's folder (`<source>_rsid_report_<YYYYMMDD-HHMMSS>.docx`), and the report can no longer be saved over the source document.
* The Generate Report button now becomes Open Report once a report has been generated for the open document, and opens that report with the system's default application. Opening a document, even the same one again, resets the button. If the report has been moved, renamed or deleted, Open Report says so and offers to generate a new one.
* Updated the application title, logs, user guide and README.md to version 1.7.

## v1.6 (2026-12-12)

* Added headers, footers, footnotes, endnotes and comments. Their parts are found through `word/_rels/document.xml.rels` and are read, previewed, reported and coloured with the same effective-rsidR rule as the body.
* Added text box support. Text in a text box uses the text box paragraph's `w:rsidR`. Text inside a text box, and text after a text box in the same paragraph, is now coloured in the saved copy. `mc:Fallback` copies of text boxes are coloured too, so older readers show the same colours, but they are not shown or counted twice.
* Added caption recognition. A caption is identified by the SEQ field from Insert Caption (labelled Caption (Figure), Caption (Table) and so on) or by the Caption style, and is labelled in the preview and report.
* Replaced regex-based saving with structured XML processing (lxml, installed with python-docx). Each coloured run gets a direct `w:color` that replaces any existing colour, including a theme colour, placed in schema order within `w:rPr`. Parts with no coloured text are copied unchanged.
* Save now refuses to write over the source document.
* The preview is grouped by part, with headings for each part and notes marking table cells, text boxes and captions.
* The RSID report has a new Location column (part, table cell, text box, caption, note or comment). Footnotes, endnotes and comments show the page of their reference mark in the body; text boxes show the page of their anchoring paragraph; headers and footers show a dash. The report header now includes the application version and the parts examined.
* The examination log has a new Story Parts Examined section.
* The colourization log replaces Affected runs with Occurrences and Text runs coloured, the latter counted from the saved file, in total and per part.
* Changed: occurrence counts now include all parts, so they are higher than in earlier versions for the same document. Text-box paragraphs are no longer counted twice or included in body paragraph numbers, so body paragraph numbers can differ from earlier reports for documents with text boxes.
* Run text is now read in document order, so a tab or line break appears where it occurs in the run rather than after the run's text.
* Updated the application title, logs, user guide and README.md to version 1.6.
* Known limitations: automatic list numbers and bullets are not coloured (Word takes their colour from the paragraph mark), and text in charts, SmartArt and embedded objects is not read or coloured.

## v1.5.1 (2026-12-10), bug fix

* Corrected saved colourization for paragraphs that follow an empty paragraph. Word writes an empty paragraph as a self-closing `<w:p .../>` tag. Earlier versions read that tag as the start of a paragraph, so the next paragraph's inheriting runs were resolved against the empty paragraph's rsidR and could be saved without their colour. The preview and RSID report were not affected.
* Applied the same correction to self-closing empty runs (`<w:r .../>`).
* Colourized copies saved with v1.5 or earlier may be missing colour and should be saved again from the original source file.
* Updated the application title, logs, user guide and README.md to version 1.5.1.
* Known issue: text inside text boxes and shapes, and text that follows a text box in the same paragraph, may not be coloured in the saved copy. Fixed in v1.6.

## v1.5 (2026-12-10)

* Added an Auto-colour checkbox below the rsidR pane header. It colours every rsidR value that has no hand-picked colour; unticking it removes only the automatic colours. Manual colouring is unchanged and always takes priority.
* Automatic colours are derived from the rsidR value: hue from an MD5 hash of the value, darkened until contrast with white is at least 4.5:1. The same value gets the same colour in every document and session.
* Reset now returns an rsidR value to its automatic colour while Auto-colour is on. Clear All now also turns Auto-colour off.
* Auto-colour stays on when another document is opened and is applied to it.
* Colourization log now records Auto or Manual for each colour (new Assigned column), the Auto-colour state with automatic/manual counts, and the colour method.
* Status bar now shows how many colours are automatic and how many are manual.
* Corrected the RSID report reusing the page-number map from the first document opened in a session. The map is now cleared whenever a document is opened.
* Corrected a stray "f" before the "Colour (hex)" column heading in the colourization log.
* Updated the application title, logs, user guide and README.md to version 1.5.

## v1.4

* Corrected colour application so that runs inheriting rsidR from their parent paragraph are colourized when the document is saved.
* Replaced regex-based XML modification with structured XML processing for more reliable handling of WordprocessingML.
* Preserved existing run formatting while adding or updating the w:color property.
* Added a persistent vertical scrollbar to the rsidR Values pane.
* Improved mouse-wheel scrolling when the pointer is positioned over an rsidR row or one of its controls.
* Updated the application title, logs, and documentation to version 1.4.
* Updated the user guide and README.md to describe inherited paragraph-level rsidR values, scrolling, and output-validation procedures.

> **Correction (recorded in v1.5.1):** the v1.4 item "Replaced regex-based XML modification with structured XML processing" does not match the code. The v1.4 script, and v1.5 and v1.5.1 after it, still modify `word/document.xml` with regular expressions. Structured XML processing is used for reading (preview, counts and report) but not for saving. Saving was changed to structured XML processing in v1.6.
