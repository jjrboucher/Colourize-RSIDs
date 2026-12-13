# Change Log

Newest version first.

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
