# MS Word - Colourize text based on rsidR values

**Version 1.8**

## VALIDATE YOUR FINDINGS

This application assists with identifying visible text associated with Microsoft Word `w:rsidR` revision-save identifiers. Always validate findings you intend to rely on by examining the underlying OOXML: `word/document.xml` for the body, and the header, footer, note and comment parts for text held there. RSID analysis is corroborative and should not be treated as conclusive authorship attribution.

## Overview

Open a `.docx` file and the application identifies active `rsidR` values, lists them in the left pane, and shows their occurrence counts in descending order. It then asks whether to generate the RSID report, which helps you decide which values to colour. Colours can be assigned by hand, automatically with **Auto-colour**, or both. The document preview updates immediately.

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

After saving, a window lists the files created: the colourized document, its colourization log, and the examination log written when the source document was opened (which may be in a different folder). It also lists the RSID report if one has been generated for the document, or says that none has been generated yet. **Open Folder** opens the folder of the colourized document, with the file selected on Windows and macOS, and closes the window. **Close** (or Esc) closes it.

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

The report can be generated in two ways: answer **Yes** when the application asks after opening a document, or use **Generate Report** at any time. The save dialog suggests a name in the source document's folder, made from the source name and the UTC date and time (for example `Contract_rsid_report_20261212-210606.docx`). The report cannot be saved over the source document. After saving, a window names the report, with **Open Folder** and **Close** buttons.

The report is a Word document. It opens with the source file name and MD5, the time generated, the application version, and the parts examined. Next comes the section **Edits Not Colourized by This Application** (see below), then **Text by rsidR Value**, where each active rsidR value has a table with four columns:

- **Location**: the part holding the text and, where relevant, its table cell, text box or caption.
- **Page #**: for body text, its page; for a text box, the page of the paragraph it is anchored to; for a footnote, endnote or comment, the page of its reference mark in the body. Headers and footers appear on several pages and show a dash.
- **Paragraph #**: body paragraphs are counted from the start of the document, including table cells; for a text box, header, footer, note or comment, paragraphs are counted within that item.
- **Extracted Text Segments**: the text with that effective rsidR value.

Page-number resolution uses Microsoft Word automation through `pywin32`; when Word automation is unavailable, page numbers show `?`. Page numbers come from Word's own paragraph count; spot-check them against the document, particularly after tables.

### Edits not colourized

The application deals with the text: it colours text by the session in which it was typed. Word also records sessions that changed formatting or added paragraphs without text, for example a word typed in one session and made bold in another. The application does not colourize these edits. Formatting applied in a different session is for a qualified examiner to examine manually.

To support that examination, the report opens with a section, **Edits Not Colourized by This Application**, that lists these edits in four tables:

- **Text formatted in a different session**: runs whose `w:rsidRPr` differs from their effective `w:rsidR`, with the text, the session it was typed in and the session it was formatted in.
- **Paragraph formatting changed in a different session**: paragraphs whose `w:rsidP` differs from their `w:rsidR`, for example a heading style applied later, with the paragraph's style.
- **Paragraphs without text**: blank lines, and paragraphs holding only a picture, shape, object, or a page, column or section break, with the session that added each.
- **Sessions that left no visible text**: rsidR values in `word/settings.xml` that are not the effective rsidR of any visible text, with the attributes where each appears. A value found nowhere may belong to text later deleted, or to a session that left nothing in the document.

These attributes record only the last session in which formatting changed, and they do not say what changed (for example bold or a different font). Their absence does not prove that no later formatting took place. Paragraph formatting can change for routine reasons, such as applying a style. Formatting changes recorded by Track Changes are not analysed.

### Open Report

Once a report has been generated for the open document, **Generate Report** changes to **Open Report**, which opens that report in Word. The report does not depend on colours, so generating it again for the same document with the same version gives the same content; only the generation time, and possibly the page numbers (which depend on Word), can differ.

- Opening a document, even the same one again, resets the button to **Generate Report**. Use this to produce a new report, for example if the first one had no page numbers because Word was not available.
- If the report has been moved, renamed or deleted, **Open Report** says so and offers to generate a new one.
- The application does not look for reports made in earlier sessions. Each report records the source document's MD5, which shows which document it belongs to.

### Earlier report issue

Version 1.4 could show page numbers from the first document opened in a session on a report for a later document. Version 1.5 fixed this. Regenerate any v1.4 report produced after more than one document had been opened in the same session.

## Recommended workflow

1. Open the original document. When asked, generate the RSID report (or use **Generate Report** later).
2. Review the RSID report.
3. Filter for rsidR values of interest.
4. Assign colours by hand, or turn on Auto-colour and then pick your own colours for the values of interest.
5. Save a colourized copy with **Save As...**.
6. Validate important findings in the XML part named by the report's Location column.

## Logging

Opening a document creates an examination log. It records the file hashes, document metadata, the rsidR values found and, from v1.6, a **Story Parts Examined** section listing each part read and how many paragraphs with text it holds. From v1.8 it also has an **Edits Not Colourized** section that counts the edits listed in the report's section of the same name.

Saving a colourized copy creates a colourization log. It records source/output hashes, original metadata, assigned rsidR values, the associated hex/RGB colours, and whether each colour was assigned **Auto** or **Manual**. It also records whether Auto-colour was on and the method used to produce automatic colours. From v1.6 the summary gives two counts:

- **Occurrences**: the number of `w:rsidR` attributes holding the coloured values, across all parts;
- **Text runs coloured**: the number of runs with visible text actually coloured in the saved file, in total and for each part.

These replace the **Affected runs** figure used up to v1.5.1, which was the occurrence count and could overstate how much text a colourized copy contains.

Both logs record the application version. Retain these logs with the analytical work product where reproducibility is required. Keep each colourized copy under its own name, as Save As suggests, so every copy has a matching colourization log.

## Known limitations

- **Results differ between versions.** From v1.6, occurrence counts include headers, footers, notes and comments, so they are higher than in earlier versions for the same document. Text-box paragraphs are no longer counted twice or included in body paragraph numbers. Compare counts, paragraph numbers and colours only between outputs produced by the same version.
- **List numbers and bullets.** Automatic list numbers and bullets are not coloured: Word takes their colour from the paragraph mark, which the application does not change.
- **Charts, SmartArt and embedded objects.** Text in these is not read or coloured.
- **Formatting changed in a later session.** Bold, highlight, a font or a style applied in a later session is not colourized; the text keeps the colour of the session in which it was typed. The report lists these edits so that a qualified examiner can manually examine the formatting applied in a different session.
- **Similar automatic colours.** See [Auto-colour](#auto-colour).
- **Occurrence counts.** A non-zero rsidR occurrence count does not guarantee visible coloured text. Some identifiers relate to structure or formatting rather than a text-bearing run.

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

If a packaged `.exe` is provided, it can be used instead of running the Python script directly. The `.exe` must be rebuilt from the v1.8 script to include these changes; check that its title bar shows v1.8.
