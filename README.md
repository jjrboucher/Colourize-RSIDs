# MS Word - Colourize text based on rsidR values

**Version 1.5.1**

## VALIDATE YOUR FINDINGS

This application assists with identifying visible text associated with Microsoft Word `w:rsidR` revision-save identifiers. Always validate findings you intend to rely on by examining the underlying OOXML, especially `word/document.xml`. RSID analysis is corroborative and should not be treated as conclusive authorship attribution.

## Overview

Open a `.docx` file and the application identifies active `rsidR` values, lists them in the left pane, and shows their occurrence counts in descending order. Colours can be assigned by hand, automatically with **Auto-colour**, or both. The document preview updates immediately.

The application uses an **effective rsidR** rule for visible text: a run's own `w:rsidR` takes precedence; if the run does not carry one, the containing paragraph's `w:rsidR` is used. The preview, the RSID report and the saved colourized document all use this same rule.

## Assigning colours by hand

Select a row's colour swatch or rsidR label to open the colour picker. Manual colouring is always available, so an examiner with a colour-vision deficiency can choose colours they can tell apart. A colour picked by hand always takes priority over an automatic colour.

- **Reset** returns one rsidR value to its default: its automatic colour while Auto-colour is on, otherwise no colour.
- **Clear All** removes every colour, manual and automatic, and turns Auto-colour off.

## Auto-colour

Tick the **Auto-colour** checkbox (below the rsidR pane header) to give every rsidR value that has no hand-picked colour an automatic colour. Untick it to remove the automatic colours; hand-picked colours stay. Auto-colour stays on when another document is opened and is applied to that document too.

Automatic colours are worked out from the rsidR value itself:

- the hue comes from an MD5 hash of the rsidR value, so similar values do not get similar colours;
- the colour is darkened until it has at least 4.5:1 contrast against a white page (the WCAG level for body text);
- the same rsidR value gets the same colour in every document and every session.

Automatic colours differ by hue alone, and with many rsidR values some will look alike; two values can occasionally get the same colour. Identify values by their hexadecimal value, not by colour, and pick colours by hand for the values that matter to your analysis.

## rsidR pane, scrolling, and filtering

The rsidR pane includes a persistent vertical scrollbar. Use the scrollbar or mouse wheel to move through all active values. The filter box can also locate a specific rsidR value; filtering does not remove or change colour assignments. Auto-colour applies to every value, including values hidden by the filter.

The status bar shows how many rsidR values have a colour and, when automatic colours are in use, how many are automatic and how many are manual.

## Saving a colourized version

Use **Save** or **Save As...** to create a colourized copy. The source file is not changed. Coloured text appears bold in the preview only; the saved copy changes the text colour and nothing else.

Version 1.5.1 fixes a save bug where a paragraph that came straight after an empty paragraph could lose its colour in the saved DOCX, even though the preview showed it. Earlier versions also had save problems:

| Saved with | Colour may be missing from |
|---|---|
| v1.3 | All text that inherits its rsidR from its paragraph |
| v1.4 and v1.5 | Paragraphs that follow an empty paragraph |

Where a colourized copy made with v1.5 or earlier is relied on, save it again from the original source file with v1.5.1 and keep the new colourization log.

A corresponding colourization log is created. It records source/output hashes, original metadata, assigned rsidR values, the associated hex/RGB colours, and whether each colour was assigned **Auto** or **Manual**. It also records whether Auto-colour was on and the method used to produce automatic colours.

The log's **Affected runs** figure is the occurrence count of the coloured rsidR values, not a count of runs actually changed in the saved file.

## rsidR Report

Use **Generate Report** to create a Word report mapping each active rsidR value to page number, paragraph number, and extracted text segments. Page-number resolution uses Microsoft Word automation through `pywin32`; when Word automation is unavailable, page numbers may not be populated.

Version 1.4 could show page numbers from the first document opened in a session on a report for a later document. Version 1.5 fixed this. Regenerate any v1.4 report produced after more than one document had been opened in the same session.

The recommended workflow is:

1. Open the original document.
2. Generate and review the RSID report.
3. Filter for rsidR values of interest.
4. Assign colours by hand, or turn on Auto-colour and then pick your own colours for the values of interest.
5. Save a colourized copy.
6. Validate important findings against `word/document.xml`.

## Logging

Opening a document creates an examination log. Saving a colourized copy creates a colourization log. Both record the application version. Retain these logs with the analytical work product where reproducibility is required.

## Known limitations

- **Text boxes and shapes.** The save routine does not handle text boxes correctly. Text inside a text box, and text that follows a text box in the same paragraph, may not receive its colour in the saved copy, even though the preview shows it. Check these areas of the saved copy against the preview.
- **Similar automatic colours.** See [Auto-colour](#auto-colour).
- **Occurrence counts.** A non-zero rsidR occurrence count does not guarantee visible coloured text. Some identifiers relate to structure or formatting rather than a text-bearing run.

## Dependencies

- Python 3.11 or later
- `python-docx>=1.1.0`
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

### Version 1.5.1 (bug fix)

- Fixed saved colourization for paragraphs that follow an empty paragraph, and for empty runs.
- Updated the version number in the application title and logs so copies made with the fix can be told apart from copies made with 1.5.

### Version 1.5

- Added the Auto-colour checkbox, with readable automatic colours that are the same for an rsidR value in every document.
- Changed Reset and Clear All to work with Auto-colour; manual colouring is unchanged.
- Added Auto/Manual, Auto-colour state and colour method to the colourization log, and automatic/manual counts to the status bar.
- Fixed reports reusing page numbers from a previously opened document.
- Fixed a stray character before the "Colour (hex)" heading in the colourization log.

See `ChangeLog.md` for the full history.

## Executable version

If a packaged `.exe` is provided, it can be used instead of running the Python script directly. The `.exe` must be rebuilt from the v1.5.1 script to include these changes; check that its title bar shows v1.5.1.
