# Change Log

Newest version first.

## v1.5.1 (2026-12-10), bug fix

* Corrected saved colourization for paragraphs that follow an empty paragraph. Word writes an empty paragraph as a self-closing `<w:p .../>` tag. Earlier versions read that tag as the start of a paragraph, so the next paragraph's inheriting runs were resolved against the empty paragraph's rsidR and could be saved without their colour. The preview and RSID report were not affected.
* Applied the same correction to self-closing empty runs (`<w:r .../>`).
* Colourized copies saved with v1.5 or earlier may be missing colour and should be saved again from the original source file.
* Updated the application title, logs, user guide and README.md to version 1.5.1.
* Known issue: text inside text boxes and shapes, and text that follows a text box in the same paragraph, may not be coloured in the saved copy. See README.md, Known limitations.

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

> **Correction (recorded in v1.5.1):** the v1.4 item "Replaced regex-based XML modification with structured XML processing" does not match the code. The v1.4 script, and v1.5 and v1.5.1 after it, still modify `word/document.xml` with regular expressions. Structured XML processing is used for reading (preview, counts and report) but not for saving.
