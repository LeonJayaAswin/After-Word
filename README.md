# Nighttype

Nighttype is a native Windows desktop writing application. It opens as a Windows program; it is not a website and does not need a browser or an internet connection.

## Run it

Open [`Nighttype-DragText/Nighttype.exe`](Nighttype-DragText/Nighttype.exe). This build requires the **.NET 10 Windows Desktop Runtime**. To build from source with the .NET 10 SDK, open PowerShell in this folder and run `.\launch.ps1`.

## Features

- Black and charcoal desktop interface with a centered writing page
- Dark, white, and aged-paper page themes with readable editor selection and caret colors
- Multi-chapter manuscripts with create, switch, rename, duplicate, and delete actions
- Chapter pages that split automatically as you write, plus manual page breaks with Ctrl+Enter
- Continuous page numbers across chapters, placed left, center, or right in the header or footer
- Editable running headers and footers with `{chapter}`, `{document}`, and `{page}` placeholders
- A4 and Letter page sizes, writing typeface, type size, text tone, and spacing controls
- Autosaved local recovery copy, named `.nighttype` manuscripts, and version snapshots
- Editing tools including undo/redo, find, replace, spelling support, and clipboard editing
- Optional paragraph move mode with center alignment guides; ordinary typing stays unchanged until enabled
- Novel, short story, and screenplay modes, with screenplay formatting shortcuts
- Story notes, writing timer, daily word goal, and focus mode
- TXT, Markdown, DOCX, and text-based PDF import
- PDF and DOCX export, plus TXT, HTML, and Nighttype JSON export
- Printing through the Windows print dialog

## Saving and file formats

Nighttype keeps a recovery copy locally while you write. **Save** creates or updates a portable `.nighttype` manuscript. If a named file can no longer be written, Nighttype preserves the recovery copy, reports which file was blocked, and lets you use Save As to choose another location.

PDF and DOCX are available in the Import, Save As, and Export dialogs. Export asks whether to keep the current page theme and text appearance or use a clean white page. DOCX defaults to fixed page images rendered by the same page renderer as PDF, preserving the page colors, headers, footers, page numbers, and text positions in Word. DOCX also offers an editable-text mode; Word can reflow that version if fonts or layout settings differ. Fixed-page DOCX pages include their text in image descriptions so importing them back into Nighttype restores the writing. PDF uses high-resolution page images, so its text is not selectable or searchable. PDF import extracts embedded text and does not run OCR on scanned pages.
