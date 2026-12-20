# AfterWord

AfterWord is a native Windows desktop writing application. It opens as a Windows program; it is not a website and does not need a browser or an internet connection.

## Run it

Open [`AfterWord-Updated/AfterWord.exe`](AfterWord-Updated/AfterWord.exe), or double-click the `AfterWord.lnk` shortcut in this folder. This build requires the **.NET 10 Windows Desktop Runtime**. To build from source with the .NET 10 SDK, open PowerShell in this folder and run `.\launch.ps1`.

## Features

- Black and charcoal desktop interface with a centered writing page
- Dark, white, and aged-paper page themes with readable editor selection and caret colors
- Multi-chapter manuscripts with create, switch, rename, duplicate, and delete actions
- Chapter pages that split automatically as you write, plus manual page breaks with Ctrl+Enter
- Continuous page numbers across chapters, placed left, center, or right in the header or footer
- Editable running headers and footers with `{chapter}`, `{document}`, and `{page}` placeholders
- A4 and Letter page sizes, selection based font and size controls, including Courier New, Times New Roman, bundled Special Elite (free vintage typewriter style), and Secret Service Typewriter (requires an installed licensed font), paragraph alignment, line spacing, text color, and paper themes
- Autosaved local recovery copy, named `.afterword` manuscripts, and version snapshots
- Editing tools including undo/redo, find, replace, spelling support, and clipboard editing
- Novel, short story, and screenplay modes, with screenplay formatting shortcuts
- Screenplay starter template with Courier 12 screenplay pages, scene/action/dialogue/character/transition formatting, contextual INT./EXT. and transition suggestions, and reusable character cues
- Story notes, writing timer, daily word goal, and focus mode
- PDF and DOCX export, plus TXT, HTML, and AfterWord JSON backup
- Printing through the Windows print dialog

## Saving and file formats

AfterWord keeps a recovery copy locally while you write. **Save** creates or updates a portable `.afterword` manuscript. Existing `.nighttype` manuscripts still open. If a named file can no longer be written, AfterWord preserves the recovery copy, reports which file was blocked, and lets you use Save As to choose another location.

PDF and DOCX are available in the Save As and Export dialogs. Export asks whether to keep the current page theme and text appearance or use a clean white page. DOCX defaults to fixed page images rendered by the same page renderer as PDF, preserving the page colors, headers, footers, page numbers, and text positions in Word. DOCX also offers an editable-text mode; Word can reflow that version if fonts or layout settings differ. PDF uses high-resolution page images, so its text is not selectable or searchable.
