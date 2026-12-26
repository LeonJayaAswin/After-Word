# AfterWord

AfterWord is a native Windows desktop writing application. It opens as a Windows program; it is not a website and does not need a browser or an internet connection.

## Run it

Open [`AfterWord-Updated/AfterWord.exe`](AfterWord-Updated/AfterWord.exe), or double-click the `AfterWord.lnk` shortcut in this folder. This build requires the **.NET 10 Windows Desktop Runtime**. To build from source with the .NET 10 SDK, open PowerShell in this folder and run `.\launch.ps1`.

## Import a PDF

Choose **Import PDF** (Ctrl+Shift+I) or select a PDF in **Open**. AfterWord displays the original pages in a separate local window using the Microsoft Edge WebView2 Runtime. You can search, zoom, print, and write document notes without changing the page layout or replacing the current manuscript. Click **Edit text**, select a text segment and press Enter to apply or Escape to cancel. Editing uses Python 3.14 and the bundled PyMuPDF 1.26.7 engine. Horizontal Arial, Times New Roman and Courier New text in supported styles can be replaced within the available space.

**Save AfterWord** stores the PDF and notes together in a portable .afterword file. Reopen it with **Open** in this version of AfterWord. **Export PDF** writes the current PDF including applied text edits without notes, added headers, or page numbers.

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
- Novel and Screenplay modes. Older Short story drafts open in Novel mode.
- Ctrl+G opens the manuscript navigator. Search across chapters or filter for scene headings, draft flags and repeated words. Double-click a result to jump to it.
- Right-click a chapter to move it up or down. Use the bottom zoom controls for 50–200% magnification. Click the percentage to reset.
- Press F1 or click Shortcuts below the editor for the keyboard guide. Hover over a toolbar control to see its shortcut. Ctrl+L, Ctrl+E, Ctrl+R and Ctrl+J align paragraphs. Ctrl+Z undoes and Ctrl+Y or Ctrl+Shift+Z redoes.
- Blank screenplay lines stay clear until you type. Screenplay suggestions appear as faint text at the cursor. Tab accepts, Ctrl+Space cycles through suggestions, and Esc dismisses the preview. Only accepted text is saved or exported.
- Text color and Page color share the formatting toolbar. Page setup controls paper size, headers, footers and numbering.
- The screenplay template replaces the current chapter after confirmation and selects [LOCATION] in the first scene.
- Screenplay starter template with Courier 12 screenplay pages, scene/action/dialogue/character/transition formatting, contextual INT./EXT. and transition suggestions, and reusable character cues
- Story notes, writing timer, daily word goal, and focus mode
- PDF and DOCX export, plus TXT, HTML, and AfterWord JSON backup
- Printing through the Windows print dialog

## Saving and file formats

AfterWord keeps a recovery copy locally while you write. **Save** creates or updates a portable `.afterword` manuscript. Existing `.nighttype` manuscripts still open. If a named file can no longer be written, AfterWord preserves the recovery copy, reports which file was blocked, and lets you use Save As to choose another location.

PDF and DOCX are available in the Save As and Export dialogs. Export asks whether to keep the current page theme and text appearance or use a clean white page. DOCX defaults to fixed page images rendered by the same page renderer as PDF, preserving the page colors, headers, footers, page numbers, and text positions in Word. DOCX also offers an editable-text mode; Word can reflow that version if fonts or layout settings differ. PDF uses high-resolution page images, so its text is not selectable or searchable.
