# Nighttype

Nighttype is a native Windows desktop writing application. It opens as a Windows program; it is not a website and does not need a browser or an internet connection.

## Run it

Open [`Nighttype-Desktop/Nighttype.exe`](Nighttype-Desktop/Nighttype.exe). This build requires the **.NET 10 Windows Desktop Runtime**. To run the source with the .NET 10 SDK, open PowerShell in this folder and run `.\launch.ps1`.

## Features

- Black and charcoal desktop interface with a centered, dark page canvas
- Multi-chapter manuscripts with create, switch, rename, duplicate, and delete actions
- Chapter pages that split automatically as you write, plus manual page breaks with Ctrl+Enter
- Continuous page numbers across chapters, placed left, center, or right in the header or footer
- Editable running headers and footers with `{chapter}`, `{document}`, and `{page}` placeholders
- A4 and Letter page sizes, writing typeface, type size, text tone, and spacing controls
- Autosaved local recovery copy, named `.nighttype` manuscripts, and version snapshots
- Editing tools including undo/redo, find, replace, spelling support, and clipboard editing
- Novel, short story, and screenplay modes, with screenplay formatting shortcuts
- Story notes, writing timer, daily word goal, and focus mode
- TXT and Markdown import; TXT, HTML, and Nighttype JSON export; printing through the Windows print dialog

## Saving and file formats

Nighttype keeps a recovery copy locally while you write. **Save** creates or updates a portable `.nighttype` manuscript. If a named file can no longer be written, Nighttype preserves the recovery copy, reports which file was blocked, and lets you use Save As to choose another location.

PDF and DOCX import/export are not included. Printing can use any printer installed in Windows, including a PDF printer.
