# Quote whitener

A static page that turns the quote marks around listed sentences white in a `.docx`. It runs in the browser; files are not uploaded.

- Only quote marks around the listed sentences change. Text, fonts and layout stay the same.
- Covers the body, tables, text boxes, headers, footers, footnotes and endnotes.
- A sentence must sit within one paragraph. Only `.docx` is supported.
- The marks are hidden visually only. They remain in copied or extracted text.

Uses [JSZip](https://stuk.github.io/jszip/) (`vendor/jszip.min.js`, MIT).
