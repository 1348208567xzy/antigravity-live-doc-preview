---
name: live-preview
description: Open and drive the Live Doc Preview side pane so the user can watch documents, slides, spreadsheets, PDFs, media, and code update in real time and send review feedback back to chat.
---

# Live Doc Preview

Use `preview_file` with an absolute `path` whenever generating or revising `.docx`, `.pptx`, `.xlsx`, `.pdf`, `.md`, `.html`, `.svg`, images, or any file the user wants to inspect visually as you work.

## Workflow

1. Create or update the target file on disk.
2. Call `preview_file` with `{"path": "<absolute-path>"}` (and optional `mode: "office_pdf"` if the user requests exact Microsoft Office print layout).
3. Continue iterating on the file; the side pane auto-refreshes on save.
4. Respond directly to `[实时预览修改意见]` messages that include page/slide/cell locations and quoted snippets.
