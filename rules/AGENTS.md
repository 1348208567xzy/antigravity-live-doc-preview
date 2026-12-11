# Live Doc Preview Rule

When creating, editing, or iterating on visual or binary documents (such as `.docx`, `.pptx`, `.xlsx`, `.pdf`, `.html`, `.md`, `.csv`, `.svg`, or images) for the user:

- Call `preview_file` (from the `live-doc-preview` plugin) with the absolute file path as soon as the first draft file is written or when switching to a new output file, so the Live Doc Preview side pane opens automatically and lets the user watch changes in real time.
- As you make subsequent edits to the same file, you do not need to reopen the pane unless switching to a new path—the side pane polls and auto-refreshes automatically.
- When the user sends `[实时预览修改意见]` feedback (referencing a file, page, slide, cell, or quoted text), apply the requested revision to that exact file/section so the preview updates live.
