---
name: office-preview
description: Open and preview local or remote PDF (.pdf), Word (.doc, .docx), PowerPoint (.ppt, .pptx), and Excel (.xls, .xlsx, .csv) documents inside Antigravity and Hakimi's side panel or inline in chat. Use whenever the user asks to preview, view, open, or display an Office document or PDF in the UI.
---

# Office & PDF Preview

This plugin provides dual-engine high-fidelity document previewing across **Antigravity.app** and **哈基米.app**:

1. **Automatic File Viewer Interception**:
   - Clicking any `.pdf`, `.docx`, `.doc`, `.pptx`, `.ppt`, `.xlsx`, or `.xls` file in the workspace file tree, `Cmd+P` search, Overview **Documents** section, or chat `file://` link automatically opens the interactive **Office & PDF Preview** viewer tab (via the local Sidecar on local windows without any 10 MiB limit, and via the MCP App `file` entrypoint in Remote SSH windows).
2. **Agent-Driven Side Panel or Inline Preview**:
   - To open a specific document in the right-hand side panel for the user (and optionally jump to a specific page or slide), call the `preview_office_document` MCP tool (`office-preview_viewer`) with `{"filePath": "/absolute/path/to/file.pptx", "page": 1}`.
   - To embed a compact interactive document preview directly inline in the conversation reply, call `preview_office_inline` with `{"filePath": "/absolute/path/to/file.pdf"}`.
   - You can also surface a one-click sidecar pill `[Office Preview](sidecar://office-preview/viewer/)` when the user wants to browse workspace Office/PDF files.
