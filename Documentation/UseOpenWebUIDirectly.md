# Use Open WebUI Directly

## Overview

Since the latest Open WebUI versions, you can generate almost every kind of file directly from Open WebUI — documents (`.docx`), presentations (`.pptx`), spreadsheets (`.xlsx`), PDFs, CSV files, and more.

The key point: this works **mainly through a terminal / code-execution tool** connected to Open WebUI — for example **OpenTerminal**, or any similar tool that lets the model run code in a terminal on the server side. It is not a matter of "native" OWUI file-generation features (artifacts and the like): what makes it work is the model writing and executing Python code through the connected terminal.

If your needs are simple enough, you may not need to install and maintain this MCP tool at all. This guide explains how the terminal-based workflow works, and what this tool adds on top of it.

## How it works with a terminal (e.g. OpenTerminal)

An **OpenTerminal**-style integration lets the model run Python (or other) code in a server-side environment and produce real files from it. Typical workflow:

1. The administrator connects Open WebUI to a terminal / code-execution tool (e.g. OpenTerminal).
2. You ask the model, in natural language, to generate the file you need.
3. OWUI runs Python code in the terminal, using libraries such as `python-docx`, `openpyxl`, `python-pptx`, `reportlab`, or the standard library (`csv`, `zipfile`, ...).
4. The generated file is saved in the execution environment and returned to the chat, where it can be downloaded.

### Generic prompt example

```
Generate an Excel spreadsheet (.xlsx) containing a monthly budget report:
- Column A: expense category
- Column B: monthly amount
- A total row at the bottom
Save the file and make it available for download in the chat.
```

This approach is powerful because it relies on general-purpose code generation rather than a fixed set of templates — but it requires the terminal/code-execution service to be set up and secured by your administrator.

## What this MCP tool adds

The terminal already covers most day-to-day generation needs. The **MCPO-File-Generation-Tool** is worth installing when you need capabilities it provides in a more structured, dedicated way:

- **Templates**: generate documents based on your own default `.docx` / `.pptx` / `.xlsx` templates.
- **Native review comments**: add real Word/PowerPoint/Excel review comments to generated or existing documents.
- **Document editing & inspection**: inspect the full structure of an existing document (paragraphs, tables, slides, cells), then structurally edit it (insert/delete elements, apply content edits) — all through Open WebUI file uploads.
- **Archiving**: multi-file generation packaged in one call, including `.7z` archives in addition to `.zip` and `.tar.gz`.
- **Image sourcing**: integrate stock images (Unsplash, Pexels) or AI-generated images (Stable Diffusion, DALL-E, Gemini) into generated documents.
- **Dedicated Docker deployment**: one self-contained stack (MCP server + file server), without having to secure a general-purpose code-execution service.

👉 See the main [README](../README.md) for the full list of tools and setup instructions.
