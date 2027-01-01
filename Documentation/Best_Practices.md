# 📂 File Generation & Archive Management System

🚀 A powerful, automated system to create, organize, and package files — from simple documents to full project archives — all in one go.

Whether you're building a project, generating reports, or archiving assets, this tool handles everything with precision, consistency, and elegance. Perfect for developers, content creators, and teams who value clean, reusable workflows.

---

## 🛠️ Available Tools

| Tool | Purpose | Format |
|------|--------|--------|
| `create_excel` | **Generate Excel files from arrays** | `.xlsx` |
| `create_csv` | **Create CSV files from structured data** | `.csv` |
| `create_pdf` | **Turn content into polished PDFs** | `.pdf` |
| `create_word` | **Build Word documents with rich formatting** | `.docx` |
| `create_file` | **Output any text-based file** (`.py`, `.html`, `.json`, `.xml`, `.md`, etc.) | Any |
| `create_presentation` | **Build dynamic presentations** | `.pptx` |
| `generate_and_archive` | **Pack multiple files into a single `.zip`, `.tar.gz`, or `.7z` archive** | `.zip`, `.tar.gz`, `.7z` |
| `edit_document` | **Edit existing files in-place** | `.docx`, `.xlsx`, `.pptx` |
| `review_document` | **Review and suggest improvements to existing files** | `.docx`, `.xlsx`, `.pptx`|

> 🔥 **Pro Tip**: Always use `generate_and_archive` when bundling multiple files — never mix individual creators!

---

## 📁 Example: .NET Console Project Structure

```bash
FactorialConsoleApp/
├── FactorialConsoleApp.sln
└── FactorialConsoleApp/
    ├── FactorialConsoleApp.csproj
    ├── Program.cs
    └── Properties/
        └── launchSettings.json
```

Clean, scalable, and ready for deployment. 🚀

---

## 🎨 Create a Presentation with Images

> 🎯 *"Generate me a PPTX presentation, with an image inside, on the theme of food."*

✅ Automatically:
- Creates 3+ slides with titles and content  
- Inserts relevant images from Unsplash  
- Applies a cohesive design theme  
- Delivers a polished `.pptx` file — ready to present! 🍽️✨

---

## 📄 Create a PDF with Visuals & Structure

> 📝 *"Generate me a PDF file, with images inside, on the theme of food."*

✅ Automatically:
- Uses Markdown formatting (headings, lists, sections)  
- Embeds high-quality images from Unsplash  
- Outputs a professional, readable document — ideal for reports or portfolios 📊🖼️

---

## 📦 Create a `tar.gz` Archive with Multiple Files

> 📌 *"Hi, create 2 files (1 PDF and 1 PPTX) in a tar.gz archive on the theme of modern food."*

### ✅ PDF Requirements:
- Markdown with titles, subtitles, and bullet points  
- Images (e.g., `image_query: modern food innovation`)  

### ✅ PPTX Requirements:
- At least 3 slides  
- Each with a title and descriptive content  
- An image on each slide  
- Title: **"Modern Food: Innovation and Sustainability"**

📦 The result? A single, compressed `.tar.gz` file — perfect for sharing or deployment. 🔗

---

## 📚 Summarise a Topic in a PDF

> 📝 *"Summarise the subject in a PDF file."*  
> 📝 *"Summarise the topic for me in a PDF file with images."*

✅ Automatically:
- Extracts key points  
- Structures content clearly  
- Adds visuals where relevant  
- Delivers a professional, ready-to-use document in minutes 📄✨

---

## ✅ Key Rules & Best Practices

- 🚫 **Never use** `create_file`, `create_csv`, etc. **before** `generate_and_archive` — it’s strictly forbidden.
- ✅ Always use `generate_and_archive` for **any** multi-file packaging.
- 🖼️ Image queries like `![Search](image_query: nature landscape)` are fetched automatically from Unsplash. For pdf/docx content, the flat form `{"type": "image", "query": "..."}` is accepted — the nested wrapper form `{"image": {"query": "..."}}` is also accepted and normalized automatically; any other structure is rejected with a guided error.
- 🔐 File persistence: `persistent=True` (keeps files forever) or `persistent=False` (auto-delete).
- 🔗 The **only** valid download link is provided by the tool — no fake paths!
- ⚠️ Always check the **`warnings`** list in the response of `create_file` / `generate_and_archive`: it aggregates ALL non-fatal warnings (`template_warning`, `upload_warning`, ...) so they are never silently missed. The individual `template_warning` / `upload_warning` fields are kept for backward compatibility.
- 📦 The `_YYYYMMDD_HHMMSS` suffix appended to `archive_name` is **automatic and cannot be disabled** — it guarantees uniqueness (e.g. `archive_name="report"` produces `report_20270101_191426.zip`).
- 🔁 **Anticipate `upload_to_owui=true` if post-generation verification or editing is expected**: only files (or archives) generated with `upload_to_owui=true` come with an `owui_file_id` usable with `full_context_document` / `edit_document` / `review_document`. Files that exist only on the export server (plain download URLs) are **not editable**.
- 🌐 Download URLs containing non-ASCII file names are **percent-encoded** (standard HTTP behavior, e.g. `документ.yaml` is served as `%D0%B4%D0%BE%D0%BA%D1%83%D0%BC%D0%B5%D0%BD%D1%82.yaml`): this is normal — the link works as-is in browsers and download tools.
- 🧩 Structured parameters are forgiving: `data` / `files_data` / `slides_data` passed as a JSON **string** are parsed automatically; anything else is rejected with an explicit guided error (never a raw traceback).

---

## 📊 Excel (XLSX): Templates & Formulas — Important

### Template layout offset (content is NOT necessarily written at A1)

When `use_template=true` (the default) and an XLSX template is configured, the content is written **relative to the template layout**, not at `A1`. The first data cell is driven by the template (e.g. the default template starts content at **`B5`**, with the title zone around `B3`). When a template is applied, the `create_file` / `generate_and_archive` response includes a **`template_warning`** field naming the actual start cell **and the formula shift that was applied**.

### Formula reference shifting is now AUTOMATIC

Write formulas in `content` (e.g. `=B7*C7`, `=SUM(E7:E10)`) **as if the content started at the top-left of the content area** (an `A1` origin). When a template with a non-trivial layout offset is applied, the generator **automatically shifts the RELATIVE cell references** by the real template offset before writing, so the formulas keep pointing at the right cells:

- with the default template (offset **+4 rows / +1 column**, start cell `B5`): `=B7*C7` becomes `=C11*D11` and `=SUM(E7:E10)` becomes `=SUM(F11:F14)`;
- **ABSOLUTE references** (prefixed with `$`, e.g. `$B$7`, `B$7`, `$C7`) are **never shifted** — use them only when you deliberately want a fixed cell;
- the applied offset is reported in the `template_warning` of the response (e.g. « relative formula references were automatically shifted by +4 row(s) / +1 column(s) to match the template layout »).

**Documented limitations of the shift (pragmatic regex-based, no external dependency):**

- string literals inside formulas (e.g. `=CONCAT("B7",B7)`) are skipped — only the code outside quotes is scanned;
- tokens embedded in identifiers are not treated as references (function names like `LOG10`, sheet names like `Sheet2` are safe);
- **cross-sheet references** (preceded by `!`, e.g. `Sheet2!A1`) are left **unchanged** — data on other sheets is not offset;
- a reference that would be shifted outside the grid (row/column < 1) is left unchanged.

**Recommendations:**

- ✅ After generating an XLSX **with a template**, verify the result with `full_context_document` (formula cells expose their formula in the `formula` field, plus the cached value in `text`) and check that formula references match the actual cell positions.
- ✅ Or use `use_template=false` when you want formulas written completely verbatim — the content then starts at `A1`, no shift is applied, and references are predictable.
- ✅ Without a template (or with a template whose content starts at `A1`, offset `(0,0)`), **no transformation is applied at all** — formulas are written exactly as provided.
- ℹ️ **Absolute references (`$`) are deliberately NOT shifted** by the formula shift — this is the intended behavior, not a bug: use relative references for content that follows the template layout, and absolute references only when you deliberately want a fixed cell.

### Formula language: written verbatim — use English function names for portability

Formulas are stored **exactly as provided** — no translation is ever applied by the generator (verified: openpyxl writes the formula string verbatim into the `.xlsx` file, e.g. `<f>SOMME(1;2)</f>`). The OOXML file format expects the **English canonical form** of function names (`SUM`, `AVERAGE`, `IF`, ...): spreadsheet applications display functions localized according to the client's language (a French-locale Excel displays `SOMME` for `SUM`), but the file itself contains the form you provided. If a localized name is written (e.g. `=SOMME(...)`), some spreadsheet applications may not recognize it (`#NAME?` error).

**Recommendation:** always write formulas with **English function names** (`SUM`, `AVERAGE`, `COUNTIF`, ...) for portability, regardless of the end-user's Excel language.

### The `@` prefix you see (e.g. `=@SOMME(...)`) is added by Excel, NOT by this tool

If you open a generated file and Excel displays `=@SOMME(D5:D7)` (or `=@SUM(...)`) instead of the formula you provided, **the stored file is correct**. The generator (openpyxl) writes the formula **verbatim** — verified at the raw XML level: the stored cell content is `<f>SOMME(D5:D7)</f>`, with no `@` character anywhere in the `.xlsx`. The formula-shift feature likewise never inserts `@`.

The `@` is added by **Excel itself when opening/displaying the file**: since Excel 2010/365, `@` is the **implicit intersection operator**. When Excel encounters a legacy formula (or a formula written by a third-party tool without modern dynamic-array metadata), it transparently prepends `@` to express "evaluate this formula in the current row/column context only". This is a display/compatibility artifact of Excel — other viewers (LibreOffice, Google Sheets, some previews) may show it too. The formula remains functionally equivalent, and if the user re-saves the file from Excel, the `@` becomes part of the stored formula.

**How to avoid ambiguity:** write formulas with **English canonical function names** (`=SUM(D5:D7)` instead of `=SOMME(D5:D7)`). OOXML stores English names, localized Excel displays them in the client's language, and this also avoids the `@`-prefixed legacy-formula handling. To verify what is actually stored in the generated file (independent of any viewer), use `full_context_document`: the `formula` field shows the verbatim stored formula.

### Formulas have NO cached computed value right after generation (normal)

openpyxl **does not evaluate formulas**: a formula cell written by the generator has no cached computed value until the file is opened and recalculated by Excel / LibreOffice. This is expected behavior, not a bug — verify the formula itself via the **`formula`** field of `full_context_document` (the cached `text` value only appears after a real spreadsheet application has saved the file).

### Ragged tables are supported

Rows of unequal lengths are accepted: shorter rows leave trailing cells empty, and empty rows (`[]`) produce empty rows — no error.

---

## 🌟 Why This Tool?

- ✅ **Automated & Reliable** – No manual file handling.
- ✅ **Consistent & Scalable** – Works the same for 1 file or 100.
- ✅ **Visual & Professional** – Outputs polished, presentation-ready files.

---

## 📌 Get Started

Just define your files, choose the right tool, and let the system do the rest.  
Your project, your rules — all in one powerful workflow. 🚀

## Prompt examples here: [Prompt_Examples.md](https://github.com/GlisseManTV/MCPO-File-Generation-Tool/blob/master/Documentation/Prompt_Examples.md)

---

📌 **Made with ❤️ for developers, creators, and teams who want to work smarter — not harder.**