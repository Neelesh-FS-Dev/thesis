# Thesis Generator

A Node.js script that builds a formatted Word document (`.docx`) for an academic thesis from structured content.

## What it does

- `thesis_content.json` holds the title, chapters and sections.
- `generate_docx.js` turns that content into a `.docx` with the `docx` library.
- Formatting follows the academic style in the script: Times New Roman 12pt, double spacing, custom margins, page numbers, page breaks before each chapter, and formatted results tables.

## Run

```bash
npm install
node generate_docx.js
```

The output file is written to the project folder.

## Files

| File | Purpose |
| :-- | :-- |
| `generate_docx.js` | Document builder |
| `thesis_content.json` | Thesis text and structure |
| `package.json` | Dependencies (`docx`) |
