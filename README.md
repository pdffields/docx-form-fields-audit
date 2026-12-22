# docx-form-fields-audit

Zero-dependency Node.js (`>=18`) MIT CLI to audit Microsoft Word (`.docx`) files before converting them into interactive fillable AcroForm PDFs. Safely inflates `word/document.xml` using Node's built-in `zlib` with strict byte caps, counting `<w:sdt>` content controls, legacy `<w:ffData>` fields, underscore blank lines (`____`), Unicode/bracket checkboxes, tables, and embedded VBA macros (`vbaProject.bin`).

Need to convert Word `.docx` files directly into fillable AcroForm PDFs locally in your browser with zero uploads? Use the web companion at **[pdffields.com/word-to-fillable-pdf](https://www.pdffields.com/word-to-fillable-pdf)**.

## Quick Start

```bash
node cli.mjs intake-form.docx
node cli.mjs intake-form.docx --json
```

## Run Tests

```bash
npm test
```

## License

MIT License - Copyright (c) 2026 [PDFFields](https://www.pdffields.com)
