# Word Document (DOCX) Complete Guide

Source: anthropics/skills@docx (90 copies on GitHub, r/codex survey — #2 most copied)

## Quick Reference

| Task | Tool |
|---|---|
| Read/analyze content | `pandoc --track-changes=all doc.docx -o out.md` |
| Create new document | `docx-js` (npm install -g docx) |
| Edit existing document | Unpack → edit XML → repack |
| Convert .doc to .docx | `python scripts/office/soffice.py --headless --convert-to docx document.doc` |

## Creating New Documents (docx-js)

### Basic Setup

```javascript
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun,
        Header, Footer, AlignmentType, PageOrientation, LevelFormat, ExternalHyperlink,
        InternalHyperlink, Bookmark, FootnoteReferenceRun,
        TableOfContents, HeadingLevel, BorderStyle, WidthType, ShadingType,
        PageNumber, PageBreak } = require('docx');
const fs = require('fs');

const doc = new Document({ sections: [{ children: [/* content */] }] });
Packer.toBuffer(doc).then(buffer => fs.writeFileSync("doc.docx", buffer));
```

### CRITICAL: Page Size

```javascript
// docx-js defaults to A4, NOT US Letter
// ALWAYS set explicitly
sections: [{
  properties: {
    page: {
      size: {
        width: 12240,   // 8.5 inches in DXA (1440 DXA = 1 inch)
        height: 15840   // 11 inches in DXA
      },
      margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }  // 1 inch margins
    }
  },
  children: [/* content */]
}]
```

| Paper | Width | Height | Content Width (1" margins) |
|---|---|---|---|
| US Letter | 12,240 | 15,840 | 9,360 |
| A4 (default) | 11,906 | 16,838 | 9,026 |

### Styles (Override Built-in Headings)

```javascript
const doc = new Document({
  styles: {
    default: { document: { run: { font: "Arial", size: 24 } } },  // 12pt default
    paragraphStyles: [
      // Use exact IDs to override built-in styles
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Arial" },
        paragraph: { spacing: { before: 240, after: 240 }, outlineLevel: 0 } },  // outlineLevel for TOC
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial" },
        paragraph: { spacing: { before: 180, after: 180 }, outlineLevel: 1 } },
    ]
  },
  sections: [...]
});
```

### Lists (NEVER use unicode bullets)

```javascript
// WRONG
new Paragraph({ children: [new TextRun("• Item")] })       // BAD
new Paragraph({ children: [new TextRun("\u2022 Item")] })   // BAD

// CORRECT - use numbering config with LevelFormat.BULLET
const doc = new Document({
  numbering: {
    config: [
      { reference: "bullets",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "numbers",
        levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
    ]
  },
  sections: [{
    children: [
      new Paragraph({ numbering: { reference: "bullets", level: 0 },
        children: [new TextRun("Bullet item")] }),
      new Paragraph({ numbering: { reference: "numbers", level: 0 },
        children: [new TextRun("Numbered item")] }),
    ]
  }]
});
```

### Tables (dual widths required)

```javascript
const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };

new Table({
  width: { size: 9360, type: WidthType.DXA },   // Always DXA (never PERCENTAGE - breaks Google Docs)
  columnWidths: [4680, 4680],                    // Must sum to table width
  rows: [
    new TableRow({
      children: [
        new TableCell({
          borders,
          width: { size: 4680, type: WidthType.DXA },     // Also set on each cell
          shading: { fill: "D5E8F0", type: ShadingType.CLEAR },  // CLEAR not SOLID
          margins: { top: 80, bottom: 80, left: 120, right: 120 },
          children: [new Paragraph({ children: [new TextRun("Cell")] })]
        })
      ]
    })
  ]
})
```

**Table width rules:**
- US Letter with 1" margins: `9360 DXA = 12240 - 2*1440`
- `columnWidths` array must sum exactly to table width
- Cell `width` must match corresponding `columnWidth`
- Never use `WidthType.PERCENTAGE` (incompatible with Google Docs)

### Images

```javascript
// CRITICAL: type parameter is REQUIRED
new Paragraph({
  children: [new ImageRun({
    type: "png",           // Required: png, jpg, jpeg, gif, bmp, svg
    data: fs.readFileSync("image.png"),
    transformation: { width: 200, height: 150 },
    altText: { title: "Title", description: "Desc", name: "Name" }  // All three required
  })]
})
```

### Page Breaks

```javascript
// PageBreak MUST be inside a Paragraph (standalone = invalid XML)
new Paragraph({ children: [new PageBreak()] })
// Or
new Paragraph({ pageBreakBefore: true, children: [new TextRun("New page")] })
```

### Table of Contents

```javascript
// Headings must use HeadingLevel ONLY - no custom styles
new TableOfContents("Table of Contents", { hyperlink: true, headingStyleRange: "1-3" })
```

### Headers/Footers

```javascript
sections: [{
  headers: {
    default: new Header({ children: [new Paragraph({ children: [new TextRun("Header")] })] })
  },
  footers: {
    default: new Footer({ children: [new Paragraph({
      children: [new TextRun("Page "), new TextRun({ children: [PageNumber.CURRENT] })]
    })] })
  },
  children: [/* content */]
}]
```

### Hyperlinks

```javascript
// External link
new Paragraph({
  children: [new ExternalHyperlink({
    children: [new TextRun({ text: "Click here", style: "Hyperlink" })],
    link: "https://example.com",
  })]
})

// Internal bookmark link
new Paragraph({ heading: HeadingLevel.HEADING_1, children: [
  new Bookmark({ id: "chapter1", children: [new TextRun("Chapter 1")] }),
]})
new Paragraph({ children: [new InternalHyperlink({
  children: [new TextRun({ text: "See Chapter 1", style: "Hyperlink" })],
  anchor: "chapter1",
})]})
```

## Editing Existing Documents

### Step 1: Unpack

```bash
python scripts/office/unpack.py document.docx unpacked/
```

Extracts XML, pretty-prints, merges adjacent runs, converts smart quotes to XML entities.

### Step 2: Edit XML

Edit files in `unpacked/word/`. Use direct string replacement, NOT Python scripts.

Smart quotes for professional typography:
- `&#x2018;` → ' (left single)
- `&#x2019;` → ' (right single / apostrophe)
- `&#x201C;` → " (left double)
- `&#x201D;` → " (right double)

### Step 3: Pack

```bash
python scripts/office/pack.py unpacked/ output.docx --original document.docx
```

Auto-repairs common issues. Validate with:
```bash
python scripts/office/validate.py doc.docx
```

## Critical Rules Summary

| Rule | Detail |
|---|---|
| Page size | Always set explicitly; use US Letter (12240 × 15840 DXA) |
| Line breaks | Never use `\n`; use separate Paragraph elements |
| Bullets | Never unicode bullets; use `LevelFormat.BULLET` + numbering config |
| PageBreak | Must be inside Paragraph; standalone = invalid XML |
| ImageRun | `type` parameter is REQUIRED |
| Table width | Always `WidthType.DXA`; never PERCENTAGE |
| Table widths | Dual width: `columnWidths` on table AND `width` on each cell |
| Table shading | Use `ShadingType.CLEAR`; never SOLID |
| TOC | Headings must use HeadingLevel only; no custom styles |
| Styles | Override built-in with exact IDs: "Heading1", "Heading2", etc. |
| outlineLevel | Required for TOC (0 for H1, 1 for H2, etc.) |

## Dependencies

```bash
npm install -g docx          # New documents
# System: pandoc (text extraction)
# System: LibreOffice (PDF conversion)
# System: Poppler (pdftoppm for images)
```
