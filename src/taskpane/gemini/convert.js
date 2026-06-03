/**
 * markdownToWord.js
 * Converts Markdown text into properly formatted Word content
 * Compatible with Office 2021+ (Office JS API 1.3/1.4)
 *
 * Usage:
 *   import { insertMarkdownToDoc } from './markdownToWord';
 *   await insertMarkdownToDoc(markdownString);
 *
 * Dependencies:
 *   marked — install via: npm install marked
 */

import { marked } from "marked";

// ─────────────────────────────────────────────
// PUBLIC API
// ─────────────────────────────────────────────

/**
 * Main entry point.
 * Parses `markdownText` and inserts it into the active Word document.
 *
 * @param {string} markdownText       - Raw Markdown string from the chatbot
 * @param {boolean} insertAtCursor    - If true, inserts at cursor; otherwise appends to end
 */
export async function insertMarkdownToDoc(markdownText, insertAtCursor = false) {
  if (!markdownText) return;

  await Word.run(async (context) => {
    const body = context.document.body;
    let insertionTarget = body;

    if (insertAtCursor) {
      const selection = context.document.getSelection();
      await context.sync();
      insertionTarget = selection;
    }

    const tokens = marked.lexer(markdownText);
    await processTokens(tokens, insertionTarget, context);

    await context.sync();
  });
}

// ─────────────────────────────────────────────
// BLOCK-LEVEL TOKEN PROCESSING
// ─────────────────────────────────────────────

async function processTokens(tokens, target, context) {
  for (const token of tokens) {
    switch (token.type) {
      case "heading":
        handleHeading(token, target);
        break;

      case "paragraph":
        handleParagraph(token, target);
        break;

      case "list":
        handleList(token, target);
        break;

      case "code":
        handleCodeBlock(token, target);
        break;

      case "blockquote":
        handleBlockquote(token, target);
        break;

      case "table":
        handleTable(token, target);
        break;

      case "hr":
        handleHorizontalRule(target);
        break;

      case "space":
        break;

      default:
        if (token.text) {
          target.insertParagraph(stripInlineMarkdown(token.text), Word.InsertLocation.end);
        }
        break;
    }
  }
}

// ─────────────────────────────────────────────
// BLOCK HANDLERS
// ─────────────────────────────────────────────

function handleHeading(token, target) {
  const styleMap = {
    1: Word.BuiltInStyleName.heading1,
    2: Word.BuiltInStyleName.heading2,
    3: Word.BuiltInStyleName.heading3,
    4: Word.BuiltInStyleName.heading4,
    5: Word.BuiltInStyleName.heading5,
    6: Word.BuiltInStyleName.heading6,
  };
  const paragraph = target.insertParagraph(
    stripInlineMarkdown(token.text),
    Word.InsertLocation.end
  );
  paragraph.styleBuiltIn = styleMap[token.depth] || Word.BuiltInStyleName.heading3;
}

function handleParagraph(token, target) {
  // Build OOXML for inline formatting — compatible with Office 2021
  const ooxml = buildParagraphOoxml(token.tokens || [{ type: "text", text: token.text }]);
  target.insertOoxml(ooxml, Word.InsertLocation.end);
}

function handleList(token, target) {
  const isOrdered = token.ordered;
  for (const item of token.items) {
    const text = stripInlineMarkdown(
      item.tokens ? item.tokens.map((t) => t.text || "").join("") : item.text
    );
    const paragraph = target.insertParagraph(text, Word.InsertLocation.end);
    paragraph.styleBuiltIn = isOrdered
      ? Word.BuiltInStyleName.listNumber
      : Word.BuiltInStyleName.listBullet;

    // Nested lists
    if (item.tokens) {
      const nestedLists = item.tokens.filter((t) => t.type === "list");
      for (const nested of nestedLists) {
        handleList(nested, target);
      }
    }
  }
}

function handleCodeBlock(token, target) {
  // Split code into lines, each as its own paragraph for clean formatting
  const lines = token.text.split("\n");
  for (const line of lines) {
    const paragraph = target.insertParagraph(line || " ", Word.InsertLocation.end);
    paragraph.font.name = "Courier New";
    paragraph.font.size = 10;
    paragraph.font.color = "#1F2937";
    paragraph.leftIndent = 20;
  }
}

function handleBlockquote(token, target) {
  const text = token.tokens
    ? token.tokens.map((t) => t.text || "").join(" ")
    : token.text;
  const paragraph = target.insertParagraph(
    stripInlineMarkdown(text),
    Word.InsertLocation.end
  );
  paragraph.font.italic = true;
  paragraph.font.color = "#6B7280";
  paragraph.leftIndent = 30;
}

function handleTable(token, target) {
  const rowCount = token.rows.length + 1; // +1 for header
  const colCount = token.header.length;

  const table = target.insertTable(
    rowCount,
    colCount,
    Word.InsertLocation.end,
    []
  );

  // Header row
  for (let col = 0; col < token.header.length; col++) {
    const cell = table.getCell(0, col);
    cell.value = stripInlineMarkdown(token.header[col].text || token.header[col]);
    cell.body.paragraphs.getFirst().font.bold = true;
  }

  // Body rows
  for (let row = 0; row < token.rows.length; row++) {
    for (let col = 0; col < token.rows[row].length; col++) {
      const cell = table.getCell(row + 1, col);
      const cellData = token.rows[row][col];
      cell.value = stripInlineMarkdown(
        typeof cellData === "string" ? cellData : cellData.text || ""
      );
    }
  }
}

function handleHorizontalRule(target) {
  const paragraph = target.insertParagraph("", Word.InsertLocation.end);
  paragraph.font.underline = Word.UnderlineType.single;
}

// ─────────────────────────────────────────────
// OOXML BUILDER FOR INLINE FORMATTING
// Office 2021 compatible — bold, italic, code, links
// ─────────────────────────────────────────────

/**
 * Builds a complete OOXML <w:p> paragraph from an array of inline tokens.
 * This is the Office 2021-safe way to mix bold/italic/code in one paragraph.
 */
function buildParagraphOoxml(tokens) {
  const runs = tokens.map(buildRunOoxml).join("");

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      ${runs}
    </w:p>
  </w:body>
</w:document>`;
}

/**
 * Converts a single inline token to an OOXML <w:r> run.
 */
function buildRunOoxml(token) {
  switch (token.type) {
    case "strong":
      return makeRun(token.text, { bold: true });

    case "em":
      return makeRun(token.text, { italic: true });

    case "codespan":
      return makeRun(token.text, {
        font: "Courier New",
        size: 20, // half-points: 20 = 10pt
        color: "DC2626",
      });

    case "link":
      return makeRun(token.text || token.href, {
        color: "2563EB",
        underline: true,
      });

    case "br":
      return `<w:r><w:br/></w:r>`;

    case "text":
    default:
      // Recurse if nested tokens exist (e.g. bold inside a text token)
      if (token.tokens && token.tokens.length > 0) {
        return token.tokens.map(buildRunOoxml).join("");
      }
      return makeRun(token.text || "");
  }
}

/**
 * Builds a single <w:r> run with optional formatting properties.
 *
 * @param {string} text
 * @param {object} opts - { bold, italic, font, size, color, underline }
 */
function makeRun(text, opts = {}) {
  if (!text) return "";

  const escapedText = escapeXml(text);
  const preserveSpace = text.startsWith(" ") || text.endsWith(" ")
    ? ` xml:space="preserve"`
    : "";

  let rPr = "";
  if (opts.bold)      rPr += "<w:b/><w:bCs/>";
  if (opts.italic)    rPr += "<w:i/><w:iCs/>";
  if (opts.underline) rPr += `<w:u w:val="single"/>`;
  if (opts.font)      rPr += `<w:rFonts w:ascii="${opts.font}" w:hAnsi="${opts.font}"/>`;
  if (opts.size)      rPr += `<w:sz w:val="${opts.size}"/><w:szCs w:val="${opts.size}"/>`;
  if (opts.color)     rPr += `<w:color w:val="${opts.color}"/>`;

  const rPrBlock = rPr ? `<w:rPr>${rPr}</w:rPr>` : "";

  return `<w:r>${rPrBlock}<w:t${preserveSpace}>${escapedText}</w:t></w:r>`;
}

// ─────────────────────────────────────────────
// UTILITIES
// ─────────────────────────────────────────────

/** Strips inline MD syntax — used where OOXML isn't needed (headings, lists, table cells) */
function stripInlineMarkdown(text) {
  if (!text) return "";
  return text
    .replace(/\*\*(.+?)\*\*/g, "$1")
    .replace(/\*(.+?)\*/g, "$1")
    .replace(/__(.+?)__/g, "$1")
    .replace(/_(.+?)_/g, "$1")
    .replace(/`(.+?)`/g, "$1")
    .replace(/\[(.+?)\]\(.+?\)/g, "$1")
    .trim();
}

/** Escapes XML special characters for OOXML text nodes */
function escapeXml(text) {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}