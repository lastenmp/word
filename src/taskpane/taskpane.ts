/* global Word console */

import { lexer } from "marked";
import { GoogleGenAI } from "@google/genai";

const GEMINI_API_KEY = "AIzaSyBxUp13q-__OnG1Ke4GdgQYECy0uNw9V74";
const GEMINI_MODEL = "gemma-4-31b-it";

// ─────────────────────────────────────────────
// Original insertText (unchanged)
// ─────────────────────────────────────────────
export async function insertText(text: string) {
  try {
    await Word.run(async (context) => {
      let body = context.document.body;
      body.insertParagraph(text, Word.InsertLocation.end);
      await context.sync();
    });
  } catch (error) {
    console.log("Error: " + error);
  }
}

// ─────────────────────────────────────────────
// Markdown → Word (Office 2021 compatible)
// ─────────────────────────────────────────────
export async function insertMarkdownToDoc(markdownText: string, insertAtCursor = false) {
  if (!markdownText) return;
  try {
    await Word.run(async (context) => {
      // First, normalize the markdown: replace any \r\n with \n
      let normalizedText = markdownText.replace(/\r\n/g, "\n").trim();
      
      // Process markdown and insert content
      const tokens = lexer(normalizedText) as any[];
      
      // Find the insertion point
      let insertionTarget: any;
      if (insertAtCursor) {
        // Use selection to insert after cursor
        insertionTarget = context.document.getSelection();
      } else {
        // Insert at end of body
        insertionTarget = context.document.body;
      }
      
      let lastPara: any;
      
      for (const token of tokens) {
        if (token.type === "space") continue;
        
        switch (token.type) {
          case "heading": {
            const para = insertionTarget.insertParagraph(stripInlineMarkdown(token.text), Word.InsertLocation.after);
            para.style = token.depth === 1 ? "Heading 1" : 
                         token.depth === 2 ? "Heading 2" : 
                         token.depth === 3 ? "Heading 3" : "Heading 4";
            lastPara = para;
            insertionTarget = para;
            break;
          }
          case "paragraph": {
            const para = insertionTarget.insertParagraph(stripInlineMarkdown(token.text), Word.InsertLocation.after);
            lastPara = para;
            insertionTarget = para;
            break;
          }
          case "list": {
            for (const item of token.items) {
              const itemText = stripInlineMarkdown(item.text || (item.tokens ? item.tokens.map((t: any) => t.text).join("") : ""));
              const para = insertionTarget.insertParagraph(itemText, Word.InsertLocation.after);
              para.style = token.ordered ? "List Number" : "List Bullet";
              lastPara = para;
              insertionTarget = para;
            }
            break;
          }
          case "code": {
            const lines = token.text.split("\n");
            for (const line of lines) {
              const para = insertionTarget.insertParagraph(line || " ", Word.InsertLocation.after);
              para.font.name = "Courier New";
              para.font.size = 10;
              lastPara = para;
              insertionTarget = para;
            }
            break;
          }
          case "blockquote": {
            const para = insertionTarget.insertParagraph(stripInlineMarkdown(token.text), Word.InsertLocation.after);
            para.font.italic = true;
            para.leftIndent = 30;
            lastPara = para;
            insertionTarget = para;
            break;
          }
          default: {
            if (token.text) {
              const para = insertionTarget.insertParagraph(stripInlineMarkdown(token.text), Word.InsertLocation.after);
              lastPara = para;
              insertionTarget = para;
            }
            break;
          }
        }
      }
      
      await context.sync();
    });
  } catch (error) {
    console.log("Error inserting markdown: " + error);
    // If error, just insert plain text without markdown syntax properly split into lines
    await Word.run(async (context) => {
      // Find the insertion point
      let insertionTarget: any;
      if (insertAtCursor) {
        insertionTarget = context.document.getSelection();
      } else {
        insertionTarget = context.document.body;
      }
      
      // Split into lines and insert each as paragraph
      const lines = markdownText.replace(/\r\n/g, "\n").split("\n");
      for (const line of lines) {
        if (line.trim()) {
          insertionTarget.insertParagraph(stripInlineMarkdown(line), Word.InsertLocation.after);
        }
      }
      
      await context.sync();
    });
  }
}

// Helper function to insert a paragraph after a target (works for both Body and Paragraph)
function insertParagraphAfterTarget(text: string, target: any) {
  if (target.insertParagraphAfter) {
    return target.insertParagraphAfter(text);
  } else {
    return target.insertParagraph(text, Word.InsertLocation.end);
  }
}

// Helper function to insert OOXML after a target
function insertOoxmlAfterTarget(ooxml: string, target: any) {
  if (target.insertOoxml) {
    target.insertOoxml(ooxml, Word.InsertLocation.after);
  } else {
    target.insertOoxml(ooxml, Word.InsertLocation.end);
  }
}

function processTokens(tokens: any[], target: any) {
  let currentTarget = target;
  for (const token of tokens) {
    switch (token.type) {
      case "heading":      currentTarget = handleHeading(token, currentTarget);     break;
      case "paragraph":    currentTarget = handleParagraph(token, currentTarget);   break;
      case "list":         currentTarget = handleList(token, currentTarget);        break;
      case "code":         currentTarget = handleCodeBlock(token, currentTarget);   break;
      case "blockquote":   currentTarget = handleBlockquote(token, currentTarget);  break;
      case "table":        currentTarget = handleTable(token, currentTarget);       break;
      case "hr":           currentTarget = handleHorizontalRule(currentTarget);     break;
      case "space":        break;
      default:
        if (token.text) {
          currentTarget = insertParagraphAfterTarget(stripInlineMarkdown(token.text), currentTarget);
        }
    }
  }
}

// ─────────────────────────────────────────────
// Block handlers
// ─────────────────────────────────────────────
function handleHeading(token: any, target: any) {
  const styleMap: Record<number, string> = {
    1: "Heading 1",
    2: "Heading 2",
    3: "Heading 3",
    4: "Heading 4",
    5: "Heading 5",
    6: "Heading 6",
  };
  const paragraph = insertParagraphAfterTarget(stripInlineMarkdown(token.text), target);
  paragraph.style = styleMap[token.depth] || "Heading 3";
  return paragraph; // Update target for next insertion
}

function handleParagraph(token: any, target: any) {
  const ooxml = buildParagraphOoxml(token.tokens || [{ type: "text", text: token.text }]);
  insertOoxmlAfterTarget(ooxml, target);
  // Since we can't easily get the new paragraph from OOXML insertion,
  // let's just use target as is, or if we need to track, maybe use body
  return target;
}

function handleList(token: any, target: any) {
  let lastPara = target;
  for (const item of token.items) {
    const text = stripInlineMarkdown(
      item.tokens ? item.tokens.map((t: any) => t.text || "").join("") : item.text
    );
    const paragraph = insertParagraphAfterTarget(text, lastPara);
    paragraph.style = token.ordered ? "List Number" : "List Bullet";
    lastPara = paragraph;

    if (item.tokens) {
      const nestedLists = item.tokens.filter((t: any) => t.type === "list");
      for (const nested of nestedLists) {
        lastPara = handleList(nested, lastPara);
      }
    }
  }
  return lastPara;
}

function handleCodeBlock(token: any, target: any) {
  let lastPara = target;
  const lines = token.text.split("\n");
  for (const line of lines) {
    const p = insertParagraphAfterTarget(line || " ", lastPara);
    p.font.name = "Courier New";
    p.font.size = 10;
    p.font.color = "#1F2937";
    p.leftIndent = 20;
    lastPara = p;
  }
  return lastPara;
}

function handleBlockquote(token: any, target: any) {
  const text = token.tokens
    ? token.tokens.map((t: any) => t.text || "").join(" ")
    : token.raw;
  const p = insertParagraphAfterTarget(stripInlineMarkdown(text), target);
  p.font.italic = true;
  p.font.color = "#6B7280";
  p.leftIndent = 30;
  return p;
}

function handleTable(token: any, target: any) {
  const rowCount = token.rows.length + 1;
  const colCount = token.header.length;
  // If target is a paragraph, we need to use its parent body
  let tableTarget = target;
  if (target.parentBody) {
    tableTarget = target.parentBody;
  }
  const table = tableTarget.insertTable(rowCount, colCount, Word.InsertLocation.end, []);
  for (let col = 0; col < token.header.length; col++) {
    const cell = table.getCell(0, col);
    cell.value = stripInlineMarkdown(token.header[col].text ?? token.header[col]);
    cell.body.paragraphs.getFirst().font.bold = true;
  }
  for (let row = 0; row < token.rows.length; row++) {
    for (let col = 0; col < token.rows[row].length; col++) {
      const cell = table.getCell(row + 1, col);
      const cellData = token.rows[row][col];
      cell.value = stripInlineMarkdown(
        typeof cellData === "string" ? cellData : cellData.text || ""
      );
    }
  }
  return target; // Keep target same
}

function handleHorizontalRule(target: any) {
  const p = insertParagraphAfterTarget("", target);
  p.font.underline = Word.UnderlineType.single;
  return p;
}

// ─────────────────────────────────────────────
// OOXML builder for inline formatting
// ─────────────────────────────────────────────
function buildParagraphOoxml(tokens: any[]): string {
  const runs = tokens.map(buildRunOoxml).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body><w:p>${runs}</w:p></w:body>
</w:document>`;
}

function buildRunOoxml(token: any): string {
  switch (token.type) {
    case "strong":   return makeRun(token.text, { bold: true });
    case "em":       return makeRun(token.text, { italic: true });
    case "codespan": return makeRun(token.text, { font: "Courier New", size: 20, color: "DC2626" });
    case "link":     return makeRun(token.text || token.href, { color: "2563EB", underline: true });
    case "br":       return `<w:r><w:br/></w:r>`;
    case "text":
    default:
      if (token.tokens?.length) return token.tokens.map(buildRunOoxml).join("");
      return makeRun(token.text || "");
  }
}

interface RunOpts {
  bold?: boolean;
  italic?: boolean;
  font?: string;
  size?: number;
  color?: string;
  underline?: boolean;
}

function makeRun(text: string, opts: RunOpts = {}): string {
  if (!text) return "";
  const escaped = escapeXml(text);
  const preserve = text.startsWith(" ") || text.endsWith(" ") ? ` xml:space="preserve"` : "";
  let rPr = "";
  if (opts.bold)     rPr += "<w:b/><w:bCs/>";
  if (opts.italic)   rPr += "<w:i/><w:iCs/>";
  if (opts.underline) rPr += `<w:u w:val="single"/>`;
  if (opts.font)     rPr += `<w:rFonts w:ascii="${opts.font}" w:hAnsi="${opts.font}"/>`;
  if (opts.size)     rPr += `<w:sz w:val="${opts.size}"/><w:szCs w:val="${opts.size}"/>`;
  if (opts.color)    rPr += `<w:color w:val="${opts.color}"/>`;
  return `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}<w:t${preserve}>${escaped}</w:t></w:r>`;
}

// ─────────────────────────────────────────────
// Utilities
// ─────────────────────────────────────────────
function stripInlineMarkdown(text: string): string {
  if (!text) return "";
  return text
    .replace(/\*\*(.+?)\*\*/g, "$1").replace(/\*(.+?)\*/g, "$1")
    .replace(/__(.+?)__/g, "$1").replace(/_(.+?)_/g, "$1")
    .replace(/`(.+?)`/g, "$1").replace(/\[(.+?)\]\(.+?\)/g, "$1");
  // Don't trim() here to preserve leading/trailing spaces/newlines
}

function escapeXml(text: string): string {
  return text
    .replace(/&/g, "&amp;").replace(/</g, "&lt;")
    .replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&apos;");
}

// ─────────────────────────────────────────────
// Gemini image analysis pipeline
// ─────────────────────────────────────────────
export async function analyzeAndInsertImage(
  file: File,
  onStatus: (msg: string) => void = () => {}
): Promise<void> {
  if (!file || !file.type.startsWith("image/")) {
    throw new Error("Please select a valid image file.");
  }
  onStatus("Reading image…");
  const { base64Data, mimeType } = await readFileAsBase64(file);

  onStatus("Analyzing image with Gemini…");
  const markdown = await describeImageWithGemini(base64Data, mimeType);

  onStatus("Inserting into document…");
  await insertMarkdownToDoc(markdown, true);

  onStatus("Done!");
}

async function describeImageWithGemini(base64Data: string, mimeType: string): Promise<string> {
  const ai = new GoogleGenAI({ apiKey: GEMINI_API_KEY });
  const response = await ai.models.generateContent({
    model: GEMINI_MODEL,
    contents: [
      { inlineData: { mimeType, data: base64Data } },
      {
        text: `Please perform a thorough and systematic extraction of all textual content visible in this image. Follow these detailed guidelines:

## Text Content Requirements

**Extract ALL visible text including:**
- Main body text and paragraphs
- Headlines, titles, and subtitles
- Captions, footnotes, and annotations
- Labels, tags, and identifiers
- Numbers, dates, times, and measurements
- Mathematical expressions, formulas, and equations
- URLs, email addresses, and contact information
- Watermarks, logos, and brand names (if readable)
- Code snippets, file names, and technical references
- Menu items, button text, and interface elements
- Handwritten text (if legible)
- Text in foreign languages or special characters

## Structural Preservation

**Maintain original formatting:**
- Preserve paragraph breaks and line spacing
- Maintain bullet points, numbered lists, and indentations
- Keep table structures with proper row and column alignment
- Preserve text hierarchy (headers, subheaders, body text)
- Maintain original capitalization and punctuation
- Respect text alignment (left, center, right, justified)

## Organization and Layout

**Structure your output as follows:**

### 1. Main Content
- Present the primary text content in reading order
- Maintain logical flow from top to bottom, left to right
- Preserve paragraph structure and spacing, dont jump to anytherline
- Paragraph must be the same as original dont add necessary spaces or jump to ather lines  
- Jump two lines after paragraph and start new

### 2. Tables and Structured Data
- Format tables with clear column headers
- Use proper spacing and alignment
- Indicate merged cells or complex table structures
- Preserve numerical data and calculations

### 3. Secondary Elements
- List captions, footnotes, and annotations separately
- Include sidebar content and text boxes
- Note any overlapping or layered text elements

### 4. Technical and Numerical Data
- Preserve exact numerical values and units
- Maintain mathematical notation and formulas
- Include technical specifications and measurements
- Note any charts, graphs, or diagram labels

## Quality Standards

**Accuracy Requirements:**
- Double-check all numbers and specific details
- Maintain exact spelling of proper nouns and technical terms
- Preserve special characters and symbols
- Note any text that is partially obscured or unclear
- Indicate uncertainty with [unclear] or [partially visible] tags

**Formatting Guidelines:**
- Use markdown formatting to preserve structure
- Maintain consistent spacing and indentation
- Separate different sections or columns clearly
- Use appropriate headers and subheaders
- Preserve emphasis (bold, italic) where visible

## Special Considerations

**Handle challenging elements:**
- For rotated or angled text, indicate orientation
- For overlapping text, separate layers clearly
- For multi-column layouts, process column by column
- For mixed languages, maintain original scripts
- For damaged or low-quality text, note legibility issues

**Context and Metadata:**
- Indicate document type if identifiable (invoice, form, article, etc.)
- Note any relevant visual context that affects text meaning
- Mention color-coded text or highlighting if significant
- Include page numbers or document identifiers if present

## Output Format

Present the extracted text in a clean, readable format that:
- Flows naturally while preserving original structure
- Uses clear section breaks and headers
- Maintains professional formatting standards
- Allows for easy copying and reference
- Preserves the document's informational hierarchy

**Final Verification:**
Before submitting, review the extraction to ensure:
- No visible text has been omitted
- Original formatting is accurately preserved
- Numerical data and technical terms are correct
- The output maintains the document's intended structure and readability
- Dont include 'Here is the text extracted from the image' just start with text from it
- Dont

For paragraphs:
Combine all text that belongs to the same paragraph into continuous flowing text,
removing artificial line breaks that occur due to word wrapping or column width limitations in the original image.`,
      },
    ],
  });
  return response.text;
}

function readFileAsBase64(file: File): Promise<{ base64Data: string; mimeType: string }> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const dataUrl = reader.result as string;
      const [header, base64Data] = dataUrl.split(",");
      const mimeType = header.match(/:(.*?);/)![1];
      resolve({ base64Data, mimeType });
    };
    reader.onerror = () => reject(new Error("Failed to read image file."));
    reader.readAsDataURL(file);
  });
}
