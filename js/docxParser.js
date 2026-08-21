// Converts a .docx file into clean semantic HTML following the notice
// conversion rules (see README.md), split into one HTML string per public
// notice section plus the full combined document. No mammoth.js: the source
// documents don't use real Word list numbering, and mammoth's style-map DSL
// has no way to key off font color for the section-boundary signal used
// below, so the OOXML is walked by hand instead.

import JSZip from "https://cdn.jsdelivr.net/npm/jszip@3.10.1/+esm";

const WORDML_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NUMBER_MARKER = /^\d+[.)]$/;
const BULLET_CHARS = new Set(["•", "●", "○", "‣", "-", "*"]);

// The blue used for section-header text in these documents (confirmed
// against a real sample), used only to decide where one notice
// section ends and the next begins - not for any styling decision, since
// bold is preserved as <strong> regardless of color everywhere else.
const HEADER_COLOR_RGB = { r: 0x12, g: 0x32, b: 0x74 };
const HEADER_COLOR_TOLERANCE = 40;

export class DocxConversionError extends Error {}

export async function convertDocxToHtml(file) {
  validateFile(file);

  let buffer;
  try {
    buffer = await file.arrayBuffer();
  } catch {
    throw new DocxConversionError("This file could not be read from disk.");
  }

  let zip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch {
    throw new DocxConversionError(
      "This file could not be opened as a .docx document. It may be corrupted or not a real Word file."
    );
  }

  const documentEntry = zip.file("word/document.xml");
  if (!documentEntry) {
    throw new DocxConversionError(
      "This .docx file doesn't contain a word/document.xml part, so it can't be converted."
    );
  }

  const xmlText = await documentEntry.async("string");
  const xmlDoc = new DOMParser().parseFromString(xmlText, "application/xml");
  if (xmlDoc.querySelector("parsererror")) {
    throw new DocxConversionError("The document's internal XML could not be parsed.");
  }

  const body = xmlDoc.getElementsByTagNameNS(WORDML_NS, "body")[0];
  if (!body) {
    throw new DocxConversionError("This document doesn't have a readable body to convert.");
  }

  return renderBody(body);
}

function validateFile(file) {
  const nameOk = /\.docx$/i.test(file.name || "");
  const typeOk =
    !file.type ||
    file.type === "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
  if (!nameOk || !typeOk) {
    throw new DocxConversionError("Please choose a .docx Word document.");
  }
}

// ---- XML helpers ------------------------------------------------------

function childrenNS(el) {
  return Array.from(el.childNodes).filter((n) => n.nodeType === 1);
}

function getChild(el, localName) {
  if (!el) return null;
  return childrenNS(el).find((n) => n.localName === localName) || null;
}

function getFlagAttrValue(el) {
  if (!el) return null;
  return el.getAttributeNS(WORDML_NS, "val") ?? el.getAttribute("w:val");
}

function hasBooleanFlag(rPr, localName) {
  const el = getChild(rPr, localName);
  if (!el) return false;
  const val = getFlagAttrValue(el);
  if (val === null || val === undefined) return true;
  return !["0", "false", "none"].includes(val.toLowerCase());
}

function hasUnderline(rPr) {
  const el = getChild(rPr, "u");
  if (!el) return false;
  const val = getFlagAttrValue(el);
  if (!val) return false;
  return val.toLowerCase() !== "none";
}

function getColor(rPr) {
  const el = getChild(rPr, "color");
  if (!el) return null;
  const val = getFlagAttrValue(el);
  return val ? val.toUpperCase() : null;
}

function isHeaderColor(hex) {
  if (!hex || hex.length !== 6) return false;
  const r = parseInt(hex.slice(0, 2), 16);
  const g = parseInt(hex.slice(2, 4), 16);
  const b = parseInt(hex.slice(4, 6), 16);
  if ([r, g, b].some(Number.isNaN)) return false;
  const distance = Math.sqrt(
    (r - HEADER_COLOR_RGB.r) ** 2 + (g - HEADER_COLOR_RGB.g) ** 2 + (b - HEADER_COLOR_RGB.b) ** 2
  );
  return distance <= HEADER_COLOR_TOLERANCE;
}

// Runs can be wrapped in <w:hyperlink>, <w:ins> (tracked insertion) or
// <w:smartTag>; flatten those through. <w:del> (tracked deletion) is
// skipped so removed-by-revision text doesn't reappear.
function collectRunsInOrder(node) {
  const runs = [];
  for (const child of childrenNS(node)) {
    const ln = child.localName;
    if (ln === "r") {
      runs.push(child);
    } else if (ln === "hyperlink" || ln === "smartTag" || ln === "ins") {
      runs.push(...collectRunsInOrder(child));
    }
  }
  return runs;
}

// ---- Paragraph -> token stream -----------------------------------------

function extractTokens(p) {
  const tokens = [];
  for (const r of collectRunsInOrder(p)) {
    const rPr = getChild(r, "rPr");
    const bold = hasBooleanFlag(rPr, "b");
    const italic = hasBooleanFlag(rPr, "i");
    const underline = hasUnderline(rPr);
    const color = getColor(rPr);
    const fmt = { bold, italic, underline, color };

    for (const child of childrenNS(r)) {
      const ln = child.localName;
      if (ln === "t") {
        if (child.textContent) tokens.push({ type: "text", text: child.textContent, ...fmt });
      } else if (ln === "tab") {
        tokens.push({ type: "tab", ...fmt });
      } else if (ln === "br" || ln === "cr") {
        tokens.push({ type: "break", ...fmt });
      } else if (ln === "noBreakHyphen") {
        tokens.push({ type: "text", text: "-", ...fmt });
      }
      // other run children (drawing, sym, etc.) carry no convertible text
    }
  }
  return tokens;
}

function detectListMarker(tokens) {
  const first = tokens[0];
  if (!first || first.type !== "text") return null;

  const trimmed = first.text.trim();
  if (!trimmed) return null;

  let type = null;
  if (NUMBER_MARKER.test(trimmed)) type = "ol";
  else if (trimmed.length === 1 && BULLET_CHARS.has(trimmed)) type = "ul";
  if (!type) return null;

  // The marker must be followed by a tab before any other real content -
  // that's the actual pattern these documents use ("1." + tab + text).
  let tabIndex = -1;
  for (let i = 1; i < tokens.length; i++) {
    const t = tokens[i];
    if (t.type === "tab") {
      tabIndex = i;
      break;
    }
    if (t.type === "text" && t.text.trim() !== "") break;
  }
  if (tabIndex === -1) return null;

  return { type, remainingTokens: tokens.slice(tabIndex + 1) };
}

// A paragraph marks the start of a new notice section when every
// run of visible text in it is bold and colored with the header blue.
// Checking the whole paragraph (not just "is anything bold and blue")
// is what keeps a bold, differently-blue hyperlink inside an ordinary
// paragraph from being mistaken for a section break.
function isSectionStart(tokens) {
  const textTokens = tokens.filter((t) => t.type === "text" && t.text.trim() !== "");
  if (!textTokens.length) return false;
  return textTokens.every((t) => t.bold && isHeaderColor(t.color));
}

// ---- Sentence case ------------------------------------------------------

function applySentenceCase(text, state) {
  return text.replace(/[A-Za-z]+|[.!?]/g, (match, offset, full) => {
    if (match.length === 1 && /[.!?]/.test(match)) {
      state.atSentenceStart = true;
      return match;
    }
    const isAllCaps = match.length >= 2 && match === match.toUpperCase();
    // A caps fragment glued to a "/" (e.g. the "FUL" in "26/01485/FUL") is
    // part of a quoting reference, not a shouted word - leave it alone.
    const isReferenceCode = full[offset - 1] === "/" || full[offset + match.length] === "/";
    const out =
      !isAllCaps || isReferenceCode
        ? match
        : state.atSentenceStart
        ? match[0] + match.slice(1).toLowerCase()
        : match.toLowerCase();
    state.atSentenceStart = false;
    return out;
  });
}

function escapeHtml(str) {
  return str.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

// ---- Token stream -> inline HTML ----------------------------------------

function formatKey(tok) {
  return `${tok.bold ? 1 : 0}${tok.italic ? 1 : 0}${tok.underline ? 1 : 0}`;
}

function wrapSpan(span) {
  let html = span.html;
  if (span.underline) html = `<u>${html}</u>`;
  if (span.italic) html = `<em>${html}</em>`;
  if (span.bold) html = `<strong>${html}</strong>`;
  return html;
}

function renderTokensToHtml(tokens) {
  const spans = [];
  let current = null;
  const caseState = { atSentenceStart: true };

  const append = (fmt, html) => {
    const key = formatKey(fmt);
    if (current && current.key === key) {
      current.html += html;
    } else {
      if (current) spans.push(current);
      current = { key, bold: fmt.bold, italic: fmt.italic, underline: fmt.underline, html };
    }
  };

  for (const tok of tokens) {
    if (tok.type === "text") {
      const cased = applySentenceCase(tok.text, caseState);
      append(tok, escapeHtml(cased));
    } else if (tok.type === "tab") {
      append(tok, " ");
    } else if (tok.type === "break") {
      append(tok, "<br>");
    }
  }
  if (current) spans.push(current);

  return spans.map(wrapSpan).join("");
}

// ---- List nesting state machine -----------------------------------------

function closeTop(stack, out) {
  const top = stack.pop();
  if (top.liOpen) out.push("</li>");
  out.push(`</${top.type}>`);
}

function closeAllLists(stack, out) {
  while (stack.length) closeTop(stack, out);
}

function renderListItem(stack, type, level, innerHtml, out) {
  while (stack.length && stack[stack.length - 1].level > level) {
    closeTop(stack, out);
  }
  if (stack.length && stack[stack.length - 1].level === level) {
    const top = stack[stack.length - 1];
    if (top.type !== type) {
      closeTop(stack, out);
    } else if (top.liOpen) {
      out.push("</li>");
      top.liOpen = false;
    }
  }
  if (!stack.length || stack[stack.length - 1].level !== level) {
    stack.push({ type, level, liOpen: false });
    out.push(`<${type}>`);
  }
  const top = stack[stack.length - 1];
  out.push(`<li>${innerHtml}`);
  top.liOpen = true;
}

// ---- Body -> sections -------------------------------------------------

function renderParagraphGroup(group, levelOf) {
  const out = [];
  const stack = [];

  for (const pp of group) {
    if (pp.listInfo) {
      const level = levelOf(pp.leftVal);
      const inner = renderTokensToHtml(pp.listInfo.remainingTokens);
      renderListItem(stack, pp.listInfo.type, level, inner, out);
    } else {
      closeAllLists(stack, out);
      const inner = renderTokensToHtml(pp.tokens);
      if (inner.trim() !== "") out.push(`<p>${inner}</p>`);
    }
  }
  closeAllLists(stack, out);

  return out.join("");
}

// Label a section from its own leading header paragraph(s) (there are
// usually one to three, e.g. an act citation followed by the notice
// title) rather than any transformed output text, so it reads the same
// as the original document.
function sectionLabel(group, index) {
  const headerLines = [];
  for (const pp of group) {
    if (!pp.isSectionStart) break;
    const text = pp.tokens
      .filter((t) => t.type === "text")
      .map((t) => t.text)
      .join("")
      .replace(/\s+/g, " ")
      .trim();
    if (text) headerLines.push(text);
  }
  return headerLines.length ? headerLines.join(" — ") : `Section ${index + 1}`;
}

function renderBody(body) {
  const paragraphs = childrenNS(body).filter((n) => n.localName === "p");

  const parsed = paragraphs.map((p) => {
    const pPr = getChild(p, "pPr");
    const indEl = getChild(pPr, "ind");
    const leftValRaw = indEl
      ? indEl.getAttributeNS(WORDML_NS, "left") ?? indEl.getAttribute("w:left")
      : null;
    const leftVal = leftValRaw !== null ? Number(leftValRaw) : null;

    const tokens = extractTokens(p);
    const listInfo = detectListMarker(tokens);
    return { leftVal, listInfo, tokens, isSectionStart: !listInfo && isSectionStart(tokens) };
  });

  const distinctLefts = Array.from(
    new Set(parsed.filter((pp) => pp.listInfo && pp.leftVal !== null).map((pp) => pp.leftVal))
  ).sort((a, b) => a - b);

  const levelOf = (leftVal) => {
    if (leftVal === null) return 0;
    const idx = distinctLefts.indexOf(leftVal);
    return idx === -1 ? 0 : idx;
  };

  // A new group starts where a run of one or more header paragraphs begins
  // (a header is often two or three consecutive paragraphs - an act
  // citation, then the notice title - and those belong together as one
  // section, not one section each). Any content before the first header
  // (not expected in practice, but never dropped) becomes a leading group
  // of its own.
  const groups = [];
  let prevWasSectionStart = false;
  for (const pp of parsed) {
    if (groups.length === 0 || (pp.isSectionStart && !prevWasSectionStart)) groups.push([]);
    groups[groups.length - 1].push(pp);
    prevWasSectionStart = pp.isSectionStart;
  }

  const sections = groups
    .map((group, index) => ({
      label: sectionLabel(group, index),
      html: renderParagraphGroup(group, levelOf),
    }))
    .filter((section) => section.html.trim() !== "");

  const fullHtml = sections.map((section) => section.html).join("");

  return { sections, fullHtml };
}
