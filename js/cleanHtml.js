// Takes the compact HTML produced by docxParser.js and formats it for
// display/copying: block tags (p, ul, ol, li) get their own indented lines,
// while inline tags (strong, em, u, a, br) and text stay glued together on
// one line so no whitespace is ever inserted into a run of text that
// wasn't there originally. Comment/attribute stripping is defensive - the
// parser never emits either, except an <a>'s href, which is the one
// attribute deliberately kept.

const INLINE_TAGS = new Set(["STRONG", "EM", "U", "B", "I", "BR", "A"]);
const KEPT_ATTRIBUTES = { A: new Set(["href"]) };

export function cleanAndFormatHtml(html) {
  const container = document.createElement("div");
  container.innerHTML = html;
  removeComments(container);
  stripAttributes(container);
  return formatBlockChildren(container, 0).trim();
}

function removeComments(root) {
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_COMMENT);
  const toRemove = [];
  let node = walker.nextNode();
  while (node) {
    toRemove.push(node);
    node = walker.nextNode();
  }
  toRemove.forEach((n) => n.parentNode.removeChild(n));
}

function stripAttributes(root) {
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_ELEMENT);
  let node = walker.currentNode;
  while (node) {
    if (node !== root) {
      const keep = KEPT_ATTRIBUTES[node.tagName];
      Array.from(node.attributes || []).forEach((attr) => {
        if (!keep || !keep.has(attr.name)) node.removeAttribute(attr.name);
      });
    }
    node = walker.nextNode();
  }
}

function escapeText(str) {
  return str.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

function escapeAttr(str) {
  return escapeText(str).replace(/"/g, "&quot;");
}

function serializeInline(el) {
  if (el.tagName === "BR") return "<br>";
  const tag = el.tagName.toLowerCase();
  let inner = "";
  for (const child of Array.from(el.childNodes)) {
    if (child.nodeType === Node.TEXT_NODE) inner += escapeText(child.textContent);
    else if (child.nodeType === Node.ELEMENT_NODE) inner += serializeInline(child);
  }
  if (el.tagName === "A") {
    return `<a href="${escapeAttr(el.getAttribute("href") || "")}">${inner}</a>`;
  }
  return `<${tag}>${inner}</${tag}>`;
}

function formatBlockChildren(el, depth) {
  const indent = "  ".repeat(depth);
  let out = "";
  let buffer = "";

  const flush = () => {
    if (buffer.trim() !== "") out += indent + buffer + "\n";
    buffer = "";
  };

  for (const child of Array.from(el.childNodes)) {
    if (child.nodeType === Node.TEXT_NODE) {
      buffer += escapeText(child.textContent);
      continue;
    }
    if (child.nodeType !== Node.ELEMENT_NODE) continue;

    if (INLINE_TAGS.has(child.tagName)) {
      buffer += serializeInline(child);
    } else {
      flush();
      const tag = child.tagName.toLowerCase();
      out += indent + `<${tag}>\n`;
      out += formatBlockChildren(child, depth + 1);
      out += indent + `</${tag}>\n`;
    }
  }
  flush();
  return out;
}
