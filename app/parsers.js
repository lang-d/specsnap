/**
 * Chat2Office — Universal Multi-AI Platform DOM & Markdown AST Parser
 * Supports: ChatGPT, Claude, Google Gemini, DeepSeek, Perplexity, Kimi, Doubao (+ fallback!)
 * Preserves headings, bold/italic, inline/block LaTeX math (KaTeX/MathJax), tables, lists & code blocks.
 */

export function detectPlatform(hostname = "") {
  const h = String(hostname).toLowerCase();
  if (h.includes("chatgpt.com") || h.includes("chat.openai.com")) return "ChatGPT";
  if (h.includes("claude.ai")) return "Claude";
  if (h.includes("gemini.google.com")) return "Gemini";
  if (h.includes("deepseek.com")) return "DeepSeek";
  if (h.includes("perplexity.ai")) return "Perplexity";
  if (h.includes("kimi.moonshot.cn") || h.includes("kimi.com")) return "Kimi";
  if (h.includes("doubao.com")) return "Doubao";
  return "AI Assistant";
}

/**
 * Split raw text containing $...$ or \(...\) inline math into structured inline runs.
 */
export function parseTextWithInlineMath(text, style = {}) {
  const s = String(text || "");
  if (!s) return [];
  const runs = [];
  const regex = /(\\\((.+?)\\\)|\$([^$\n]+?)\$)/g;
  let last = 0;
  let m;
  while ((m = regex.exec(s)) !== null) {
    if (m.index > last) {
      runs.push({ type: "text", text: s.slice(last, m.index), ...style });
    }
    const latex = (m[2] ?? m[3] ?? "").trim();
    if (latex) runs.push({ type: "math_inline", latex });
    last = regex.lastIndex;
  }
  if (last < s.length) {
    runs.push({ type: "text", text: s.slice(last), ...style });
  }
  return runs;
}

/**
 * Convert a DOM Element (live browser) into structured inline runs, extracting KaTeX/MathJax LaTeX cleanly.
 */
export function extractInlinesFromElement(el, style = {}) {
  const out = [];
  for (const child of el.childNodes || []) {
    if (child.nodeType === 3) {
      const txt = child.textContent || "";
      if (txt) out.push(...parseTextWithInlineMath(txt, style));
      continue;
    }
    if (child.nodeType !== 1) continue;
    const tag = child.tagName.toUpperCase();

    // KaTeX or MathJax inline formula extraction!
    if (
      child.classList?.contains("katex") ||
      child.classList?.contains("katex-display") ||
      tag === "MATH" ||
      child.getAttribute?.("data-math") ||
      child.getAttribute?.("data-latex")
    ) {
      const ann = child.querySelector?.('annotation[encoding="application/x-tex"]');
      const latex =
        ann?.textContent?.trim() ||
        child.getAttribute?.("data-math") ||
        child.getAttribute?.("data-latex") ||
        child.textContent?.trim() ||
        "";
      if (latex) out.push({ type: "math_inline", latex });
      continue;
    }

    if (tag === "CODE") {
      out.push({ type: "code_inline", text: child.textContent || "" });
      continue;
    }
    if (tag === "BR") {
      out.push({ type: "text", text: "\n", ...style });
      continue;
    }
    const nextStyle = { ...style };
    if (tag === "STRONG" || tag === "B") nextStyle.bold = true;
    if (tag === "EM" || tag === "I") nextStyle.italic = true;
    if (tag === "A" && child.getAttribute?.("href")) nextStyle.href = child.getAttribute("href");
    out.push(...extractInlinesFromElement(child, nextStyle));
  }
  return out;
}

/**
 * Convert a message container DOM Element into structured document blocks (headings, math blocks, code, tables, lists, paragraphs).
 */
export function extractBlocksFromElement(container) {
  const blocks = [];

  function walk(node) {
    for (const child of node.childNodes || []) {
      if (child.nodeType === 3) {
        const txt = (child.textContent || "").trim();
        if (txt) blocks.push({ type: "paragraph", inlines: parseTextWithInlineMath(txt) });
        continue;
      }
      if (child.nodeType !== 1) continue;
      const tag = child.tagName.toUpperCase();
      if (["BUTTON", "SVG", "SCRIPT", "STYLE", "NAV"].includes(tag)) continue;

      // Display Math block (KaTeX display / MathJax display)
      if (
        child.classList?.contains("katex-display") ||
        child.classList?.contains("math-display") ||
        (child.getAttribute?.("data-display") === "true" && (child.getAttribute("data-latex") || child.getAttribute("data-math")))
      ) {
        const ann = child.querySelector?.('annotation[encoding="application/x-tex"]');
        const latex = ann?.textContent?.trim() || child.getAttribute?.("data-latex") || child.getAttribute?.("data-math") || "";
        if (latex) {
          blocks.push({ type: "math_block", latex });
          continue;
        }
      }

      // Headings
      if (/^H[1-6]$/.test(tag)) {
        const text = (child.textContent || "").trim();
        if (text) blocks.push({ type: "heading", level: Number(tag[1]), text });
        continue;
      }

      // Fenced Code Blocks
      if (tag === "PRE") {
        const codeEl = child.querySelector?.("code") || child;
        const cls = codeEl.className || "";
        const langMatch = cls.match(/language-([a-zA-Z0-9_+#.-]+)/);
        const code = (codeEl.textContent || "").replace(/\n$/, "");
        if (code.trim()) blocks.push({ type: "code_block", lang: langMatch ? langMatch[1] : "", code });
        continue;
      }

      // Tables
      if (tag === "TABLE") {
        const rows = [];
        const trEls = child.querySelectorAll ? child.querySelectorAll("tr") : [];
        let hasHeader = false;
        for (const tr of trEls) {
          const cells = [];
          const cellEls = tr.querySelectorAll ? tr.querySelectorAll("th, td") : [];
          for (const c of cellEls) {
            if (c.tagName.toUpperCase() === "TH") hasHeader = true;
            cells.push(extractInlinesFromElement(c));
          }
          if (cells.length) rows.push(cells);
        }
        if (rows.length) blocks.push({ type: "table", hasHeader, rows });
        continue;
      }

      // Lists
      if (tag === "UL" || tag === "OL") {
        const items = [];
        for (const li of child.children || []) {
          if (li.tagName?.toUpperCase() === "LI") {
            const inlines = extractInlinesFromElement(li);
            if (inlines.length) items.push(inlines);
          }
        }
        if (items.length) blocks.push({ type: "list", ordered: tag === "OL", items });
        continue;
      }

      // Blockquote
      if (tag === "BLOCKQUOTE") {
        const inlines = extractInlinesFromElement(child);
        if (inlines.length) blocks.push({ type: "blockquote", inlines });
        continue;
      }

      // Paragraph
      if (tag === "P") {
        const txt = (child.textContent || "").trim();
        const displayMatch = txt.match(/^\$\$([\s\S]+?)\$\$$/) || txt.match(/^\\\[([\s\S]+?)\\\]$/);
        if (displayMatch) {
          blocks.push({ type: "math_block", latex: displayMatch[1].trim() });
        } else {
          const inlines = extractInlinesFromElement(child);
          if (inlines.length) blocks.push({ type: "paragraph", inlines });
        }
        continue;
      }

      // Wrapper divs/sections: recurse cleanly
      walk(child);
    }
  }

  walk(container);
  if (!blocks.length) {
    const raw = (container.textContent || "").trim();
    if (raw) blocks.push({ type: "paragraph", inlines: parseTextWithInlineMath(raw) });
  }
  return blocks;
}

/**
 * Pure-text Markdown parser (for unit testing & paste-mode fallback without DOM).
 */
export function parseMarkdownToBlocks(md = "") {
  const lines = String(md).replace(/\r\n/g, "\n").split("\n");
  const blocks = [];
  let i = 0;

  function parseInlineMd(line) {
    const runs = [];
    const regex = /(\*\*([^*]+)\*\*|`([^`]+)`|\\\((.+?)\\\)|\$([^$\n]+?)\$)/g;
    let last = 0;
    let m;
    while ((m = regex.exec(line)) !== null) {
      if (m.index > last) runs.push({ type: "text", text: line.slice(last, m.index) });
      if (m[2] !== undefined) runs.push({ type: "text", text: m[2], bold: true });
      else if (m[3] !== undefined) runs.push({ type: "code_inline", text: m[3] });
      else runs.push({ type: "math_inline", latex: (m[4] ?? m[5] ?? "").trim() });
      last = regex.lastIndex;
    }
    if (last < line.length) runs.push({ type: "text", text: line.slice(last) });
    return runs;
  }

  while (i < lines.length) {
    const ln = lines[i];
    if (!ln.trim()) { i++; continue; }

    // Display math $$ ... $$
    if (ln.trim().startsWith("$$")) {
      const single = ln.trim().match(/^\$\$(.+)\$\$$/);
      if (single) {
        blocks.push({ type: "math_block", latex: single[1].trim() });
        i++;
        continue;
      }
      const mathLines = [];
      i++;
      while (i < lines.length && !lines[i].trim().startsWith("$$")) {
        mathLines.push(lines[i]);
        i++;
      }
      if (i < lines.length) i++;
      blocks.push({ type: "math_block", latex: mathLines.join("\n").trim() });
      continue;
    }

    // Fenced code block ```lang
    if (ln.trim().startsWith("```")) {
      const lang = ln.trim().slice(3).trim();
      const codeLines = [];
      i++;
      while (i < lines.length && !lines[i].trim().startsWith("```")) {
        codeLines.push(lines[i]);
        i++;
      }
      if (i < lines.length) i++;
      blocks.push({ type: "code_block", lang, code: codeLines.join("\n") });
      continue;
    }

    // Heading
    const hm = ln.match(/^(#{1,6})\s+(.+)$/);
    if (hm) {
      blocks.push({ type: "heading", level: hm[1].length, text: hm[2].trim() });
      i++;
      continue;
    }

    // Markdown table
    if (ln.includes("|") && i + 1 < lines.length && /^\s*\|?[\s:-]+\|[\s|:-]*$/.test(lines[i + 1])) {
      const parseRow = (rowStr) =>
        rowStr
          .trim()
          .replace(/^\|/, "")
          .replace(/\|$/, "")
          .split("|")
          .map((c) => parseInlineMd(c.trim()));
      const rows = [parseRow(ln)];
      i += 2; // skip separator
      while (i < lines.length && lines[i].includes("|") && lines[i].trim()) {
        rows.push(parseRow(lines[i]));
        i++;
      }
      blocks.push({ type: "table", hasHeader: true, rows });
      continue;
    }

    // Lists
    if (/^\s*[-*]\s+/.test(ln) || /^\s*\d+\.\s+/.test(ln)) {
      const ordered = /^\s*\d+\.\s+/.test(ln);
      const items = [];
      const pat = ordered ? /^\s*\d+\.\s+(.*)$/ : /^\s*[-*]\s+(.*)$/;
      while (i < lines.length && pat.test(lines[i])) {
        items.push(parseInlineMd(lines[i].match(pat)[1]));
        i++;
      }
      blocks.push({ type: "list", ordered, items });
      continue;
    }

    // Blockquote
    if (ln.trim().startsWith(">")) {
      blocks.push({ type: "blockquote", inlines: parseInlineMd(ln.trim().replace(/^>\s?/, "")) });
      i++;
      continue;
    }

    // Paragraph
    blocks.push({ type: "paragraph", inlines: parseInlineMd(ln) });
    i++;
  }
  return blocks;
}

/**
 * Extract full structured conversation from a live AI chat document.
 */
export function extractConversationFromDocument(doc, locationObj) {
  const platform = detectPlatform(locationObj?.hostname || "");
  const title = (doc.title || `${platform} Conversation`)
    .replace(/\s*[-|–]\s*(ChatGPT|Claude|Google Gemini|DeepSeek|Perplexity|Kimi|豆包).*$/i, "")
    .trim() || `${platform} Conversation`;

  const messages = [];
  const pushTurn = (role, el) => {
    const blocks = extractBlocksFromElement(el);
    const preview = blocks
      .map((b) => (b.inlines ? b.inlines.map((x) => x.text || x.latex || "").join("") : b.text || b.code || b.latex || ""))
      .join(" ")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 90);
    if (blocks.length && preview) {
      messages.push({ id: `m_${messages.length + 1}`, role, preview, blocks });
    }
  };

  // Platform-specific high-precision selectors
  if (platform === "ChatGPT") {
    const turns = doc.querySelectorAll("[data-message-author-role]");
    for (const el of turns) {
      const role = el.getAttribute("data-message-author-role") === "user" ? "user" : "assistant";
      const body = el.querySelector(".markdown, .whitespace-pre-wrap") || el;
      pushTurn(role, body);
    }
  } else if (platform === "Claude") {
    const turns = doc.querySelectorAll('[data-testid="user-message"], .font-claude-message, .font-claude-response');
    for (const el of turns) {
      const role = el.getAttribute("data-testid") === "user-message" ? "user" : "assistant";
      pushTurn(role, el);
    }
  } else if (platform === "Gemini") {
    const turns = doc.querySelectorAll("user-query, model-response, .query-content, .model-response-text");
    for (const el of turns) {
      const tag = el.tagName.toLowerCase();
      const role = tag === "user-query" || el.classList.contains("query-content") ? "user" : "assistant";
      const body = el.querySelector(".markdown, .query-text") || el;
      pushTurn(role, body);
    }
  } else if (platform === "DeepSeek") {
    const turns = doc.querySelectorAll(".ds-markdown, .fbb737a4, [class*='message']");
    let idx = 0;
    for (const el of turns) {
      const isMd = el.classList.contains("ds-markdown");
      const role = isMd ? "assistant" : (idx % 2 === 0 ? "user" : "assistant");
      pushTurn(role, el);
      idx++;
    }
  } else if (platform === "Perplexity") {
    const turns = doc.querySelectorAll("h1, .prose");
    for (const el of turns) {
      const role = el.tagName.toUpperCase() === "H1" ? "user" : "assistant";
      pushTurn(role, el);
    }
  } else if (platform === "Kimi" || platform === "Doubao") {
    const turns = doc.querySelectorAll('[class*="user-content"], [class*="markdown"], [data-testid*="message"]');
    for (const el of turns) {
      const cls = String(el.className || "").toLowerCase();
      const role = cls.includes("user") ? "user" : "assistant";
      pushTurn(role, el);
    }
  }

  // Universal fallback if selectors didn't match (resilient to UI updates!)
  if (messages.length === 0) {
    const candidates = doc.querySelectorAll("article, .markdown, .prose, main section");
    let i = 0;
    for (const el of candidates) {
      pushTurn(i % 2 === 0 ? "user" : "assistant", el);
      i++;
    }
  }

  return { title, platform, url: locationObj?.href || "", messages };
}
