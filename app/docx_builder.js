/**
 * Chat2Office — Pure-JS OOXML (.docx) Generator (Zero External Dependencies!)
 * Produces valid Word/WPS/Google Docs/LibreOffice .docx archives with:
 * - Native editable Word math equations (OMML <m:oMath> / <m:oMathPara>)
 * - Styled tables with headers & crisp borders
 * - Shaded monospace code blocks with language badge
 * - 3 professional document templates: academic | executive | compact
 */

import { latexToOmml, xmlEscape } from "./omml.js";

// --- Minimal Pure-JS CRC32 + Uncompressed ZIP (STORE) Archive Builder ---
const CRC_TABLE = new Uint32Array(256);
for (let i = 0; i < 256; i++) {
  let c = i;
  for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
  CRC_TABLE[i] = c >>> 0;
}

function crc32(bytes) {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) {
    crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function buildZipBytes(entries) {
  const enc = new TextEncoder();
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const { name, content } of entries) {
    const nameBytes = enc.encode(name);
    const dataBytes = typeof content === "string" ? enc.encode(content) : content;
    const crc = crc32(dataBytes);
    const size = dataBytes.length;

    const localHeader = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(localHeader.buffer);
    lv.setUint32(0, 0x04034b50, true); // Local file header signature
    lv.setUint16(4, 20, true);         // Version needed (2.0)
    lv.setUint16(6, 0x0800, true);     // UTF-8 filename flag
    lv.setUint16(8, 0, true);          // Compression method: 0 (STORE)
    lv.setUint16(10, 0, true);         // Mod time
    lv.setUint16(12, 0x5421, true);    // Mod date
    lv.setUint32(14, crc, true);
    lv.setUint32(18, size, true);
    lv.setUint32(22, size, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    localHeader.set(nameBytes, 30);

    localParts.push(localHeader, dataBytes);

    const centralHeader = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(centralHeader.buffer);
    cv.setUint32(0, 0x02014b50, true); // Central directory signature
    cv.setUint16(4, 20, true);         // Version made by
    cv.setUint16(6, 20, true);         // Version needed
    cv.setUint16(8, 0x0800, true);     // UTF-8 flag
    cv.setUint16(10, 0, true);         // STORE
    cv.setUint16(12, 0, true);
    cv.setUint16(14, 0x5421, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, size, true);
    cv.setUint32(24, size, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset, true);
    centralHeader.set(nameBytes, 46);

    centralParts.push(centralHeader);
    offset += localHeader.length + dataBytes.length;
  }

  const centralSize = centralParts.reduce((s, p) => s + p.length, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, entries.length, true);
  ev.setUint16(10, entries.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  const totalLen = offset + centralSize + eocd.length;
  const out = new Uint8Array(totalLen);
  let cursor = 0;
  for (const part of [...localParts, ...centralParts, eocd]) {
    out.set(part, cursor);
    cursor += part.length;
  }
  return out;
}

const TEMPLATES = {
  academic: {
    font: "Calibri",
    cjkFont: "Microsoft YaHei",
    accent: "0F4C5C",
    userBg: "F1F7F9",
    userBorder: "0F4C5C",
    tableHeadBg: "E6F2F5",
    codeBg: "F4F6F8",
    marginTwips: 1440, // 1 inch
    bodySize: 22,      // 11pt
  },
  executive: {
    font: "Segoe UI",
    cjkFont: "Microsoft YaHei",
    accent: "1D3557",
    userBg: "EEF2F8",
    userBorder: "1D3557",
    tableHeadBg: "E2E8F0",
    codeBg: "F3F4F6",
    marginTwips: 1260,
    bodySize: 21,
  },
  compact: {
    font: "Arial",
    cjkFont: "Microsoft YaHei",
    accent: "047857",
    userBg: "ECFDF5",
    userBorder: "047857",
    tableHeadBg: "D1FAE5",
    codeBg: "F3F4F6",
    marginTwips: 900,
    bodySize: 20,
  },
};

function renderInlineRuns(inlines, tpl) {
  return (inlines || [])
    .map((node) => {
      if (node.type === "math_inline") {
        return latexToOmml(node.latex, { display: false });
      }
      if (node.type === "code_inline") {
        return `<w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="${tpl.cjkFont}"/><w:sz w:val="${tpl.bodySize - 2}"/><w:shd w:val="clear" w:color="auto" w:fill="EEF2F6"/><w:color w:val="B91C1C"/></w:rPr><w:t xml:space="preserve">${xmlEscape(node.text)}</w:t></w:r>`;
      }
      const rPrParts = [
        `<w:rFonts w:ascii="${tpl.font}" w:hAnsi="${tpl.font}" w:eastAsia="${tpl.cjkFont}"/>`,
        `<w:sz w:val="${tpl.bodySize}"/>`,
      ];
      if (node.bold) rPrParts.push("<w:b/>");
      if (node.italic) rPrParts.push("<w:i/>");
      if (node.href) rPrParts.push('<w:color w:val="0B5ED7"/><w:u w:val="single"/>');
      return `<w:r><w:rPr>${rPrParts.join("")}</w:rPr><w:t xml:space="preserve">${xmlEscape(node.text || "")}</w:t></w:r>`;
    })
    .join("");
}

function renderBlockXml(block, tpl) {
  if (block.type === "heading") {
    const lvl = Math.min(4, Math.max(1, Number(block.level || 2)));
    const sz = { 1: 32, 2: 28, 3: 24, 4: 22 }[lvl];
    return `<w:p><w:pPr><w:spacing w:before="220" w:after="100"/><w:keepNext/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="${tpl.font}" w:hAnsi="${tpl.font}" w:eastAsia="${tpl.cjkFont}"/><w:b/><w:sz w:val="${sz}"/><w:color w:val="${tpl.accent}"/></w:rPr><w:t xml:space="preserve">${xmlEscape(block.text)}</w:t></w:r></w:p>`;
  }

  if (block.type === "math_block") {
    return `<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="140" w:after="140"/></w:pPr>${latexToOmml(block.latex, { display: true })}</w:p>`;
  }

  if (block.type === "code_block") {
    const lang = block.lang ? `[${block.lang}]` : "Code";
    const lines = String(block.code || "").replace(/\r\n/g, "\n").split("\n");
    const headerP = `<w:p><w:pPr><w:spacing w:before="120" w:after="40"/><w:shd w:val="clear" w:color="auto" w:fill="E2E8F0"/><w:ind w:left="140" w:right="140"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/><w:b/><w:sz w:val="18"/><w:color w:val="334155"/></w:rPr><w:t xml:space="preserve">${xmlEscape(lang)}</w:t></w:r></w:p>`;
    const codePs = lines.map(
      (ln, idx) =>
        `<w:p><w:pPr><w:spacing w:before="0" w:after="${idx === lines.length - 1 ? 120 : 20}" w:line="260" w:lineRule="auto"/><w:shd w:val="clear" w:color="auto" w:fill="${tpl.codeBg}"/><w:ind w:left="180" w:right="140"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:eastAsia="${tpl.cjkFont}"/><w:sz w:val="18"/><w:color w:val="1E293B"/></w:rPr><w:t xml:space="preserve">${xmlEscape(ln || " ")}</w:t></w:r></w:p>`
    );
    return headerP + codePs.join("");
  }

  if (block.type === "table") {
    const rows = block.rows || [];
    if (!rows.length) return "";
    const trXml = rows
      .map((row, rIdx) => {
        const isHead = rIdx === 0 && block.hasHeader !== false;
        const cells = row
          .map((cell) => {
            const shd = isHead ? `<w:shd w:val="clear" w:color="auto" w:fill="${tpl.tableHeadBg}"/>` : "";
            const contentXml = Array.isArray(cell)
              ? renderInlineRuns(cell, tpl)
              : `<w:r><w:rPr><w:rFonts w:ascii="${tpl.font}" w:hAnsi="${tpl.font}" w:eastAsia="${tpl.cjkFont}"/><w:sz w:val="${tpl.bodySize - 2}"/>${isHead ? "<w:b/>" : ""}</w:rPr><w:t xml:space="preserve">${xmlEscape(String(cell || ""))}</w:t></w:r>`;
            return `<w:tc><w:tcPr>${shd}<w:tcMar><w:top w:w="90" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tcMar></w:tcPr><w:p><w:pPr><w:spacing w:before="20" w:after="20"/></w:pPr>${contentXml}</w:p></w:tc>`;
          })
          .join("");
        return `<w:tr>${isHead ? "<w:trPr><w:tblHeader/></w:trPr>" : ""}${cells}</w:tr>`;
      })
      .join("");
    return `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/><w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/></w:tblBorders></w:tblPr>${trXml}</w:tbl><w:p><w:pPr><w:spacing w:before="0" w:after="80"/></w:pPr></w:p>`;
  }

  if (block.type === "list") {
    return (block.items || [])
      .map((itemInlines, idx) => {
        const bullet = block.ordered ? `${idx + 1}. ` : "• ";
        const prefixRun = `<w:r><w:rPr><w:rFonts w:ascii="${tpl.font}" w:hAnsi="${tpl.font}" w:eastAsia="${tpl.cjkFont}"/><w:b/><w:sz w:val="${tpl.bodySize}"/></w:rPr><w:t xml:space="preserve">${xmlEscape(bullet)}</w:t></w:r>`;
        return `<w:p><w:pPr><w:ind w:left="360" w:hanging="220"/><w:spacing w:before="40" w:after="60" w:line="276" w:lineRule="auto"/></w:pPr>${prefixRun}${renderInlineRuns(itemInlines, tpl)}</w:p>`;
      })
      .join("");
  }

  if (block.type === "blockquote") {
    return `<w:p><w:pPr><w:ind w:left="360"/><w:pBdr><w:left w:val="single" w:sz="18" w:space="12" w:color="${tpl.accent}"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="F8FAFC"/><w:spacing w:before="100" w:after="100"/></w:pPr>${renderInlineRuns(block.inlines, tpl)}</w:p>`;
  }

  // Standard paragraph
  return `<w:p><w:pPr><w:spacing w:before="40" w:after="100" w:line="280" w:lineRule="auto"/></w:pPr>${renderInlineRuns(block.inlines, tpl)}</w:p>`;
}

/**
 * Build a complete OOXML .docx binary (Uint8Array) from a parsed conversation AST.
 */
export function buildDocxBytes(conversation, options = {}) {
  const tpl = TEMPLATES[options.template] || TEMPLATES.academic;
  const includePrompts = options.includePrompts !== false;
  const title = conversation.title || "AI Conversation Export";
  const source = conversation.platform || "AI Assistant";
  const exportedAt = options.exportedAt || new Date().toISOString().slice(0, 16).replace("T", " ");

  const bodyParts = [];

  // Clean document title banner
  bodyParts.push(
    `<w:p><w:pPr><w:spacing w:before="0" w:after="60"/><w:pBdr><w:bottom w:val="single" w:sz="12" w:space="8" w:color="${tpl.accent}"/></w:pBdr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="${tpl.font}" w:hAnsi="${tpl.font}" w:eastAsia="${tpl.cjkFont}"/><w:b/><w:sz w:val="38"/><w:color w:val="${tpl.accent}"/></w:rPr><w:t xml:space="preserve">${xmlEscape(title)}</w:t></w:r></w:p>`
  );
  bodyParts.push(
    `<w:p><w:pPr><w:spacing w:before="40" w:after="200"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="${tpl.font}" w:hAnsi="${tpl.font}" w:eastAsia="${tpl.cjkFont}"/><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve">${xmlEscape(`Source: ${source}   |   Exported: ${exportedAt}   |   Chat2Office`)}</w:t></w:r></w:p>`
  );

  for (const msg of conversation.messages || []) {
    if (msg.role === "user" && !includePrompts) continue;
    const isUser = msg.role === "user";
    const roleLabel = isUser ? "Prompt / User" : `${source} Response`;

    if (isUser) {
      const promptText = (msg.blocks || [])
        .map((b) => (b.inlines ? b.inlines.map((n) => n.text || n.latex || "").join("") : b.text || b.code || ""))
        .join("\n")
        .trim();
      bodyParts.push(
        `<w:p><w:pPr><w:spacing w:before="180" w:after="120"/><w:pBdr><w:left w:val="single" w:sz="24" w:space="12" w:color="${tpl.userBorder}"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="${tpl.userBg}"/><w:ind w:left="140" w:right="140"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="${tpl.font}" w:hAnsi="${tpl.font}" w:eastAsia="${tpl.cjkFont}"/><w:b/><w:sz w:val="18"/><w:color w:val="${tpl.accent}"/></w:rPr><w:t xml:space="preserve">${xmlEscape(roleLabel + ": ")}</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="${tpl.font}" w:hAnsi="${tpl.font}" w:eastAsia="${tpl.cjkFont}"/><w:sz w:val="${tpl.bodySize}"/><w:color w:val="1E293B"/></w:rPr><w:t xml:space="preserve">${xmlEscape(promptText)}</w:t></w:r></w:p>`
      );
    } else {
      bodyParts.push(
        `<w:p><w:pPr><w:spacing w:before="120" w:after="60"/><w:keepNext/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="${tpl.font}" w:hAnsi="${tpl.font}" w:eastAsia="${tpl.cjkFont}"/><w:b/><w:sz w:val="18"/><w:color w:val="475569"/></w:rPr><w:t xml:space="preserve">${xmlEscape(roleLabel)}</w:t></w:r></w:p>`
      );
      for (const blk of msg.blocks || []) {
        bodyParts.push(renderBlockXml(blk, tpl));
      }
    }
  }

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${bodyParts.join("\n    ")}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="${tpl.marginTwips}" w:right="${tpl.marginTwips}" w:bottom="${tpl.marginTwips}" w:left="${tpl.marginTwips}" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

  const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="${tpl.font}" w:hAnsi="${tpl.font}" w:eastAsia="${tpl.cjkFont}"/>
        <w:sz w:val="${tpl.bodySize}"/>
        <w:color w:val="1F2937"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
</w:styles>`;

  return buildZipBytes([
    { name: "[Content_Types].xml", content: contentTypesXml },
    { name: "_rels/.rels", content: rootRelsXml },
    { name: "word/_rels/document.xml.rels", content: docRelsXml },
    { name: "word/styles.xml", content: stylesXml },
    { name: "word/document.xml", content: documentXml },
  ]);
}
