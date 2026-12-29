/**
 * Chat2Office — Pure-JS LaTeX to Microsoft Word Native Equation (OMML) Converter
 * Generates genuine editable Office Math Markup Language (<m:oMath>) for Word & WPS!
 */

const GREEK_AND_SYMBOLS = {
  "\\alpha": "α", "\\beta": "β", "\\gamma": "γ", "\\delta": "δ", "\\epsilon": "ϵ",
  "\\varepsilon": "ε", "\\zeta": "ζ", "\\eta": "η", "\\theta": "θ", "\\vartheta": "ϑ",
  "\\iota": "ι", "\\kappa": "κ", "\\lambda": "λ", "\\mu": "μ", "\\nu": "ν",
  "\\xi": "ξ", "\\pi": "π", "\\rho": "ρ", "\\sigma": "σ", "\\tau": "τ",
  "\\upsilon": "υ", "\\phi": "ϕ", "\\varphi": "φ", "\\chi": "χ", "\\psi": "ψ",
  "\\omega": "ω", "\\Gamma": "Γ", "\\Delta": "Δ", "\\Theta": "Θ", "\\Lambda": "Λ",
  "\\Xi": "Ξ", "\\Pi": "Π", "\\Sigma": "Σ", "\\Upsilon": "Υ", "\\Phi": "Φ",
  "\\Psi": "Ψ", "\\Omega": "Ω",
  "\\pm": "±", "\\mp": "∓", "\\times": "×", "\\div": "÷", "\\cdot": "·",
  "\\ast": "∗", "\\star": "⋆", "\\circ": "∘", "\\bullet": "•",
  "\\leq": "≤", "\\le": "≤", "\\geq": "≥", "\\ge": "≥", "\\neq": "≠", "\\ne": "≠",
  "\\approx": "≈", "\\equiv": "≡", "\\sim": "∼", "\\simeq": "≃", "\\cong": "≅",
  "\\propto": "∝", "\\infty": "∞", "\\partial": "∂", "\\nabla": "∇",
  "\\forall": "∀", "\\exists": "∃", "\\in": "∈", "\\notin": "∉",
  "\\subset": "⊂", "\\subseteq": "⊆", "\\supset": "⊃", "\\supseteq": "⊇",
  "\\cup": "∪", "\\cap": "∩", "\\emptyset": "∅", "\\varnothing": "∅",
  "\\to": "→", "\\rightarrow": "→", "\\leftarrow": "←", "\\leftrightarrow": "↔",
  "\\Rightarrow": "⇒", "\\Leftarrow": "⇐", "\\Leftrightarrow": "⇔", "\\implies": "⇒",
  "\\iff": "⇔", "\\mapsto": "↦", "\\sum": "∑", "\\prod": "∏", "\\int": "∫",
  "\\iint": "∬", "\\iiint": "∭", "\\oint": "∮", "\\lim": "lim", "\\log": "log",
  "\\ln": "ln", "\\exp": "exp", "\\sin": "sin", "\\cos": "cos", "\\tan": "tan",
  "\\cot": "cot", "\\sec": "sec", "\\csc": "csc", "\\arcsin": "arcsin",
  "\\arccos": "arccos", "\\arctan": "arctan", "\\max": "max", "\\min": "min",
  "\\arg": "arg", "\\det": "det", "\\dots": "…", "\\ldots": "…", "\\cdots": "⋯",
  "\\vdots": "⋮", "\\ddots": "⋱", "\\angle": "∠", "\\perp": "⊥", "\\parallel": "∥",
  "\\degree": "°", "\\%": "%", "\\&": "&", "\\_": "_", "\\{": "{", "\\}": "}",
  "\\,": " ", "\\;": " ", "\\:": " ", "\\!": "", "\\quad": "  ", "\\qquad": "    ",
};

const NARY_OPS = {
  "\\sum": "∑",
  "\\prod": "∏",
  "\\int": "∫",
  "\\iint": "∬",
  "\\oint": "∮",
  "\\bigcup": "⋃",
  "\\bigcap": "⋂",
};

export function xmlEscape(str = "") {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function mRun(text, italic = true) {
  if (!text) return "";
  const rPr = italic ? "" : "<m:rPr><m:nor/></m:rPr>";
  return `<m:r>${rPr}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t xml:space="preserve">${xmlEscape(text)}</m:t></m:r>`;
}

function tokenizeLatex(src) {
  const tokens = [];
  let i = 0;
  const s = String(src || "").trim();
  while (i < s.length) {
    const ch = s[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === "\\") {
      if (i + 1 < s.length && /[a-zA-Z]/.test(s[i + 1])) {
        let j = i + 1;
        while (j < s.length && /[a-zA-Z]/.test(s[j])) j++;
        tokens.push({ type: "cmd", value: s.slice(i, j) });
        i = j;
      } else if (i + 1 < s.length) {
        tokens.push({ type: "cmd", value: s.slice(i, i + 2) });
        i += 2;
      } else {
        i++;
      }
      continue;
    }
    if (ch === "{" || ch === "}" || ch === "^" || ch === "_" || ch === "[" || ch === "]") {
      tokens.push({ type: ch, value: ch });
      i++;
      continue;
    }
    if (ch === "&") {
      tokens.push({ type: "amp", value: "&" });
      i++;
      continue;
    }
    // Group consecutive digits or letters/operators cleanly
    if (/[0-9.]/.test(ch)) {
      let j = i;
      while (j < s.length && /[0-9.]/.test(s[j])) j++;
      tokens.push({ type: "num", value: s.slice(i, j) });
      i = j;
      continue;
    }
    tokens.push({ type: "char", value: ch });
    i++;
  }
  return tokens;
}

class OmmlParser {
  constructor(tokens) {
    this.tokens = tokens;
    this.pos = 0;
  }

  peek(offset = 0) {
    return this.tokens[this.pos + offset] || null;
  }

  next() {
    return this.tokens[this.pos++] || null;
  }

  parseSequence(stopTypes = new Set()) {
    const parts = [];
    while (this.pos < this.tokens.length) {
      const tk = this.peek();
      if (!tk || stopTypes.has(tk.type)) break;
      if (tk.type === "cmd" && (tk.value === "\\right" || tk.value === "\\end")) break;
      parts.push(this.parseScriptedAtom());
    }
    return parts.join("");
  }

  parseGroupOrAtom() {
    const tk = this.peek();
    if (!tk) return mRun("");
    if (tk.type === "{") {
      this.next();
      const inner = this.parseSequence(new Set(["}"]));
      if (this.peek()?.type === "}") this.next();
      return inner;
    }
    return this.parseAtom();
  }

  parseScriptedAtom() {
    const tk = this.peek();
    // Handle N-ary operators (\sum, \int, \prod) with optional _{sub}^{sup}
    if (tk && tk.type === "cmd" && NARY_OPS[tk.value]) {
      const opChar = NARY_OPS[tk.value];
      this.next();
      let sub = "";
      let sup = "";
      for (let k = 0; k < 2; k++) {
        if (this.peek()?.type === "_") {
          this.next();
          sub = this.parseGroupOrAtom();
        } else if (this.peek()?.type === "^") {
          this.next();
          sup = this.parseGroupOrAtom();
        }
      }
      // Body expression right after the nary operator (optional single scripted atom)
      const body = this.peek() && this.peek().type !== "}" ? this.parseScriptedAtom() : mRun(" ");
      const subHide = sub ? "" : `<m:subHide m:val="1"/>`;
      const supHide = sup ? "" : `<m:supHide m:val="1"/>`;
      return `<m:nary><m:naryPr><m:chr m:val="${xmlEscape(opChar)}"/>${subHide}${supHide}</m:naryPr><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup><m:e>${body}</m:e></m:nary>`;
    }

    const base = this.parseAtom();
    let sub = null;
    let sup = null;
    for (let k = 0; k < 2; k++) {
      if (this.peek()?.type === "_") {
        this.next();
        sub = this.parseGroupOrAtom();
      } else if (this.peek()?.type === "^") {
        this.next();
        sup = this.parseGroupOrAtom();
      }
    }
    if (sub !== null && sup !== null) {
      return `<m:sSubSup><m:e>${base}</m:e><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup></m:sSubSup>`;
    }
    if (sub !== null) {
      return `<m:sSub><m:e>${base}</m:e><m:sub>${sub}</m:sub></m:sSub>`;
    }
    if (sup !== null) {
      return `<m:sSup><m:e>${base}</m:e><m:sup>${sup}</m:sup></m:sSup>`;
    }
    return base;
  }

  parseAtom() {
    const tk = this.next();
    if (!tk) return "";

    if (tk.type === "{") {
      const inner = this.parseSequence(new Set(["}"]));
      if (this.peek()?.type === "}") this.next();
      return inner;
    }

    if (tk.type === "num") {
      return mRun(tk.value, false);
    }

    if (tk.type === "char" || tk.type === "[" || tk.type === "]") {
      const isLetter = /^[a-zA-Z]$/.test(tk.value);
      return mRun(tk.value, isLetter);
    }

    if (tk.type === "cmd") {
      const cmd = tk.value;

      // Fraction: \frac{a}{b}, \dfrac{a}{b}, \tfrac{a}{b}
      if (cmd === "\\frac" || cmd === "\\dfrac" || cmd === "\\tfrac") {
        const num = this.parseGroupOrAtom();
        const den = this.parseGroupOrAtom();
        return `<m:f><m:num>${num}</m:num><m:den>${den}</m:den></m:f>`;
      }

      // Square root / Nth root: \sqrt[n]{x} or \sqrt{x}
      if (cmd === "\\sqrt") {
        let deg = null;
        if (this.peek()?.type === "[") {
          this.next();
          deg = this.parseSequence(new Set(["]"]));
          if (this.peek()?.type === "]") this.next();
        }
        const rad = this.parseGroupOrAtom();
        if (deg !== null) {
          return `<m:rad><m:deg>${deg}</m:deg><m:e>${rad}</m:e></m:rad>`;
        }
        return `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${rad}</m:e></m:rad>`;
      }

      // Delimiters: \left( ... \right)
      if (cmd === "\\left") {
        const openTk = this.next();
        const openCh = openTk ? (GREEK_AND_SYMBOLS[openTk.value] || openTk.value) : "(";
        const inner = this.parseSequence(new Set(["}"]));
        let closeCh = ")";
        if (this.peek()?.type === "cmd" && this.peek().value === "\\right") {
          this.next();
          const closeTk = this.next();
          closeCh = closeTk ? (GREEK_AND_SYMBOLS[closeTk.value] || closeTk.value) : ")";
        }
        const beg = openCh === "." ? "" : `<m:begChr m:val="${xmlEscape(openCh)}"/>`;
        const end = closeCh === "." ? "" : `<m:endChr m:val="${xmlEscape(closeCh)}"/>`;
        return `<m:d><m:dPr>${beg}${end}</m:dPr><m:e>${inner}</m:e></m:d>`;
      }

      // Accents: \hat{x}, \bar{x}, \vec{x}, \tilde{x}, \overline{x}
      if (cmd === "\\hat" || cmd === "\\bar" || cmd === "\\vec" || cmd === "\\tilde" || cmd === "\\dot") {
        const accentMap = { "\\hat": "^", "\\bar": "¯", "\\vec": "→", "\\tilde": "~", "\\dot": "˙" };
        const base = this.parseGroupOrAtom();
        return `<m:acc><m:accPr><m:chr m:val="${xmlEscape(accentMap[cmd])}"/></m:accPr><m:e>${base}</m:e></m:acc>`;
      }
      if (cmd === "\\overline") {
        const base = this.parseGroupOrAtom();
        return `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${base}</m:e></m:bar>`;
      }

      // Text / upright formatting: \text{...}, \mathrm{...}, \mathbf{...}
      if (cmd === "\\text" || cmd === "\\mathrm" || cmd === "\\operatorname" || cmd === "\\mathbf" || cmd === "\\boldsymbol") {
        const text = this.readRawGroupText();
        return mRun(text, false);
      }

      // Matrix environments: \begin{bmatrix} a & b \\ c & d \end{bmatrix}
      if (cmd === "\\begin") {
        const envName = this.readRawGroupText().replace(/\s+/g, "");
        const rows = [[]];
        while (this.pos < this.tokens.length) {
          const cur = this.peek();
          if (cur?.type === "cmd" && cur.value === "\\end") {
            this.next();
            this.readRawGroupText();
            break;
          }
          if (cur?.type === "cmd" && cur.value === "\\\\") {
            this.next();
            rows.push([]);
            continue;
          }
          if (cur?.type === "amp") {
            this.next();
            rows[rows.length - 1].push("__COL_SEP__");
            continue;
          }
          rows[rows.length - 1].push(this.parseScriptedAtom());
        }
        const mrXml = rows
          .map((row) => {
            const cols = [[]];
            for (const item of row) {
              if (item === "__COL_SEP__") cols.push([]);
              else cols[cols.length - 1].push(item);
            }
            return `<m:mr>${cols.map((c) => `<m:e>${c.join("")}</m:e>`).join("")}</m:mr>`;
          })
          .join("");
        const matrixXml = `<m:m>${mrXml}</m:m>`;
        const delimMap = { pmatrix: ["(", ")"], bmatrix: ["[", "]"], Bmatrix: ["{", "}"], vmatrix: ["|", "|"], cases: ["{", ""] };
        const delims = delimMap[envName];
        if (delims) {
          return `<m:d><m:dPr><m:begChr m:val="${xmlEscape(delims[0])}"/><m:endChr m:val="${xmlEscape(delims[1])}"/></m:dPr><m:e>${matrixXml}</m:e></m:d>`;
        }
        return matrixXml;
      }

      // Ignorable layout commands
      if (cmd === "\\displaystyle" || cmd === "\\textstyle" || cmd === "\\limits" || cmd === "\\nolimits" || cmd === "\\bigl" || cmd === "\\bigr") {
        return "";
      }

      if (GREEK_AND_SYMBOLS[cmd] !== undefined) {
        const sym = GREEK_AND_SYMBOLS[cmd];
        const upright = /^[a-z]{2,}$/.test(sym) || !/^[a-zA-Zα-ωΑ-Ω]$/.test(sym);
        return mRun(sym, !upright);
      }

      // Fallback for unknown command: render clean command name without backslash
      return mRun(cmd.replace(/^\\/, ""), false);
    }

    return "";
  }

  readRawGroupText() {
    if (this.peek()?.type !== "{") {
      const tk = this.next();
      return tk ? tk.value : "";
    }
    this.next(); // consume '{'
    let depth = 1;
    const chunks = [];
    while (this.pos < this.tokens.length && depth > 0) {
      const tk = this.next();
      if (tk.type === "{") depth++;
      else if (tk.type === "}") depth--;
      else chunks.push(GREEK_AND_SYMBOLS[tk.value] ?? tk.value);
    }
    return chunks.join("");
  }
}

/**
 * Convert a LaTeX math string into Word-native <m:oMath> (inline) or <m:oMathPara> (display).
 */
export function latexToOmml(latex, { display = false } = {}) {
  const clean = String(latex || "").trim();
  if (!clean) return "";
  const tokens = tokenizeLatex(clean);
  const parser = new OmmlParser(tokens);
  const inner = parser.parseSequence() || mRun(clean, false);
  const oMath = `<m:oMath>${inner}</m:oMath>`;
  return display ? `<m:oMathPara>${oMath}</m:oMathPara>` : oMath;
}
