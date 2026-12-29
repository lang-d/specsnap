/**
 * SpecSnap — Zero-Dependency OpenAPI 3.x / Swagger 2.0 / Postman v2.1 Parser
 * Supports JSON directly + clean lightweight YAML-to-JS subset for OpenAPI/Swagger YAML specs.
 * Outputs:
 *   1. Normalized API Spec model
 *   2. Word (.docx) Conversation/Document structure for Chat2Office's docx_builder.js
 *   3. Multi-sheet Excel (.xlsx) sheets array (Endpoints, Parameters, Schemas, Responses) for TableSnap's xlsx_builder.js
 *   4. Clean Markdown (.md) API Specification
 */

const HTTP_METHODS = ["get", "post", "put", "patch", "delete", "options", "head"];

/**
 * Lightweight, zero-dependency YAML subset parser covering standard OpenAPI 3.x / Swagger 2.0 YAML files
 * (nested maps, sequences, quoted/unquoted scalars, booleans, numbers, null, block comments, inline [] / {}).
 */
export function parseSimpleYaml(yamlText = "") {
  const rawLines = String(yamlText || "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
  const lines = [];
  for (const line of rawLines) {
    if (!line.trim() || /^\s*#/.test(line) || /^\s*---\s*$/.test(line) || /^\s*\.\.\.\s*$/.test(line)) continue;
    const indent = line.match(/^ */)[0].length;
    lines.push({ indent, text: line.trim() });
  }
  if (!lines.length) throw new Error("Empty YAML document.");

  function stripInlineComment(s) {
    let inS = false, inD = false;
    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      if (ch === "'" && !inD) inS = !inS;
      else if (ch === '"' && !inS && s[i - 1] !== "\\") inD = !inD;
      else if (ch === "#" && !inS && !inD && (i === 0 || s[i - 1] === " " || s[i - 1] === "\t")) {
        return s.slice(0, i).trim();
      }
    }
    return s.trim();
  }

  function parseScalar(raw) {
    const s = stripInlineComment(raw);
    if (s === "" || s === "null" || s === "~") return null;
    if (s === "true") return true;
    if (s === "false") return false;
    if ((s.startsWith('"') && s.endsWith('"')) || (s.startsWith("'") && s.endsWith("'"))) {
      return s.slice(1, -1).replace(/\\"/g, '"').replace(/''/g, "'");
    }
    if ((s.startsWith("[") && s.endsWith("]")) || (s.startsWith("{") && s.endsWith("}"))) {
      try { return JSON.parse(s); } catch {
        if (s.startsWith("[")) {
          const inner = s.slice(1, -1).trim();
          return inner ? inner.split(",").map((x) => parseScalar(x.trim())) : [];
        }
      }
    }
    if (/^-?\d+(\.\d+)?$/.test(s)) return Number(s);
    return s;
  }

  function splitKeyVal(text) {
    let inS = false, inD = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (ch === "'" && !inD) inS = !inS;
      else if (ch === '"' && !inS && text[i - 1] !== "\\") inD = !inD;
      else if (ch === ":" && !inS && !inD && (i + 1 === text.length || text[i + 1] === " ")) {
        return [text.slice(0, i).trim().replace(/^["']|["']$/g, ""), text.slice(i + 1).trim()];
      }
    }
    return null;
  }

  let idx = 0;
  function parseBlock(minIndent) {
    if (idx >= lines.length) return null;
    const isSeq = lines[idx].text.startsWith("- ") || lines[idx].text === "-";
    if (isSeq) {
      const arr = [];
      while (idx < lines.length && lines[idx].indent === minIndent && (lines[idx].text.startsWith("- ") || lines[idx].text === "-")) {
        const rest = lines[idx].text === "-" ? "" : lines[idx].text.slice(2).trim();
        idx += 1;
        if (!rest) {
          arr.push(idx < lines.length && lines[idx].indent > minIndent ? parseBlock(lines[idx].indent) : null);
          continue;
        }
        const kv = splitKeyVal(rest);
        if (kv) {
          const obj = {};
          const [k, v] = kv;
          obj[k] = v ? parseScalar(v) : (idx < lines.length && lines[idx].indent > minIndent ? parseBlock(lines[idx].indent) : {});
          while (idx < lines.length && lines[idx].indent > minIndent) {
            const sub = lines[idx];
            const skv = splitKeyVal(sub.text);
            if (!skv) { idx += 1; continue; }
            const [sk, sv] = skv;
            idx += 1;
            obj[sk] = sv ? parseScalar(sv) : (idx < lines.length && lines[idx].indent > sub.indent ? parseBlock(lines[idx].indent) : {});
          }
          arr.push(obj);
        } else {
          arr.push(parseScalar(rest));
        }
      }
      return arr;
    }

    const obj = {};
    while (idx < lines.length && lines[idx].indent >= minIndent) {
      const cur = lines[idx];
      if (cur.indent > minIndent) break;
      const kv = splitKeyVal(cur.text);
      if (!kv) { idx += 1; continue; }
      const [k, v] = kv;
      idx += 1;
      if (v === "|" || v === ">" || v === "|-" || v === ">-") {
        const buf = [];
        while (idx < lines.length && lines[idx].indent > cur.indent) {
          buf.push(lines[idx].text);
          idx += 1;
        }
        obj[k] = buf.join(v.startsWith("|") ? "\n" : " ");
      } else if (v) {
        obj[k] = parseScalar(v);
      } else {
        obj[k] = idx < lines.length && lines[idx].indent > cur.indent ? parseBlock(lines[idx].indent) : null;
      }
    }
    return obj;
  }

  return parseBlock(lines[0].indent);
}

function resolveRef(root, obj) {
  if (!obj || typeof obj !== "object" || !obj.$ref || typeof obj.$ref !== "string") return obj;
  const refPath = obj.$ref.replace(/^#\//, "").split("/");
  let cur = root;
  for (const seg of refPath) {
    if (cur && typeof cur === "object" && seg in cur) cur = cur[seg];
    else return obj;
  }
  return cur;
}

function schemaTypeString(root, schema) {
  if (!schema || typeof schema !== "object") return "any";
  const resolved = resolveRef(root, schema);
  if (schema.$ref && !resolved?.type) return schema.$ref.split("/").pop();
  if (resolved.type === "array") return `array<${schemaTypeString(root, resolved.items)}>`;
  if (resolved.enum) return `enum(${resolved.enum.slice(0, 4).join("|")}${resolved.enum.length > 4 ? "|…" : ""})`;
  return resolved.format ? `${resolved.type || "object"} (${resolved.format})` : (resolved.type || (resolved.properties ? "object" : "any"));
}

function buildExampleFromSchema(root, schema, depth = 0) {
  if (!schema || depth > 3) return null;
  const s = resolveRef(root, schema);
  if (!s || typeof s !== "object") return null;
  if ("example" in s) return s.example;
  if ("default" in s) return s.default;
  if (s.enum?.length) return s.enum[0];
  if (s.type === "string") return s.format === "date-time" ? "2026-12-30T10:00:00Z" : (s.format === "uuid" ? "550e8400-e29b-41d4-a716-446655440000" : "string");
  if (s.type === "integer") return 0;
  if (s.type === "number") return 0.0;
  if (s.type === "boolean") return true;
  if (s.type === "array") return [buildExampleFromSchema(root, s.items, depth + 1)];
  if (s.properties && typeof s.properties === "object") {
    const out = {};
    for (const [k, v] of Object.entries(s.properties)) out[k] = buildExampleFromSchema(root, v, depth + 1);
    return out;
  }
  return {};
}

function normalizeOpenApi(doc) {
  const isV2 = Boolean(doc.swagger);
  const title = doc.info?.title || "API Specification";
  const version = doc.info?.version || "1.0.0";
  const description = doc.info?.description || "";
  const servers = isV2
    ? [`${(doc.schemes?.[0] || "https")}://${doc.host || "api.example.com"}${doc.basePath || ""}`]
    : (Array.isArray(doc.servers) && doc.servers.length ? doc.servers.map((s) => s.url) : ["https://api.example.com"]);

  const secDefs = isV2 ? (doc.securityDefinitions || {}) : (doc.components?.securitySchemes || {});
  const securitySchemes = Object.entries(secDefs).map(([name, s]) => ({
    name,
    type: s.type || "http",
    in: s.in || (s.scheme === "bearer" ? "header (Bearer)" : ""),
    description: s.description || "",
  }));

  const endpoints = [];
  for (const [pathStr, pathItem] of Object.entries(doc.paths || {})) {
    if (!pathItem || typeof pathItem !== "object") continue;
    const sharedParams = Array.isArray(pathItem.parameters) ? pathItem.parameters : [];
    for (const method of HTTP_METHODS) {
      const op = pathItem[method];
      if (!op || typeof op !== "object") continue;
      const mergedParams = [...sharedParams, ...(Array.isArray(op.parameters) ? op.parameters : [])]
        .map((p) => resolveRef(doc, p))
        .filter(Boolean)
        .map((p) => ({
          name: p.name || "",
          in: p.in || "query",
          type: p.schema ? schemaTypeString(doc, p.schema) : (p.type || "string"),
          required: Boolean(p.required),
          example: p.example ?? p.schema?.example ?? "",
          description: p.description || "",
        }));

      let reqBody = null;
      if (!isV2 && op.requestBody) {
        const rb = resolveRef(doc, op.requestBody);
        const content = rb.content || {};
        const ct = Object.keys(content)[0] || "application/json";
        const media = content[ct] || {};
        const ex = media.example ?? buildExampleFromSchema(doc, media.schema);
        reqBody = {
          contentType: ct,
          required: Boolean(rb.required),
          schemaType: schemaTypeString(doc, media.schema),
          example: ex ? JSON.stringify(ex, null, 2) : "",
        };
      } else if (isV2) {
        const bp = mergedParams.find((p) => p.in === "body");
        if (bp) {
          const orig = [...sharedParams, ...(op.parameters || [])].map((x) => resolveRef(doc, x)).find((x) => x.in === "body");
          const ex = buildExampleFromSchema(doc, orig?.schema);
          reqBody = {
            contentType: op.consumes?.[0] || "application/json",
            required: bp.required,
            schemaType: bp.type,
            example: ex ? JSON.stringify(ex, null, 2) : "",
          };
        }
      }

      const responses = Object.entries(op.responses || {}).map(([code, rRaw]) => {
        const r = resolveRef(doc, rRaw) || {};
        const ct = r.content ? (Object.keys(r.content)[0] || "application/json") : (isV2 ? (op.produces?.[0] || "application/json") : "");
        const schemaRef = r.content?.[ct]?.schema || r.schema;
        return {
          code,
          description: r.description || "",
          contentType: ct,
          schema: schemaRef ? schemaTypeString(doc, schemaRef) : "",
        };
      });

      endpoints.push({
        tag: (op.tags && op.tags[0]) || "General",
        method: method.toUpperCase(),
        path: pathStr,
        summary: op.summary || op.operationId || `${method.toUpperCase()} ${pathStr}`,
        description: op.description || "",
        operationId: op.operationId || "",
        deprecated: Boolean(op.deprecated),
        auth: op.security ? op.security.map((s) => Object.keys(s).join(", ")).join("; ") : (doc.security ? "Inherited" : "None"),
        parameters: mergedParams.filter((p) => p.in !== "body"),
        requestBody: reqBody,
        responses,
      });
    }
  }

  const rawSchemas = isV2 ? (doc.definitions || {}) : (doc.components?.schemas || {});
  const schemas = [];
  for (const [schemaName, sRaw] of Object.entries(rawSchemas)) {
    const s = resolveRef(doc, sRaw) || {};
    const reqSet = new Set(Array.isArray(s.required) ? s.required : []);
    if (s.properties && typeof s.properties === "object") {
      for (const [prop, pSchema] of Object.entries(s.properties)) {
        schemas.push({
          schema: schemaName,
          field: prop,
          type: schemaTypeString(doc, pSchema),
          required: reqSet.has(prop),
          example: pSchema?.example ?? "",
          description: pSchema?.description || "",
        });
      }
    } else {
      schemas.push({
        schema: schemaName,
        field: "(root)",
        type: schemaTypeString(doc, s),
        required: false,
        example: s.example ?? "",
        description: s.description || "",
      });
    }
  }

  return {
    format: isV2 ? "Swagger 2.0" : `OpenAPI ${doc.openapi || "3.x"}`,
    title,
    version,
    description,
    servers,
    securitySchemes,
    endpoints,
    schemas,
  };
}

function normalizePostman(doc) {
  const title = doc.info?.name || "Postman API Collection";
  const description = typeof doc.info?.description === "string" ? doc.info.description : "";
  const endpoints = [];
  const serverSet = new Set();

  function walk(items = [], folder = "General") {
    for (const item of items) {
      if (Array.isArray(item.item)) {
        walk(item.item, item.name || folder);
        continue;
      }
      const req = item.request;
      if (!req) continue;
      const method = (req.method || "GET").toUpperCase();
      const rawUrl = typeof req.url === "string" ? req.url : (req.url?.raw || "");
      let pathStr = rawUrl;
      try {
        if (rawUrl.startsWith("http")) {
          const u = new URL(rawUrl);
          serverSet.add(u.origin);
          pathStr = u.pathname;
        }
      } catch {
        // leave rawUrl with variables like {{baseUrl}}/orders
        const m = rawUrl.match(/^(\{\{[^}]+\}\})(\/.*)$/);
        if (m) { serverSet.add(m[1]); pathStr = m[2].split("?")[0]; }
      }
      const params = [];
      for (const h of req.header || []) {
        if (!h.disabled) params.push({ name: h.key, in: "header", type: "string", required: false, example: h.value || "", description: h.description || "" });
      }
      for (const q of req.url?.query || []) {
        if (!q.disabled) params.push({ name: q.key, in: "query", type: "string", required: false, example: q.value || "", description: q.description || "" });
      }
      let reqBody = null;
      if (req.body?.mode === "raw" && req.body.raw) {
        reqBody = { contentType: "application/json", required: true, schemaType: "json", example: String(req.body.raw).trim() };
      }
      endpoints.push({
        tag: folder,
        method,
        path: pathStr || "/",
        summary: item.name || `${method} ${pathStr}`,
        description: typeof req.description === "string" ? req.description : "",
        operationId: "",
        deprecated: false,
        auth: req.auth?.type || "Inherited",
        parameters: params,
        requestBody: reqBody,
        responses: (item.response || []).map((r) => ({
          code: String(r.code || 200),
          description: r.name || r.status || "",
          contentType: "application/json",
          schema: "",
        })),
      });
    }
  }
  walk(doc.item || [], "General");

  return {
    format: "Postman Collection v2.1",
    title,
    version: doc.info?.version || "1.0.0",
    description,
    servers: serverSet.size ? [...serverSet] : ["{{baseUrl}}"],
    securitySchemes: [],
    endpoints,
    schemas: [],
  };
}

export function parseApiSpec(rawText = "") {
  const txt = String(rawText || "").trim();
  if (!txt) throw new Error("Paste an OpenAPI/Swagger JSON/YAML or Postman Collection v2.1 JSON first.");

  let doc;
  if (txt.startsWith("{") || txt.startsWith("[")) {
    doc = JSON.parse(txt);
  } else {
    try {
      doc = JSON.parse(txt);
    } catch {
      doc = parseSimpleYaml(txt);
    }
  }

  if (!doc || typeof doc !== "object") throw new Error("Input could not be parsed as an API specification.");
  if (doc.openapi || doc.swagger || doc.paths) return normalizeOpenApi(doc);
  if (doc.info?.schema?.includes("postman") || Array.isArray(doc.item)) return normalizePostman(doc);
  throw new Error("Unrecognized format. Supported: OpenAPI 3.x (JSON/YAML), Swagger 2.0 (JSON/YAML), Postman Collection v2.1 (JSON).");
}

export function specToSheets(spec, { maxEndpoints = Infinity } = {}) {
  const eps = (spec.endpoints || []).slice(0, maxEndpoints);
  const endpointRows = [
    ["Tag", "Method", "Path", "Summary", "Auth", "Deprecated", "QA Status", "Notes"],
    ...eps.map((e) => [e.tag, e.method, e.path, e.summary, e.auth, e.deprecated ? "YES" : "NO", "Pending", e.description.replace(/\s+/g, " ").slice(0, 120)]),
  ];
  const paramRows = [
    ["Method", "Path", "In", "Parameter", "Type", "Required", "Example", "Description"],
  ];
  for (const e of eps) {
    for (const p of e.parameters || []) {
      paramRows.push([e.method, e.path, p.in, p.name, p.type, p.required ? "YES" : "NO", String(p.example ?? ""), p.description]);
    }
  }
  const respRows = [
    ["Method", "Path", "Status Code", "Content-Type", "Schema", "Description"],
  ];
  for (const e of eps) {
    for (const r of e.responses || []) {
      respRows.push([e.method, e.path, r.code, r.contentType, r.schema, r.description]);
    }
  }
  const sheets = [
    { name: "Endpoints", rows: endpointRows },
    { name: "Parameters", rows: paramRows },
    { name: "Responses", rows: respRows },
  ];
  if (spec.schemas?.length) {
    sheets.push({
      name: "Schemas",
      rows: [
        ["Schema", "Field", "Type", "Required", "Example", "Description"],
        ...spec.schemas.map((s) => [s.schema, s.field, s.type, s.required ? "YES" : "NO", String(s.example ?? ""), s.description]),
      ],
    });
  }
  return sheets;
}

export function specToMarkdown(spec, { maxEndpoints = Infinity } = {}) {
  const eps = (spec.endpoints || []).slice(0, maxEndpoints);
  const lines = [
    `# ${spec.title} (v${spec.version})`,
    "",
    `> Format: ${spec.format} | Endpoints: ${eps.length} | Servers: ${spec.servers.join(", ")}`,
    "",
  ];
  if (spec.description) lines.push(spec.description, "");

  if (spec.securitySchemes?.length) {
    lines.push("## Authentication", "", "| Name | Type | Location | Description |", "| --- | --- | --- | --- |");
    for (const s of spec.securitySchemes) {
      lines.push(`| ${s.name} | ${s.type} | ${s.in} | ${s.description.replace(/\|/g, "/")} |`);
    }
    lines.push("");
  }

  lines.push("## Endpoint Summary", "", "| Tag | Method | Path | Summary | Auth |", "| --- | --- | --- | --- | --- |");
  for (const e of eps) {
    lines.push(`| ${e.tag} | **${e.method}** | \`${e.path}\` | ${e.summary.replace(/\|/g, "/")} | ${e.auth} |`);
  }
  lines.push("");

  lines.push("## Endpoint Details", "");
  for (const e of eps) {
    lines.push(`### ${e.method} \`${e.path}\` — ${e.summary}`, "");
    if (e.deprecated) lines.push("> **DEPRECATED**", "");
    if (e.description) lines.push(e.description, "");
    if (e.parameters?.length) {
      lines.push("**Parameters**", "", "| Name | In | Type | Required | Description |", "| --- | --- | --- | --- | --- |");
      for (const p of e.parameters) {
        lines.push(`| \`${p.name}\` | ${p.in} | ${p.type} | ${p.required ? "Yes" : "No"} | ${(p.description || "").replace(/\|/g, "/")} |`);
      }
      lines.push("");
    }
    if (e.requestBody?.example) {
      lines.push(`**Request Body** (\`${e.requestBody.contentType}\`)`, "", "```json", e.requestBody.example, "```", "");
    }
    if (e.responses?.length) {
      lines.push("**Responses**", "", "| Code | Schema | Description |", "| --- | --- | --- |");
      for (const r of e.responses) {
        lines.push(`| ${r.code} | ${r.schema || "-"} | ${(r.description || "").replace(/\|/g, "/")} |`);
      }
      lines.push("");
    }
  }
  return lines.join("\n").trim() + "\n";
}

export function specToDocxConversation(spec, parseMarkdownToBlocks, options = {}) {
  const md = specToMarkdown(spec, options);
  const blocks = parseMarkdownToBlocks(md);
  return {
    title: `${spec.title} API Specification`,
    platform: `${spec.format} · SpecSnap`,
    messages: [{ id: "spec1", role: "assistant", blocks }],
  };
}
