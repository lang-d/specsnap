import { parseApiSpec, specToSheets, specToMarkdown, specToDocxConversation } from "./api_spec_parser.js";
import { buildXlsxBytes } from "./xlsx_builder.js";
import { parseMarkdownToBlocks } from "./parsers.js";
import { buildDocxBytes } from "./docx_builder.js";
import { STORE_CONFIG, FREE_DAILY_LIMIT, FREE_ENDPOINT_LIMIT, canExportOffice, recordExportUsage, activateLicenseKey } from "./license.js";

const KEY = "specsnap_web_state_v1";
const SAMPLES = {
  openapi: JSON.stringify({
    openapi: "3.0.3",
    info: { title: "Enterprise Orders API", version: "2.1.0", description: "Order lifecycle, invoicing & shipment tracking API." },
    servers: [{ url: "https://api.example.com/v2" }],
    components: {
      securitySchemes: { bearerAuth: { type: "http", scheme: "bearer", description: "JWT Bearer Token" } },
      schemas: {
        Order: {
          type: "object",
          required: ["orderId", "sku", "amount"],
          properties: {
            orderId: { type: "string", example: "123456789012345678" },
            sku: { type: "string", example: "004819" },
            amount: { type: "number", example: 149.9 },
          },
        },
      },
    },
    paths: {
      "/orders": {
        get: { tags: ["Orders"], summary: "List orders", security: [{ bearerAuth: [] }], parameters: [{ name: "status", in: "query", schema: { type: "string" }, description: "Filter by status" }], responses: { "200": { description: "Paginated orders" }, "401": { description: "Unauthorized" } } },
        post: { tags: ["Orders"], summary: "Create order", security: [{ bearerAuth: [] }], parameters: [{ name: "Idempotency-Key", in: "header", required: true, schema: { type: "string" } }], requestBody: { required: true, content: { "application/json": { schema: { $ref: "#/components/schemas/Order" } } } }, responses: { "201": { description: "Order created", content: { "application/json": { schema: { $ref: "#/components/schemas/Order" } } } } } },
      },
      "/orders/{orderId}": {
        get: { tags: ["Orders"], summary: "Get order details", security: [{ bearerAuth: [] }], parameters: [{ name: "orderId", in: "path", required: true, schema: { type: "string" } }], responses: { "200": { description: "Order found" }, "404": { description: "Not found" } } },
      },
    },
  }, null, 2),
  yaml: `openapi: 3.0.3
info:
  title: Inventory Sync API
  version: "1.4.0"
servers:
  - url: https://inventory.example.com/api
paths:
  /skus:
    get:
      tags: [Inventory]
      summary: List warehouse SKUs
      parameters:
        - name: warehouse
          in: query
          required: false
          description: Filter by hub code
      responses:
        "200":
          description: SKU inventory list
  /skus/{code}:
    patch:
      tags: [Inventory]
      summary: Adjust stock quantity
      responses:
        "200":
          description: Stock updated`,
  postman: JSON.stringify({
    info: { name: "CRM Integration Collection", version: "1.0.0", schema: "https://schema.getpostman.com/json/collection/v2.1.0/collection.json" },
    item: [
      {
        name: "Customers",
        item: [
          { name: "Create Customer", request: { method: "POST", header: [{ key: "Authorization", value: "Bearer {{token}}" }], url: { raw: "https://crm.example.com/v1/customers" }, body: { mode: "raw", raw: "{\n  \"name\": \"Acme Corp\",\n  \"tier\": \"enterprise\"\n}" } }, response: [{ name: "Created", code: 201 }] },
          { name: "Get Customer", request: { method: "GET", url: { raw: "https://crm.example.com/v1/customers/42?expand=orders", query: [{ key: "expand", value: "orders" }] } }, response: [{ name: "OK", code: 200 }] },
        ],
      },
    ],
  }, null, 2),
};

let state = loadState();
let parsed = null;
const $ = (id) => document.getElementById(id);

function loadState() {
  try { return { isPro: false, lastExportDate: "", usedToday: 0, licenseKey: "", ...JSON.parse(localStorage.getItem(KEY) || "{}") }; }
  catch { return { isPro: false, lastExportDate: "", usedToday: 0, licenseKey: "" }; }
}
function saveState(next) {
  state = next;
  try { localStorage.setItem(KEY, JSON.stringify(state)); } catch { /* ignore */ }
  renderQuota();
}
function toast(msg, err = false) {
  const el = $("appToast");
  el.textContent = msg;
  el.className = err ? "toast err" : "toast";
  el.hidden = false;
  clearTimeout(toast._t);
  toast._t = setTimeout(() => { el.hidden = true; }, 4500);
}
function renderQuota() {
  const q = canExportOffice(state);
  const b = $("quotaBadge");
  if (q.isPro) {
    b.textContent = "PRO ACTIVE · Unlimited Endpoints & Exports";
    b.className = "quota-pill pro";
  } else {
    b.textContent = `Free today: ${q.remaining}/${FREE_DAILY_LIMIT} exports (max ${FREE_ENDPOINT_LIMIT} endpoints) · Unlimited .md`;
    b.className = "quota-pill";
  }
  if (state.isPro && state.licenseKey) $("licenseStatus").textContent = `Pro active: ${state.licenseKey.slice(0, 8)}…`;
}
function refresh() {
  const list = $("endpointList");
  list.replaceChildren();
  try {
    parsed = parseApiSpec($("specInput").value);
    $("specMeta").textContent = `${parsed.format} · ${parsed.title} v${parsed.version} · ${parsed.endpoints.length} endpoints · ${parsed.schemas.length} schema fields`;
    parsed.endpoints.forEach((e) => {
      const row = document.createElement("div");
      row.className = "ep-row";
      const m = document.createElement("span");
      m.className = `m-badge m-${e.method.toLowerCase()}`;
      m.textContent = e.method;
      const p = document.createElement("code");
      p.textContent = e.path;
      const s = document.createElement("span");
      s.className = "ep-sum";
      s.textContent = e.summary;
      row.append(m, p, s);
      list.appendChild(row);
    });
  } catch (err) {
    parsed = null;
    $("specMeta").textContent = `Parse error: ${err.message}`;
  }
}
function dl(data, name, mime) {
  const url = URL.createObjectURL(new Blob([data], { type: mime }));
  const a = document.createElement("a");
  a.href = url; a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}
function safeName(s) {
  return String(s || "api_spec").replace(/[\\/:*?"<>|]+/g, "_").replace(/\s+/g, "_").slice(0, 56) || "api_spec";
}

function init() {
  $("specInput").value = SAMPLES.openapi;
  renderQuota();
  refresh();

  document.querySelectorAll("[data-sample]").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll("[data-sample]").forEach((b) => b.classList.toggle("active", b === btn));
      $("specInput").value = SAMPLES[btn.dataset.sample];
      refresh();
    });
  });
  $("fileInput").addEventListener("change", async (e) => {
    const f = e.target.files?.[0];
    if (!f) return;
    $("specInput").value = await f.text();
    refresh();
    toast(`Loaded ${f.name}`);
  });
  let t;
  $("specInput").addEventListener("input", () => { clearTimeout(t); t = setTimeout(refresh, 180); });

  $("btnDocx").addEventListener("click", () => {
    if (!parsed) { toast("Fix spec syntax first.", true); return; }
    const q = canExportOffice(state);
    if (!q.allowed) { $("unlockDetails").open = true; toast("Daily free limit reached. Unlock Pro Bundle ($14.90, $11.92 w/ NEWYEAR27)!", true); return; }
    let tpl = $("tplSelect").value;
    if (tpl !== "academic" && !state.isPro) { tpl = "academic"; $("tplSelect").value = "academic"; $("unlockDetails").open = true; }
    const lim = state.isPro ? Infinity : FREE_ENDPOINT_LIMIT;
    const conv = specToDocxConversation(parsed, parseMarkdownToBlocks, { maxEndpoints: lim });
    dl(buildDocxBytes(conv, { template: tpl, includePrompts: false }), `${safeName(parsed.title)}_API_Spec.docx`, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    if (!state.isPro) saveState(recordExportUsage(state));
    toast(`Downloaded editable Word API Spec (.docx) — ${Math.min(parsed.endpoints.length, lim)}/${parsed.endpoints.length} endpoints!`);
  });
  $("btnXlsx").addEventListener("click", () => {
    if (!parsed) { toast("Fix spec syntax first.", true); return; }
    const q = canExportOffice(state);
    if (!q.allowed) { $("unlockDetails").open = true; toast("Daily free limit reached. Unlock Pro Bundle ($14.90, $11.92 w/ NEWYEAR27)!", true); return; }
    const lim = state.isPro ? Infinity : FREE_ENDPOINT_LIMIT;
    const sheets = specToSheets(parsed, { maxEndpoints: lim });
    dl(buildXlsxBytes(sheets, { preserveLeadingZeros: true, parseNumbers: true, freezeHeader: true }), `${safeName(parsed.title)}_API_Matrix.xlsx`, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    if (!state.isPro) saveState(recordExportUsage(state));
    toast(`Downloaded ${sheets.length}-sheet Excel API Matrix (.xlsx)!`);
  });
  $("btnMd").addEventListener("click", () => {
    if (!parsed) { toast("Fix spec syntax first.", true); return; }
    dl(specToMarkdown(parsed), `${safeName(parsed.title)}_API_Spec.md`, "text/markdown;charset=utf-8");
    toast("Downloaded Markdown API Spec (.md).");
  });
  $("activateBtn").addEventListener("click", async () => {
    $("licenseStatus").textContent = "Verifying with Creem…";
    const res = await activateLicenseKey($("licenseInput").value.trim(), fetch, "SpecSnap Web");
    if (res.ok) {
      saveState({ ...state, isPro: true, licenseKey: res.licenseKey, instanceId: res.instanceId });
      $("licenseStatus").textContent = "Pro activated! Unlimited endpoints & exports unlocked.";
      toast("SpecSnap Pro unlocked!");
    } else {
      $("licenseStatus").textContent = res.error;
      toast(res.error, true);
    }
  });
  ["buyBtn", "buyBtnPricing"].forEach((id) => { const el = $(id); if (el) el.href = STORE_CONFIG.checkoutUrl; });
}

init();

if (document.documentElement.lang === "zh-CN") {
  const m = {
    btnDocx: "下载 Word 接口文档 (.docx)",
    btnXlsx: "下载 4 表 Excel 矩阵 (.xlsx)",
    btnMd: "Markdown (.md)",
    buyBtn: "解锁六合一套装 Pro — $14.90",
    activateBtn: "激活密钥",
  };
  for (const [id, txt] of Object.entries(m)) { const el = document.getElementById(id); if (el) el.textContent = txt; }
  const li = document.getElementById("licenseInput"); if (li) li.placeholder = "粘贴 Creem.io 全家桶激活码…";
  const sm = document.querySelector("#unlockDetails summary"); if (sm) sm.textContent = "已有 AgentPulse 全家桶激活码？点击此处直接激活";
  const qb = document.getElementById("quotaBadge"); if (qb && !qb.classList.contains("pro")) qb.textContent = qb.textContent.replace("Free today:", "今日免费额度:").replace("exports (max", "次 Office 导出（≤").replace("endpoints) · Unlimited .md", "个接口）· Markdown 无限");
}
