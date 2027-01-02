/**
 * SpecSnap — Zero-Server Freemium Quota & Creem.io Keyless License Manager
 * - Free forever: Unlimited Markdown API spec + up to 8 endpoints per .docx / .xlsx export (2 exports/day)
 * - Pro Lifetime: Unlocked by our live All-Access Pro Bundle ($14.90, $11.92 w/ NEWYEAR27 — prod_7CgK5zqZ88SZP57m7xjuJk)
 *   which covers SlideSnap, TableSnap, Chat2Office AND SpecSnap across Web, VS Code, Edge & Firefox!
 */

export const FREE_DAILY_LIMIT = 2;
export const FREE_ENDPOINT_LIMIT = 8;

export const STORE_CONFIG = {
  provider: "creem",
  creemProductId: "prod_7CgK5zqZ88SZP57m7xjuJk",
  checkoutUrl: "https://www.creem.io/product/prod_7CgK5zqZ88SZP57m7xjuJk",
  creemActivateEndpoint: "https://api.creem.io/v1/client/licenses/activate",
};

export function todayKey(now = new Date()) {
  return now.toISOString().slice(0, 10);
}

export function canExportOffice(state = {}, now = new Date()) {
  if (state.isPro) {
    return { allowed: true, remaining: Infinity, endpointLimit: Infinity, isPro: true };
  }
  const today = todayKey(now);
  const used = state.lastExportDate === today ? Number(state.usedToday || 0) : 0;
  const remaining = Math.max(0, FREE_DAILY_LIMIT - used);
  return { allowed: remaining > 0, remaining, used, endpointLimit: FREE_ENDPOINT_LIMIT, isPro: false };
}

export function recordExportUsage(state = {}, now = new Date()) {
  const today = todayKey(now);
  const used = state.lastExportDate === today ? Number(state.usedToday || 0) : 0;
  return {
    ...state,
    lastExportDate: today,
    usedToday: used + 1,
  };
}

export async function activateLicenseKey(licenseKey, fetchImpl = fetch, instanceName = "SpecSnap Browser") {
  const cleanKey = String(licenseKey || "").trim();
  if (cleanKey.length < 8) {
    return { ok: false, error: "Please enter a valid license key." };
  }
  try {
    const res = await fetchImpl(STORE_CONFIG.creemActivateEndpoint, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ key: cleanKey, instance_name: instanceName }),
    });
    const data = await res.json().catch(() => ({}));
    if (res.ok && (data.status === "active" || data.activated === true || data.id)) {
      return {
        ok: true,
        isPro: true,
        licenseKey: cleanKey,
        instanceId: data.instance?.id || data.id || "",
        activatedAt: new Date().toISOString(),
      };
    }
    const errMsg = Array.isArray(data.message)
      ? data.message.join("; ")
      : (data.message || data.error || `Invalid license key (HTTP ${res.status})`);
    return { ok: false, error: errMsg };
  } catch (err) {
    return { ok: false, error: `Network error: ${err.message}` };
  }
}
