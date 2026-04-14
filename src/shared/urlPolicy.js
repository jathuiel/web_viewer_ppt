export const SETTINGS_KEY = "liveWebViewer.url";

// Empty array means: allow any HTTPS domain.
export const ALLOWED_DOMAINS = [];

export function normalizeHttpsUrl(rawUrl) {
  try {
    const parsed = new URL(rawUrl);
    if (parsed.protocol !== "https:") {
      return { ok: false, reason: "Only HTTPS URLs are allowed." };
    }

    if (ALLOWED_DOMAINS.length > 0 && !ALLOWED_DOMAINS.includes(parsed.hostname)) {
      return { ok: false, reason: `Domain not allowed: ${parsed.hostname}` };
    }

    return { ok: true, url: parsed.toString() };
  } catch {
    return { ok: false, reason: "Please enter a valid URL (example: https://contoso.com)." };
  }
}
