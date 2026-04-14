import { SETTINGS_KEY, normalizeHttpsUrl } from "../shared/urlPolicy.js";

const POLLING_INTERVAL_MS = 3000;
const EMBED_TIMEOUT_MS = 10000;

const statusEl = document.getElementById("status");
const frameEl = document.getElementById("slideFrame");
const fallbackEl = document.getElementById("fallback");
const refreshBtn = document.getElementById("refreshBtn");

let currentUrl = "";
let embedTimeoutId = null;

const setStatus = (text) => {
  statusEl.textContent = text;
};

const clearEmbedTimer = () => {
  if (embedTimeoutId) {
    window.clearTimeout(embedTimeoutId);
    embedTimeoutId = null;
  }
};

const showEmbedBlockedFallback = () => {
  fallbackEl.hidden = false;
  setStatus("Não foi possível embutir o website neste slide. Verifique X-Frame-Options/CSP do domínio.");
};

const renderUrl = (url) => {
  currentUrl = url;
  fallbackEl.hidden = true;
  setStatus("Carregando conteúdo ao vivo...");
  clearEmbedTimer();
  embedTimeoutId = window.setTimeout(showEmbedBlockedFallback, EMBED_TIMEOUT_MS);
  frameEl.src = url;
};

const loadFromSettings = () => {
  const raw = Office.context.document.settings.get(SETTINGS_KEY);
  const validation = normalizeHttpsUrl(raw || "");

  if (!validation.ok) {
    setStatus("Defina uma URL HTTPS válida no task pane para iniciar.");
    frameEl.src = "about:blank";
    return;
  }

  if (validation.url !== currentUrl) {
    renderUrl(validation.url);
  }
};

const hardRefresh = () => {
  if (!currentUrl) {
    return;
  }

  frameEl.src = "about:blank";
  setTimeout(() => {
    renderUrl(currentUrl);
  }, 120);
};

Office.onReady((info) => {
  if (info.host !== Office.HostType.PowerPoint) {
    setStatus("Este add-in foi projetado para PowerPoint.");
    return;
  }

  frameEl.addEventListener("load", () => {
    clearEmbedTimer();
    setStatus("Conteúdo carregado. Se estiver vazio, o domínio pode bloquear iframe (X-Frame-Options/CSP).");
  });

  frameEl.addEventListener("error", () => {
    clearEmbedTimer();
    showEmbedBlockedFallback();
  });

  refreshBtn.addEventListener("click", hardRefresh);

  loadFromSettings();
  window.setInterval(loadFromSettings, POLLING_INTERVAL_MS);
});
