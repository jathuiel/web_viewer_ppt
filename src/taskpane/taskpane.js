import { SETTINGS_KEY, normalizeHttpsUrl } from "../shared/urlPolicy.js";

const els = {
  urlInput: document.getElementById("urlInput"),
  previewBtn: document.getElementById("previewBtn"),
  refreshBtn: document.getElementById("refreshBtn"),
  message: document.getElementById("message"),
  loading: document.getElementById("loading"),
  previewFrame: document.getElementById("previewFrame"),
};

const humanizeValidationError = (reason) => {
  if (reason === "Only HTTPS URLs are allowed.") {
    return "Apenas URLs HTTPS são permitidas por segurança.";
  }
  if (reason.startsWith("Domain not allowed:")) {
    return `Domínio não permitido pela política corporativa: ${reason.split(":")[1].trim()}`;
  }
  return "Informe uma URL válida. Exemplo: https://contoso.com";
};

const setMessage = (text, isError = false) => {
  els.message.textContent = text;
  els.message.classList.toggle("error", isError);
};

const renderPreview = (url) => {
  els.loading.hidden = false;
  els.previewFrame.src = url;
};

const saveUrlToDocument = (url) =>
  new Promise((resolve, reject) => {
    Office.context.document.settings.set(SETTINGS_KEY, url);
    Office.context.document.settings.saveAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve();
        return;
      }
      reject(result.error?.message || "Falha ao salvar configuração no documento.");
    });
  });

const loadSavedUrl = () => {
  const saved = Office.context.document.settings.get(SETTINGS_KEY);
  if (!saved) {
    return;
  }
  els.urlInput.value = saved;
  renderPreview(saved);
  setMessage("URL recuperada do documento.");
};

const onPreview = async () => {
  const candidate = els.urlInput.value.trim();
  const validation = normalizeHttpsUrl(candidate);

  if (!validation.ok) {
    setMessage(humanizeValidationError(validation.reason), true);
    return;
  }

  try {
    await saveUrlToDocument(validation.url);
    renderPreview(validation.url);
    setMessage("URL salva e sincronizada com o content add-in.");
  } catch (error) {
    setMessage(String(error), true);
  }
};

const onRefresh = () => {
  const current = els.previewFrame.src;
  if (!current) {
    setMessage("Defina uma URL antes de atualizar.", true);
    return;
  }
  els.loading.hidden = false;
  els.previewFrame.src = "about:blank";
  setTimeout(() => {
    els.previewFrame.src = current;
  }, 150);
};

Office.onReady((info) => {
  if (info.host !== Office.HostType.PowerPoint) {
    setMessage("Este add-in funciona apenas no PowerPoint.", true);
    return;
  }

  els.previewFrame.addEventListener("load", () => {
    els.loading.hidden = true;
    setMessage("Pré-visualização carregada. Se a página estiver vazia, o site pode bloquear iframe (X-Frame-Options/CSP).", false);
  });

  els.previewBtn.addEventListener("click", onPreview);
  els.refreshBtn.addEventListener("click", onRefresh);
  loadSavedUrl();
});
