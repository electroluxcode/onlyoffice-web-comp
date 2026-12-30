import { STATIC_RESOURCE } from "../const";

let initializePromise: Promise<void> | null = null;
let initializeApiUrl = "";
const preloadedUrls = new Set<string>();
let preloadCleanupTimer: number | null = null;

type DocsApiWindow = Window & {
  DocsAPI?: unknown;
};

function removePreloadIframes() {
  if (preloadCleanupTimer !== null) {
    window.clearTimeout(preloadCleanupTimer);
    preloadCleanupTimer = null;
  }
  document
    .querySelectorAll<HTMLIFrameElement>("iframe[data-onlyoffice-preload]")
    .forEach((iframe) => {
      iframe.src = "about:blank";
      iframe.remove();
    });
}

function resetLoadedDocsApi(apiUrl: string) {
  if (!initializeApiUrl || initializeApiUrl === apiUrl) {
    return;
  }

  document
    .querySelectorAll<HTMLScriptElement>(
      'script[src*="/web-apps/apps/api/documents/api.js"]',
    )
    .forEach((script) => script.remove());
  preloadedUrls.clear();
  removePreloadIframes();

  try {
    delete (window as DocsApiWindow).DocsAPI;
  } catch {
    (window as DocsApiWindow).DocsAPI = undefined;
  }
}

function preloadEditorFrame() {
  const preloadUrl = STATIC_RESOURCE.onlyoffice.preloadUrl;
  if (
    preloadedUrls.has(preloadUrl) ||
    document.querySelector(
      `iframe[data-onlyoffice-preload="${STATIC_RESOURCE.onlyoffice.preloadHtml}"]`,
    )
  ) {
    return;
  }

  preloadedUrls.add(preloadUrl);
  const iframe = document.createElement("iframe");
  iframe.src = preloadUrl;
  iframe.dataset.onlyofficePreload = STATIC_RESOURCE.onlyoffice.preloadHtml;
  iframe.className = "w-0 h-0 hidden absolute -z-10";

  let cleaned = false;
  let fallbackTimer: number | null = null;
  const cleanup = () => {
    if (cleaned) {
      return;
    }
    cleaned = true;
    if (fallbackTimer !== null) {
      window.clearTimeout(fallbackTimer);
      fallbackTimer = null;
    }
    if (preloadCleanupTimer !== null) {
      window.clearTimeout(preloadCleanupTimer);
      preloadCleanupTimer = null;
    }
    iframe.src = "about:blank";
    iframe.remove();
  };

  iframe.addEventListener(
    "load",
    () => {
      if (preloadCleanupTimer !== null) {
        window.clearTimeout(preloadCleanupTimer);
      }
      preloadCleanupTimer = window.setTimeout(cleanup, 2_000);
    },
    { once: true },
  );
  fallbackTimer = window.setTimeout(cleanup, 10_000);

  document.body.appendChild(iframe);
}

export async function initializeOnlyOffice() {
  if (typeof window === "undefined") return;

  const apiUrl = STATIC_RESOURCE.onlyoffice.apiUrl;

  if (initializePromise && initializeApiUrl === apiUrl) {
    return initializePromise;
  }

  if (initializePromise && initializeApiUrl !== apiUrl) {
    initializePromise = null;
  }
  resetLoadedDocsApi(apiUrl);
  initializeApiUrl = apiUrl;

  initializePromise = new Promise<void>((resolve, reject) => {
    preloadEditorFrame();

    if (window.DocsAPI?.DocEditor) {
      resolve();
      return;
    }

    let script = document.querySelector<HTMLScriptElement>(
      `script[src="${apiUrl}"]`,
    );

    if (!script) {
      script = document.createElement("script");
      script.src = apiUrl;
      document.head.appendChild(script);
    }

    script.addEventListener("load", () => resolve(), { once: true });
    script.addEventListener(
      "error",
      () => {
        initializePromise = null;
        reject(new Error("Failed to load OnlyOffice DocsAPI script"));
      },
      { once: true },
    );
  });

  return initializePromise;
}
