export interface BlockedRequestLog {
  url: string;
  method: string;
  timestamp: number;
  transport: 'fetch' | 'xhr';
}

export interface PrivacyAuditSnapshot {
  activeNetworkRequests: number;
  blockedRequests: BlockedRequestLog[];
  processingMode: string;
  fileStorage: string;
  interceptorInstalled: boolean;
  isOfflineVerified: boolean;
}

type AuditListener = (snapshot: PrivacyAuditSnapshot) => void;

const listeners = new Set<AuditListener>();
let interceptorInstalled = false;
let activeNetworkRequests = 0;
const blockedRequests: BlockedRequestLog[] = [];

const isExternalHttpUrl = (url: string): boolean => {
  const normalized = url.trim().toLowerCase();
  return normalized.startsWith('http://') || normalized.startsWith('https://');
};

const emitSnapshot = (): void => {
  const snapshot = getAuditSnapshot();
  listeners.forEach((listener) => listener(snapshot));
};

export function getAuditSnapshot(): PrivacyAuditSnapshot {
  return {
    activeNetworkRequests,
    blockedRequests: [...blockedRequests],
    processingMode: 'Local WASM / WebWorker (pdf-lib, pdfjs-dist, tesseract.js)',
    fileStorage: 'Local App Sandbox / Scoped Storage via @capacitor/filesystem',
    interceptorInstalled,
    isOfflineVerified: activeNetworkRequests === 0 && blockedRequests.length === 0,
  };
}

export function subscribeAudit(listener: AuditListener): () => void {
  listeners.add(listener);
  listener(getAuditSnapshot());
  return () => {
    listeners.delete(listener);
  };
}

export interface InterceptorOptions {
  strict?: boolean;
}

/**
 * Wraps window.fetch and XMLHttpRequest in dev/debug mode to block and record
 * any outgoing HTTP/HTTPS requests, enforcing 100% offline on-device processing.
 */
export function installNetworkInterceptor(options: InterceptorOptions = {}): () => void {
  const { strict = true } = options;

  if (typeof window === 'undefined' || interceptorInstalled) {
    return () => {};
  }

  const originalFetch = window.fetch.bind(window);
  const originalXhrOpen = XMLHttpRequest.prototype.open;

  window.fetch = async (input: RequestInfo | URL, init?: RequestInit): Promise<Response> => {
    const url = typeof input === 'string' ? input : input instanceof URL ? input.toString() : input.url;
    const method = init?.method ?? (input instanceof Request ? input.method : 'GET');

    if (isExternalHttpUrl(url)) {
      blockedRequests.push({
        url,
        method: method.toUpperCase(),
        timestamp: Date.now(),
        transport: 'fetch',
      });
      emitSnapshot();

      if (strict) {
        throw new Error(`[PrivacyAudit] Blocked outgoing fetch to "${url}". DocFlow operates 100% offline.`);
      }
    }

    activeNetworkRequests += 1;
    emitSnapshot();
    try {
      return await originalFetch(input, init);
    } finally {
      activeNetworkRequests = Math.max(0, activeNetworkRequests - 1);
      emitSnapshot();
    }
  };

  XMLHttpRequest.prototype.open = function (
    method: string,
    url: string | URL,
    async: boolean = true,
    username?: string | null,
    password?: string | null,
  ): void {
    const urlStr = typeof url === 'string' ? url : url.toString();
    if (isExternalHttpUrl(urlStr)) {
      blockedRequests.push({
        url: urlStr,
        method: method.toUpperCase(),
        timestamp: Date.now(),
        transport: 'xhr',
      });
      emitSnapshot();

      if (strict) {
        throw new Error(`[PrivacyAudit] Blocked outgoing XHR to "${urlStr}". DocFlow operates 100% offline.`);
      }
    }

    return originalXhrOpen.call(this, method, url, async, username ?? null, password ?? null);
  };

  interceptorInstalled = true;
  emitSnapshot();

  return () => {
    window.fetch = originalFetch;
    XMLHttpRequest.prototype.open = originalXhrOpen;
    interceptorInstalled = false;
    emitSnapshot();
  };
}

export function resetAuditTelemetry(): void {
  activeNetworkRequests = 0;
  blockedRequests.length = 0;
  emitSnapshot();
}
