import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import {
  getAuditSnapshot,
  installNetworkInterceptor,
  resetAuditTelemetry,
} from './privacyAudit';

describe('privacyAudit offline enforcement', () => {
  let uninstall: () => void;

  beforeEach(() => {
    resetAuditTelemetry();
    uninstall = installNetworkInterceptor({ strict: true });
  });

  afterEach(() => {
    uninstall();
  });

  it('blocks outgoing HTTP/HTTPS fetch requests in strict mode', async () => {
    await expect(fetch('https://example.com/api/upload')).rejects.toThrow(
      /Blocked outgoing fetch/,
    );
    const snapshot = getAuditSnapshot();
    expect(snapshot.blockedRequests).toHaveLength(1);
    expect(snapshot.activeNetworkRequests).toBe(0);
    expect(snapshot.isOfflineVerified).toBe(false);
  });

  it('allows in-memory Uint8Array buffer processing with zero network calls', () => {
    const mockPdfBuffer = new Uint8Array([0x25, 0x50, 0x44, 0x46]); // %PDF
    const processed = new Uint8Array(mockPdfBuffer.length);
    processed.set(mockPdfBuffer);

    expect(processed[0]).toBe(0x25);
    const snapshot = getAuditSnapshot();
    expect(snapshot.activeNetworkRequests).toBe(0);
    expect(snapshot.blockedRequests).toHaveLength(0);
    expect(snapshot.isOfflineVerified).toBe(true);
  });
});
