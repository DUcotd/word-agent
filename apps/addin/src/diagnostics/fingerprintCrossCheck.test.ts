import { describe, expect, it } from "vitest";
import { compareDocumentFingerprints } from "./probes.js";

const FP = `doc-fp-v1:${"a".repeat(64)}`;
const OTHER = `doc-fp-v1:${"b".repeat(64)}`;

describe("compareDocumentFingerprints", () => {
  it("会话指纹还是占位值时如实报未验证，不冒充一致", () => {
    for (const placeholder of ["", "doc-fp-v1:pending", "doc-fp-v1:unavailable"]) {
      const result = compareDocumentFingerprints({
        sessionFingerprint: placeholder,
        bridgeReachable: true,
        bridgeSessions: [{ documentId: "d_1", fingerprint: placeholder || FP }],
      });
      expect(result.status, placeholder).toBe("unverified");
      expect(result.errorCode).toBeUndefined();
    }
  });

  it("Bridge 不可达时明确报不可用，而不是未验证或一致", () => {
    const result = compareDocumentFingerprints({ sessionFingerprint: FP, bridgeReachable: false, bridgeSessions: [] });
    expect(result.status).toBe("unavailable");
    expect(result.errorCode).toBe("ComBridgeUnavailable");
  });

  it("Bridge 可达但没有会话时说明原因", () => {
    const result = compareDocumentFingerprints({ sessionFingerprint: FP, bridgeReachable: true, bridgeSessions: [] });
    expect(result.status).toBe("unavailable");
    expect(result.errorCode).toBe("NoBridgeSessions");
  });

  it("Bridge 会话中任一条与任务窗格指纹完全相等才算一致，并回显双方值", () => {
    const result = compareDocumentFingerprints({
      sessionFingerprint: FP,
      bridgeReachable: true,
      bridgeSessions: [
        { documentId: "d_other", fingerprint: OTHER },
        { documentId: "d_target", fingerprint: FP },
      ],
    });
    expect(result.status).toBe("available");
    expect(result.detail).toContain("一致");
    expect(result.detail).toContain(FP);
    expect(result.detail).toContain("d_target");
  });

  it("两边指纹不同必须报不一致并列出双方实际取值，便于排查", () => {
    const result = compareDocumentFingerprints({
      sessionFingerprint: FP,
      bridgeReachable: true,
      bridgeSessions: [{ documentId: "d_1", fingerprint: OTHER }],
    });
    expect(result.status).toBe("unavailable");
    expect(result.errorCode).toBe("FingerprintMismatch");
    expect(result.detail).toContain(FP);
    expect(result.detail).toContain(OTHER);
  });

  it("不是精确相等就不算匹配（前后缀/大小写差异都不能放行）", () => {
    for (const near of [`${FP} `, FP.toUpperCase(), FP.slice(0, -1), `${FP}0`]) {
      const result = compareDocumentFingerprints({
        sessionFingerprint: FP,
        bridgeReachable: true,
        bridgeSessions: [{ documentId: "d_1", fingerprint: near }],
      });
      expect(result.status, near).toBe("unavailable");
      expect(result.errorCode).toBe("FingerprintMismatch");
    }
  });
});
