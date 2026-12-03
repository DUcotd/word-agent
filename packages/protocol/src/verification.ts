/** 多层验证结果。 */

export type VerificationLevel = "content" | "structure" | "object" | "format" | "ooxml" | "layout" | "policy";

export interface VerificationCheck {
  name: string;
  expected: unknown;
  actual: unknown;
  passed: boolean;
  detail?: string;
}

export interface VerificationResult {
  passed: boolean;
  level: VerificationLevel;
  checks: VerificationCheck[];
  warnings: string[];
  rollbackRecommended: boolean;
}

export function verificationPassed(level: VerificationLevel, checks: VerificationCheck[], warnings: string[] = []): VerificationResult {
  return { passed: checks.every((c) => c.passed), level, checks, warnings, rollbackRecommended: false };
}

export function mergeVerifications(results: VerificationResult[]): VerificationResult {
  if (results.length === 0) {
    return { passed: true, level: "content", checks: [], warnings: [], rollbackRecommended: false };
  }
  const failed = results.filter((r) => !r.passed);
  return {
    passed: failed.length === 0,
    level: results[0]!.level,
    checks: results.flatMap((r) => r.checks),
    warnings: results.flatMap((r) => r.warnings),
    rollbackRecommended: results.some((r) => r.rollbackRecommended),
  };
}
