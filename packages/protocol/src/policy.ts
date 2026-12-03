/** Policy Engine 决策结构。 */

import type { RiskLevel } from "./editplan.js";

export interface PolicyDecision {
  allow: boolean;
  requiresConfirmation: boolean;
  riskLevel: RiskLevel;
  reason: string;
  /** 决策码，便于测试与日志。 */
  code: PolicyCode;
  allowedScope: {
    nodeIds?: string[];
    pageRange?: [number, number];
    maxOperations?: number;
  };
}

export type PolicyCode =
  | "Allow"
  | "AllowWithConfirmation"
  | "DenyReadOnly"
  | "DenyDocumentMismatch"
  | "DenyProtectedRegion"
  | "DenyUnauthorizedTool"
  | "DenyOutOfScope"
  | "DenyRiskCeiling"
  | "DenyBudgetExceeded"
  | "DenyStalePlan"
  | "DenySchemaInvalid";

/**
 * 需要用户**单独确认**的高风险工具。
 *
 * 这份清单必须与真实工具集一致：
 * 之前它包含 replace_all / apply_style_bulk / modify_references / modify_toc /
 * insert_field / accept_all_revisions——**这六个工具从未被实现**。
 * 结果是一份看起来有七条保护、实际只有一条生效的清单，
 * 而且未来真有人加一个叫 replace_all 的中风险工具时，它会"自动获得保护"，
 * 让维护者误以为有人审过。
 *
 * 现在只列真实工具，并由 packages/tools 的测试保证两边不漂移：
 * - 清单里的每个名字都必须是真实工具；
 * - 每个 riskLevel="high" 的工具都必须在清单里。
 */
export const HIGH_RISK_TOOLS: readonly string[] = ["delete_range"];

export function isHighRiskTool(tool: string): boolean {
  return HIGH_RISK_TOOLS.includes(tool);
}
