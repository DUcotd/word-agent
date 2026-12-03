/**
 * 能力/权限策略：把 Skill 声明的权限与工具实际需要的权限做交叉校验。
 *
 * 为什么单独抽一个函数而不是塞进 SkillRegistry.authorize：
 * Policy Engine 需要对**非 Skill 来源**的调用（例如用户在 Agent 模式下手动
 * 指定的工具）做同样的判定，而它手里只有 manifest，没有注册表。
 * 这里用 protocol 的 PolicyDecision 形状返回，方便直接并入引擎的九条判定链。
 */
import type { PolicyCode, PolicyDecision } from "@word-agent/protocol";
import { requiredPermissionsForTool } from "../skills/registry.js";
import type { SkillManifest, SkillPermission } from "../skills/types.js";

export interface SkillToolPolicyRequest {
  manifest: SkillManifest;
  toolName: string;
  /** 用户是否已经对某个 imported Skill 显式授权（缺省 false）。 */
  explicitlyGranted?: boolean;
}

/**
 * 判定一次"Skill 调用某工具"是否允许。
 *
 * 判定顺序（失败关闭）：
 * 1) imported 且未显式授权 → 拒绝（即使 manifest 里写了权限）；
 * 2) 工具不在 allowedTools → 拒绝；
 * 3) 工具所需权限未被声明 → 拒绝。
 */
export function evaluateSkillToolPolicy(req: SkillToolPolicyRequest): PolicyDecision {
  const deny = (code: PolicyCode, reason: string): PolicyDecision => ({
    allow: false,
    requiresConfirmation: false,
    riskLevel: "low",
    reason,
    code,
    allowedScope: {},
  });

  if (req.manifest.source === "imported" && req.explicitlyGranted !== true) {
    return deny("DenyUnauthorizedTool", "imported Skill \"" + req.manifest.name + "\" 未经用户显式授权");
  }
  if (!req.manifest.allowedTools.includes(req.toolName)) {
    return deny("DenyUnauthorizedTool", "工具 \"" + req.toolName + "\" 不在 Skill \"" + req.manifest.name + "\" 的 allowedTools 中");
  }
  const declared = new Set<SkillPermission>(req.manifest.permissions);
  const missing = requiredPermissionsForTool(req.toolName).filter((p) => !declared.has(p));
  if (missing.length > 0) {
    return deny("DenyUnauthorizedTool", "Skill \"" + req.manifest.name + "\" 缺少权限: " + missing.join(", "));
  }

  return {
    allow: true,
    requiresConfirmation: false,
    riskLevel: "low",
    reason: "在 Skill 授权范围内",
    code: "Allow",
    allowedScope: {},
  };
}
