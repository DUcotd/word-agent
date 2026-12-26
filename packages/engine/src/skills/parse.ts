/**
 * Skill Markdown 解析（YAML frontmatter + Markdown 正文）。
 *
 * 为什么自己写一个 YAML 子集解析器而不是引入 yaml 包：
 * Skill 文件只需要「标量 + 字符串列表」两种形态，引入完整 YAML 会带来
 * 锚点/引用/多文档等用不到的攻击面（YAML 反序列化本身是历史上的漏洞高发区）。
 * 代价是必须把"不支持"的情形明确报错，而不是猜。
 */
import {
  SKILL_PERMISSIONS,
  type SkillManifest,
  type SkillPermission,
  type SkillSource,
  type SkillValidation,
} from "./types.js";

/** frontmatter 里允许出现的键。未知键报错：拼错的 allowedTool 会静默变成"无工具"。 */
const KNOWN_KEYS = new Set(["name", "description", "version", "allowedtools", "permissions"]);

/** Skill 名会被当作注册表键与日志键，限制为 ASCII 以免编码歧义。 */
const NAME_PATTERN = /^[A-Za-z][A-Za-z0-9_.-]*$/;

/** 语义化版本，允许预发布后缀。 */
const SEMVER = /^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$/;

/** 解析出的 frontmatter 值：标量或字符串列表。 */
type FrontmatterValue = string | string[];

/**
 * 把 `---` 之间的文本解析成键值对。
 *
 * 只支持三种写法，其余一律报错：
 *   key: value
 *   key:
 *     - item
 *   key: [a, b]
 */
function parseFrontmatterBlock(block: string, errors: string[]): Map<string, FrontmatterValue> {
  const map = new Map<string, FrontmatterValue>();
  const lines = block.split("\n");
  let listKey: string | null = null;

  const stripComment = (value: string): string => {
    // 只有行首或空格后的 # 才算注释；URL 里的 # 必须保留。
    const idx = value.search(/(^|\s)#/);
    return idx === -1 ? value : value.slice(0, idx);
  };

  const unquote = (value: string): string => {
    const trimmed = value.trim();
    if (trimmed.length >= 2) {
      const first = trimmed[0];
      const last = trimmed[trimmed.length - 1];
      if ((first === '"' && last === '"') || (first === "'" && last === "'")) {
        return trimmed.slice(1, -1);
      }
    }
    return trimmed;
  };

  for (let i = 0; i < lines.length; i += 1) {
    const rawLine = lines[i] ?? "";
    const lineNo = i + 1;
    if (rawLine.trim().length === 0) continue;

    const listMatch = /^\s*-\s*(.*)$/.exec(rawLine);
    if (listMatch) {
      if (listKey === null) {
        errors.push("frontmatter 第 " + lineNo + " 行: 列表项没有所属的键");
        continue;
      }
      const value = unquote(stripComment(listMatch[1] ?? ""));
      const current = map.get(listKey);
      const arr = Array.isArray(current) ? current : [];
      arr.push(value);
      map.set(listKey, arr);
      continue;
    }

    const kvMatch = /^([A-Za-z_][A-Za-z0-9_]*)\s*:\s*(.*)$/.exec(rawLine);
    if (!kvMatch) {
      errors.push("frontmatter 第 " + lineNo + " 行: 无法解析 \"" + rawLine.trim() + "\"（只支持 key: value 与 - item）");
      continue;
    }

    const key = (kvMatch[1] ?? "").toLowerCase();
    const rest = stripComment(kvMatch[2] ?? "").trim();
    if (!KNOWN_KEYS.has(key)) {
      errors.push("frontmatter 第 " + lineNo + " 行: 未知键 \"" + (kvMatch[1] ?? "") + "\"");
    }

    if (rest.length === 0) {
      // 开启列表上下文；若后面没有列表项，值会缺失并在字段校验中报错。
      listKey = key;
      if (!map.has(key)) map.set(key, []);
      continue;
    }
    listKey = null;

    if (rest.startsWith("[") && rest.endsWith("]")) {
      const inner = rest.slice(1, -1).trim();
      map.set(key, inner.length === 0 ? [] : inner.split(",").map((item) => unquote(item)));
      continue;
    }
    map.set(key, unquote(rest));
  }

  return map;
}

function asString(value: FrontmatterValue | undefined): string {
  if (value === undefined) return "";
  return Array.isArray(value) ? (value[0] ?? "") : value;
}

function asStringArray(value: FrontmatterValue | undefined): string[] {
  if (value === undefined) return [];
  return Array.isArray(value) ? value : [value];
}

/**
 * 解析一个 Skill Markdown 文件。
 *
 * 永不抛异常：解析失败也要返回一个"能被诊断"的 manifest，否则用户在
 * 目录里放一个坏文件就再也看不到是哪一行出的错。
 */
export function parseSkillMarkdown(raw: string): { manifest: SkillManifest; errors: string[] } {
  const errors: string[] = [];
  const text = raw.replace(/^\uFEFF/, "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  const lines = text.split("\n");

  const empty: SkillManifest = {
    name: "",
    description: "",
    version: "0.0.0",
    allowedTools: [],
    permissions: [],
    body: "",
    source: "user",
  };

  if (lines.length === 0 || (lines[0] ?? "").trim() !== "---") {
    errors.push("缺少 YAML frontmatter：文件必须以 '---' 开头");
    return { manifest: { ...empty, body: text.trim() }, errors };
  }

  let closing = -1;
  for (let i = 1; i < lines.length; i += 1) {
    if ((lines[i] ?? "").trim() === "---") {
      closing = i;
      break;
    }
  }
  if (closing === -1) {
    errors.push("frontmatter 未闭合：缺少结束的 '---'");
    return { manifest: { ...empty, body: text.trim() }, errors };
  }

  const fm = parseFrontmatterBlock(lines.slice(1, closing).join("\n"), errors);
  const body = lines.slice(closing + 1).join("\n").trim();

  const name = asString(fm.get("name")).trim();
  const description = asString(fm.get("description")).trim();
  const version = asString(fm.get("version")).trim();
  const allowedTools = asStringArray(fm.get("allowedtools"))
    .map((t) => t.trim())
    .filter((t) => t.length > 0);
  const rawPermissions = asStringArray(fm.get("permissions"))
    .map((p) => p.trim())
    .filter((p) => p.length > 0);

  if (name.length === 0) {
    errors.push("缺少必填字段 name");
  } else if (!NAME_PATTERN.test(name)) {
    errors.push("name \"" + name + "\" 必须以字母开头，只含字母数字与 _ . -");
  }
  if (description.length === 0) errors.push("缺少必填字段 description");
  if (version.length === 0) {
    errors.push("缺少必填字段 version");
  } else if (!SEMVER.test(version)) {
    errors.push("version \"" + version + "\" 必须是语义化版本，例如 1.0.0");
  }
  if (body.length === 0) errors.push("Skill 正文为空：frontmatter 之后必须有一段 Markdown");

  const permissions: SkillPermission[] = [];
  for (const p of rawPermissions) {
    if ((SKILL_PERMISSIONS as readonly string[]).includes(p)) {
      permissions.push(p as SkillPermission);
    } else {
      errors.push("未知权限 \"" + p + "\"，允许值: " + SKILL_PERMISSIONS.join(", "));
    }
  }

  const dedupedTools: string[] = [];
  for (const tool of allowedTools) {
    if (!dedupedTools.includes(tool)) dedupedTools.push(tool);
  }

  return {
    manifest: {
      name,
      description,
      version: version.length > 0 ? version : "0.0.0",
      allowedTools: dedupedTools,
      permissions,
      body,
      source: "user",
    },
    errors,
  };
}

/**
 * 结构校验。与 parse 分开：从 JSON/API 来的 Skill 也必须走同一套校验。
 */
export function validateSkill(manifest: SkillManifest): SkillValidation {
  const errors: string[] = [];

  if (!NAME_PATTERN.test(manifest.name ?? "")) {
    errors.push("name \"" + (manifest.name ?? "") + "\" 必须以字母开头，只含字母数字与 _ . -");
  }
  if ((manifest.description ?? "").trim().length === 0) errors.push("description 不能为空");
  if (!SEMVER.test(manifest.version ?? "")) {
    errors.push("version \"" + (manifest.version ?? "") + "\" 必须是语义化版本");
  }
  if (!Array.isArray(manifest.allowedTools)) {
    errors.push("allowedTools 必须是数组");
  } else {
    const seen = new Set<string>();
    for (const tool of manifest.allowedTools) {
      if (typeof tool !== "string" || tool.trim().length === 0) {
        errors.push("allowedTools 里存在空工具名");
        continue;
      }
      if (seen.has(tool)) errors.push("allowedTools 重复的工具 \"" + tool + "\"");
      seen.add(tool);
    }
  }
  if (!Array.isArray(manifest.permissions)) {
    errors.push("permissions 必须是数组");
  } else {
    for (const p of manifest.permissions) {
      if (!(SKILL_PERMISSIONS as readonly string[]).includes(p)) {
        errors.push("未知权限 \"" + String(p) + "\"");
      }
    }
  }
  if (!["builtin", "user", "imported"].includes(manifest.source)) {
    errors.push("未知 source \"" + String(manifest.source) + "\"");
  }
  if ((manifest.body ?? "").trim().length === 0) errors.push("body 不能为空");

  return { ok: errors.length === 0, errors };
}

/**
 * imported Skill 的默认拒绝策略（计划 4.6）。
 *
 * 为什么在"进入注册表之前"就把权限清空，而不是在调用时判断：
 * 权限为空是唯一能被审计到的状态——任何拿到 manifest 的代码（包括未来的
 * UI、导出、日志）看到的都是"什么都不能做"，而不是"看起来能写但要记得再判断一次"。
 */
export function applyImportPolicy(manifest: SkillManifest): SkillManifest {
  if (manifest.source !== "imported") return manifest;
  if (manifest.allowedTools.length === 0 && manifest.permissions.length === 0) return manifest;
  return { ...manifest, allowedTools: [], permissions: [] };
}

/** 把来源写进 manifest 并按来源施加默认拒绝策略。 */
export function withSource(manifest: SkillManifest, source: SkillSource): SkillManifest {
  return applyImportPolicy({ ...manifest, source });
}
