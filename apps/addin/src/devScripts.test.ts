import { describe, expect, it } from "vitest";
import { readFileSync, readdirSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 开发脚本的编码守卫。
 *
 * PowerShell 5.1 的 `Get-Content` 与 `powershell -File` 默认按 ANSI（中文系统上是 GBK）
 * 读取文件。不带 BOM 的 UTF-8 脚本，里面的中文会全部变成乱码——
 * 这不是"显示难看"，而是**脚本会真的跑错**：中文全部变形后，
 * 提示语失去意义，路径里若有中文也会解析失败。
 *
 * 这个项目已经踩过两次，所以写成测试。
 */

const here = dirname(fileURLToPath(import.meta.url));
const devScriptsDir = resolve(here, "../../../tools/dev");

const BOM = [0xef, 0xbb, 0xbf];

describe("tools/dev 下的 PowerShell 脚本必须是 UTF-8 BOM", () => {
  const scripts = readdirSync(devScriptsDir).filter((f) => f.endsWith(".ps1"));

  it("确实扫到了脚本（防止路径写错导致空跑）", () => {
    expect(scripts.length).toBeGreaterThan(5);
  });

  it("每个 .ps1 都以 BOM 开头", () => {
    const missing: string[] = [];
    for (const name of scripts) {
      const bytes = readFileSync(join(devScriptsDir, name));
      const hasBom = bytes[0] === BOM[0] && bytes[1] === BOM[1] && bytes[2] === BOM[2];
      if (!hasBom) missing.push(name);
    }
    expect(missing).toEqual([]);
  });

  it("脚本里的中文能被 UTF-8 正确解码（不是乱码字节）", () => {
    /*
     * 检查方式：按 UTF-8 解码后，中文应该出现在注释或字符串里。
     * 如果文件其实是 GBK，按 UTF-8 解会得到替换字符 U+FFFD。
     */
    for (const name of scripts) {
      const bytes = readFileSync(join(devScriptsDir, name));
      const text = bytes.toString("utf8");
      expect(text.includes("\uFFFD"), name).toBe(false);
    }
  });
});
