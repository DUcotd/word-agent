import { describe, expect, it } from "vitest";
import { readFileSync, existsSync } from "node:fs";
import { resolve, dirname } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * Manifest 校验。
 *
 * 为什么这件事值得单独测：manifest 出错的表现是**加载项根本不出现在功能区**，
 * 而 TypeScript、单元测试、构建全都会绿。用户只会看到"Word 里没有这个插件"，
 * 没有任何日志可查。
 *
 * 这里覆盖三类最容易出错、且完全静态可查的问题：
 * 1. XML 格式合法、必需字段齐全；
 * 2. 每个 resid 都有对应的资源定义（漏一个就会整个 manifest 被拒）；
 * 3. 每个 URL 指向的文件真实存在（图标/帮助页 404 会让按钮显示空白）。
 */

const here = dirname(fileURLToPath(import.meta.url));
const addinRoot = resolve(here, "..");
const manifestPath = resolve(addinRoot, "manifest.xml");
const manifest = readFileSync(manifestPath, "utf8");

/** 极简 XML 提取：manifest 结构固定，不需要引入 XML 解析库。 */
function attrValues(xml: string, tag: string, attr: string): string[] {
  const re = new RegExp(`<${tag}\\b[^>]*\\b${attr}="([^"]*)"`, "g");
  const out: string[] = [];
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml)) !== null) out.push(m[1]!);
  return out;
}

/** 去掉块注释——文件头通常会在注释里提到这些名字，扫描时必须排除。 */
function stripComments(source: string): string {
  return source.replace(/\/\*[\s\S]*?\*\//g, "");
}

describe("manifest 结构", () => {
  it("是合法的 TaskPaneApp 且 Id 固定", () => {
    expect(manifest).toContain('xsi:type="TaskPaneApp"');
    // 改 Id 会让已注册的侧载项失效，这里锁死。
    expect(manifest).toContain("<Id>fbc4d503-3208-4f7e-8e69-8740983ccd00</Id>");
  });

  it("声明了 Document 宿主与 WordApi 要求集", () => {
    expect(manifest).toContain('<Host Name="Document" />');
    expect(manifest).toContain('<Set Name="WordApi" MinVersion="1.1" />');
  });

  it("权限是 ReadWriteDocument（Agent 需要写文档）", () => {
    expect(manifest).toContain("<Permissions>ReadWriteDocument</Permissions>");
  });

  it("标签闭合平衡（漏闭合会让 Word 直接拒绝加载）", () => {
    for (const tag of ["OfficeApp", "VersionOverrides", "Hosts", "Resources", "bt:Urls", "bt:Images"]) {
      const open = (manifest.match(new RegExp(`<${tag}[\\s>]`, "g")) ?? []).length;
      const close = (manifest.match(new RegExp(`</${tag}>`, "g")) ?? []).length;
      expect(open, tag).toBe(close);
      expect(open, tag).toBeGreaterThan(0);
    }
  });
});

describe("resid 引用完整性", () => {
  it("每个 resid 都有对应的资源定义", () => {
    const used = new Set<string>();
    for (const tag of ["Label", "Title", "Description", "Icon", "Supertip"]) {
      for (const v of attrValues(manifest, tag, "resid")) used.add(v);
    }
    for (const v of attrValues(manifest, "LearnMoreUrl", "resid")) used.add(v);
    for (const v of attrValues(manifest, "FunctionFile", "resid")) used.add(v);
    for (const v of attrValues(manifest, "SourceLocation", "resid")) used.add(v);
    for (const v of attrValues(manifest, "bt:Image", "resid")) used.add(v);

    const defined = new Set<string>(attrValues(manifest, "bt:Image", "id"));
    for (const v of attrValues(manifest, "bt:Url", "id")) defined.add(v);
    for (const v of attrValues(manifest, "bt:String", "id")) defined.add(v);

    const missing = [...used].filter((id) => !defined.has(id));
    expect(missing).toEqual([]);
  });

  it("没有定义了但从未使用的资源（冗余会让维护者误以为改了有用）", () => {
    const definedUrls = attrValues(manifest, "bt:Url", "id");
    const used = new Set<string>();
    for (const v of attrValues(manifest, "SourceLocation", "resid")) used.add(v);
    for (const v of attrValues(manifest, "FunctionFile", "resid")) used.add(v);
    for (const v of attrValues(manifest, "LearnMoreUrl", "resid")) used.add(v);

    const unused = definedUrls.filter((id) => !used.has(id));
    expect(unused).toEqual([]);
  });
});

describe("URL 指向的文件真实存在", () => {
  /** 从 https://localhost:3000/x/y 取 x/y，并可去掉 query。 */
  function localPathOf(url: string): string | null {
    const m = /^https:\/\/localhost:3000\/(.*)$/.exec(url);
    if (!m) return null;
    return m[1]!.split("?")[0]!;
  }

  const urls = attrValues(manifest, "bt:Url", "DefaultValue").concat(attrValues(manifest, "bt:Image", "DefaultValue"));

  it("清单里所有 localhost URL 都能在 public/ 或构建产物里找到", () => {
    const missing: string[] = [];
    for (const url of urls) {
      const rel = localPathOf(url);
      if (rel === null) continue; // 外链不在此校验范围
      // index.html / commands.html 由 Vite 生成，源码里只有 public/ 下的静态文件。
      if (rel === "index.html" || rel === "commands.html") continue;
      if (!existsSync(resolve(addinRoot, "public", rel))) missing.push(`${url} → public/${rel}`);
    }
    expect(missing).toEqual([]);
  });

  it("图标尺寸声明与实际文件一致（尺寸不符 Word 会静默不显示图标）", () => {
    for (const size of [16, 32, 80]) {
      const file = resolve(addinRoot, "public", "assets", `icon-${size}.png`);
      expect(existsSync(file), `icon-${size}.png`).toBe(true);
      const buf = readFileSync(file);
      // PNG 的宽高在 IHDR：字节 16..23 是大端 uint32。
      expect(buf.subarray(1, 4).toString("ascii")).toBe("PNG");
      expect(buf.readUInt32BE(16)).toBe(size);
      expect(buf.readUInt32BE(20)).toBe(size);
    }
  });
});

describe("功能区按钮", () => {
  it("两个按钮打开不同的任务窗格（共用一个 Id 时 Word 只会聚焦已有窗格）", () => {
    // TaskpaneId 是元素文本，不是属性。
    const ids = [...manifest.matchAll(/<TaskpaneId>([^<]+)<\/TaskpaneId>/g)].map((m) => m[1]!);
    expect(ids.length).toBe(2);
    expect(new Set(ids).size).toBe(2);
  });

  it("诊断入口带上了 ?tab=diagnostics", () => {
    const m = /<bt:Url id="Diagnostics.Url" DefaultValue="([^"]*)"/.exec(manifest);
    expect(m?.[1]).toContain("tab=diagnostics");
  });

  /*
   * 命令页与 manifest 必须对得上。
   *
   * 之前的状况：commands.ts 里注册了 actionShowTaskpane / actionOpenDiagnostics
   * 两个 `Office.actions.associate`，而 manifest 里两个按钮都是声明式的
   * `ShowTaskpane`，**没有任何 ExecuteFunction 引用这些名字**。
   * 于是那两个函数永远不会被调用，只会让读代码的人以为按钮走 JS 逻辑——
   * 有人因此去隐藏的命令页里改 window.location.hash，试图切换任务窗格，
   * 而那是做不到的。
   */
  it("每个 Office.actions.associate 的名字都被 manifest 引用（否则是死代码）", () => {
    // 必须先去掉注释：文件头部的说明文字里会提到这些名字。
    const source = stripComments(readFileSync(resolve(here, "../src/commands.ts"), "utf8"));
    const associated = [...source.matchAll(/Office\.actions\.associate\(\s*"([^"]+)"/g)].map((m) => m[1]!);
    const functions = [...manifest.matchAll(/<FunctionName>([^<]+)<\/FunctionName>/g)].map((m) => m[1]!);
    const dead = associated.filter((name) => !functions.includes(name));
    expect(dead).toEqual([]);
  });

  it("manifest 里每个 FunctionName 都有对应的 associate（否则按钮点了没反应）", () => {
    const source = stripComments(readFileSync(resolve(here, "../src/commands.ts"), "utf8"));
    const associated = [...source.matchAll(/Office\.actions\.associate\(\s*"([^"]+)"/g)].map((m) => m[1]!);
    const functions = [...manifest.matchAll(/<FunctionName>([^<]+)<\/FunctionName>/g)].map((m) => m[1]!);
    const missing = functions.filter((name) => !associated.includes(name));
    expect(missing).toEqual([]);
  });

  it("两个按钮都是声明式 ShowTaskpane（不依赖命令页 JS）", () => {
    const actions = [...manifest.matchAll(/<Action xsi:type="([^"]+)">/g)].map((m) => m[1]!);
    expect(actions.filter((a) => a === "ShowTaskpane").length).toBe(2);
    expect(actions.filter((a) => a === "ExecuteFunction").length).toBe(0);
  });
});
