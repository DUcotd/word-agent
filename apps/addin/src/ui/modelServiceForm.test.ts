import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

/**
 * 设置页的**信息层级**守卫。
 *
 * 这一条守的不是正确性，是可用性。上一版把温度、maxTokens、快照占用、
 * Bridge、PDF 全部平铺，一屏十几个控件，而其中真正必须填的只有一个——
 * 用哪个模型。普通用户打开设置页看到这一墙输入框，第一反应是"这不是给我用的"。
 *
 * 现在的要求：
 * 1. 主区域只有模型选择器（+ 展开后的地址/密钥）；
 * 2. 其余全部收进折叠区，且默认收起；
 * 3. 折叠不等于删掉——每一项仍然在，只是不挡路。
 */

const here = dirname(fileURLToPath(import.meta.url));
const source = readFileSync(resolve(here, "SettingsPanel.tsx"), "utf8");

describe("设置页的信息层级", () => {
  it("主区域有模型选择器", () => {
    expect(source).toMatch(/t\("settings\.modelSection"\)/);
    expect(source).toMatch(/onChange=\{\(event\) => selectModel\(event\.target\.value\)\}/);
  });

  it("高级设置与本地服务都被折叠起来", () => {
    expect(source).toMatch(/<AccordionHeader>\{t\("settings\.advanced"\)\}<\/AccordionHeader>/);
    expect(source).toMatch(/<AccordionHeader>\{t\("settings\.localServices"\)\}<\/AccordionHeader>/);
  });

  it("折叠区默认收起（不能给 defaultOpenItems）", () => {
    /*
     * 给了 defaultOpenItems 就等于没折叠：用户打开设置页看到的还是那一墙控件。
     * 断言的是"没有这个属性"，所以必须用正则匹配 JSX 形态，而不是查字符串出现。
     */
    expect(source).not.toMatch(/defaultOpenItems/);
    // 受控展开：初始值是空数组 = 全部收起。断言的是这个初始值本身。
    expect(source).toMatch(/useState<string\[\]>\(\[\]\)/);
    expect(source).toMatch(/openItems=\{openSections\}/);
  });

  it("选模型即刻生效，不需要再点保存", () => {
    // selectModel 里必须调用 persist；否则用户选完回对话页，用的还是旧模型。
    const start = source.indexOf("const selectModel");
    expect(start).toBeGreaterThan(-1);
    const block = source.slice(start, start + 1200);
    expect(block).toMatch(/persist\(next\)/);
  });

  it("地址与密钥只在新增/修改时展开", () => {
    expect(source).toMatch(/\{\(addingNew \|\| !hasProviders\) && \(/);
  });

  it("每一项仍然在，只是收起来了（不是删掉功能）", () => {
    for (const key of [
      "settings.temperature",
      "settings.maxTokens",
      "settings.runMode",
      "settings.snapshotUsage",
      "settings.bridgeUrl",
      "settings.pdfUrl",
    ]) {
      // 这里断言"键名出现在源码里"就够了：要证明的是"没被删掉"，
      // 至于它是否真的渲染成控件，由上面那条折叠区断言负责。
      expect(source).toContain(key);
    }
  });

  it("密钥输入框是密码类型", () => {
    const keyField = source.slice(source.indexOf('t("settings.apiKey")'));
    expect(keyField.slice(0, 400)).toMatch(/type="password"/);
  });

  it("保存走的是 saveProvider，而不是只写进本地设置", () => {
    /*
     * 只写本地设置就是之前那个"假输入框"的行为：用户填了以为生效，
     * 实际一次都没发出去。必须看到对 Gateway 的调用。
     */
    expect(source).toMatch(/client\.saveProvider\(\{/);
  });

  it("密钥不会被写进浏览器存储", () => {
    expect(source).not.toMatch(/saveSettings\([^)]*apiKey/);
    expect(source).not.toMatch(/sessionStorage\.setItem\([^)]*apiKey/);
  });
});
