#!/usr/bin/env node
/**
 * 一条命令跑完所有验证，并打印一张总表。
 *
 * 为什么需要它：验证手段现在有五套（单元测试、构建、端到端冒烟、
 * Word 内加载证据、脚本编码守卫），散在五个命令里。
 * 要回答"现在到底能不能用"，得记住五条命令、还得会读五种输出。
 *
 * 这个脚本不改任何东西，只跑检查并汇总。任一项失败则退出码非 0。
 *
 * 用法：pnpm verify
 */

import { spawn } from "node:child_process";
import { statSync } from "node:fs";
import { join } from "node:path";

const repoRoot = process.cwd();
const results = [];

function run(command, args, label) {
  return new Promise((resolve) => {
    const startedAt = Date.now();
    /*
     * Windows 上 pnpm 是 .cmd 批处理，`spawn` 必须走 shell 才能执行；
     * 非 Windows 上直接 exec 更安全（避免多余的 shell 解析）。
     */
    const useShell = process.platform === "win32";
    const child = spawn(useShell ? [command, ...args].join(" ") : command, useShell ? [] : args, {
      cwd: repoRoot,
      shell: useShell,
      stdio: ["ignore", "pipe", "pipe"],
      windowsHide: true,
    });
    let stdout = "";
    let stderr = "";
    child.stdout.on("data", (chunk) => {
      stdout += chunk.toString();
    });
    child.stderr.on("data", (chunk) => {
      stderr += chunk.toString();
    });
    child.on("close", (code) => {
      resolve({ label, code: code ?? 1, stdout, stderr, durationMs: Date.now() - startedAt });
    });
    child.on("error", (error) => {
      resolve({ label, code: 1, stdout, stderr: String(error), durationMs: Date.now() - startedAt });
    });
  });
}

/** 在输出里找测试总数：vitest 的结尾行形如 "Tests  1234 passed (1234)"。 */
function totalTests(output) {
  const matches = [...output.matchAll(/Tests\s+(\d+) passed/g)].map((m) => Number(m[1]));
  return matches.length > 0 ? matches.reduce((a, b) => a + b, 0) : null;
}

const pnpm = process.platform === "win32" ? "pnpm.cmd" : "pnpm";

console.log("Word Agent — 全量验证\n");

/**
 * Python 服务的测试解释器。
 *
 * 为什么不在仓库里硬编码：不同机器的 Python 位置不同。
 * 依次尝试环境变量与常见安装路径，都找不到就**明确跳过**（并在总表里标出来），
 * 而不是假装通过。
 */
function findPython() {
  const candidates = [
    process.env.WORDAGENT_PYTHON,
    "D:\\miniforge3\\python.exe",
    process.env.LOCALAPPDATA ? join(process.env.LOCALAPPDATA, "Programs", "Python", "Python313", "python.exe") : null,
    process.env.LOCALAPPDATA ? join(process.env.LOCALAPPDATA, "Programs", "Python", "Python312", "python.exe") : null,
  ].filter(Boolean);
  for (const candidate of candidates) {
    try {
      if (statSync(candidate).isFile()) return candidate;
    } catch {
      /* 不存在就试下一个 */
    }
  }
  return "python";
}

const steps = [
  { label: "单元测试", command: pnpm, args: ["-r", "run", "test"] },
  /*
   * 守卫体检放在单元测试之后：它要临时改源码再还原，
   * 与单元测试并行会互相干扰。
   *
   * 为什么必须进总表：它是个"检查检查工具"的命令，
   * 最容易变成"我知道有它，但从来不跑"。
   */
  { label: "守卫体检", command: process.execPath, args: [join(repoRoot, "tools/dev/Guard-Probe.mjs")] },
  { label: "构建", command: pnpm, args: ["-r", "--filter", "./packages/**", "--filter", "./apps/**", "run", "build"] },
  { label: "Python 服务测试", command: findPython(), args: [join(repoRoot, "services/pdf-analyzer/run_tests.py")] },
  { label: "端到端冒烟", command: process.execPath, args: [join(repoRoot, "tools/dev/Smoke-Test.mjs")] },
  { label: "Word 内加载证据", command: process.execPath, args: [join(repoRoot, "tools/dev/Verify-AddinInWord.mjs")] },
];

for (const step of steps) {
  process.stdout.write(`  ${step.label} … `);
  const result = await run(step.command, step.args, step.label);
  results.push(result);
  console.log(result.code === 0 ? "✓" : "✗");
}

// ---------------------------------------------------------------- 汇总
console.log("\n" + "=".repeat(62));
console.log("验证总表");
console.log("=".repeat(62));

const tests = totalTests(results[0].stdout);
const probePassed = (results[1].stdout.match(/✓/g) ?? []).length;
// 冒烟脚本自身会按实际执行的 check 打印 ✓；不写死项数，避免加减检查后这里过期。
const smokePassed = (results[4].stdout.match(/✓/g) ?? []).length;
// unittest 把 "Ran N tests" 写到 stderr，所以两个流都要扫。
const pythonRan = (results[3].stdout + results[3].stderr).match(/Ran (\d+) tests/);
const rows = [
  { name: "TypeScript 测试", ok: results[0].code === 0, detail: tests === null ? "" : `${tests} 个通过` },
  {
    name: "守卫体检",
    ok: results[1].code === 0,
    detail: results[1].code === 0 ? `${probePassed} 个守卫有效` : "有守卫抓不到坏例子",
  },
  { name: "构建", ok: results[2].code === 0, detail: "共享包与两个应用" },
  {
    name: "Python 服务测试",
    ok: results[3].code === 0,
    detail: results[3].code === 0 ? `${pythonRan ? pythonRan[1] : "?"} 个通过` : "见下方输出",
  },
  {
    name: "端到端冒烟",
    ok: results[4].code === 0,
    detail: results[4].code === 0 ? `${smokePassed} 项检查通过` : "见下方输出",
  },
  {
    name: "Word 内加载证据",
    ok: results[5].code === 0,
    detail: results[5].code === 0 ? "加载 / 显示 / 应用逻辑" : "见下方输出",
  },
];

for (const row of rows) {
  console.log(`  ${row.ok ? "✓" : "✗"}  ${row.name.padEnd(16, " ")} ${row.detail}`);
}

const failed = results.filter((r) => r.code !== 0);
if (failed.length > 0) {
  console.log("\n" + "-".repeat(62));
  for (const f of failed) {
    console.log(`\n【${f.label}】退出码 ${f.code}`);
    const text = (f.stdout + f.stderr).trim();
    console.log(text.split("\n").slice(-25).join("\n"));
  }
  console.log(`\n结论：${failed.length} 项失败。`);
  process.exit(1);
}

console.log("\n结论：全部通过。");
console.log("");
console.log("未包含在本表里的检查：");
console.log("  · C# WordBridge / Host 测试 —— 单独运行 tools/dev/Test-Services.ps1（本表不运行 .NET 测试，不是通过）");
console.log("  · benchmark 用例 —— 需要真实 Word 宿主；当前 0/26 已执行、26 跳过，结论 unverified（不等于通过，见 benchmarks/reports/latest.md）");
console.log("");
console.log("提示：Word 内加载证据只证明「加载并运行过」，不证明每块 UI 显示正确——");
console.log("      那需要有人在 Word 里看一眼。");
