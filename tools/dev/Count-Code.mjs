#!/usr/bin/env node
/**
 * 统计代码规模。
 *
 * 为什么单独一个脚本：PROGRESS 里那张"代码规模"表是手填的，
 * 每轮改完都没人更新，数字越差越远（写着 242 个文件 / 31,700 行，
 * 实测 251 / 45,744）。与其继续手算，不如让命令输出。
 *
 * 统计口径：
 * - 只数 `.ts/.tsx/.cs/.py/.ps1/.md/.mjs`；
 * - 排除测试文件（*.test.ts / *.Tests.cs / test_*.py）——"非测试代码行"才有意义；
 * - 排除 node_modules / dist / bin / obj / __pycache__ / .venv。
 *
 * 用法：pnpm count
 */

import { readdirSync, readFileSync, statSync } from "node:fs";
import { join } from "node:path";

const ROOTS = [
  "packages/protocol/src",
  "packages/intel/src",
  "packages/engine/src",
  "packages/tools/src",
  "packages/extensions/src",
  "apps/addin/src",
  "apps/gateway/src",
  "benchmarks/src",
  "services/word-bridge",
  "services/pdf-analyzer",
  "services/host",
  "installer",
  "tools",
  "docs",
];

const EXTENSIONS = new Set([".ts", ".tsx", ".cs", ".py", ".ps1", ".md", ".mjs"]);
const SKIP_DIRS = new Set(["node_modules", "dist", "bin", "obj", "__pycache__", ".venv"]);
const TEST_FILE = /(\.test\.|\.Tests?\.cs$|^test_.*\.py$)/;

function count(dir) {
  let files = 0;
  let lines = 0;
  const walk = (current) => {
    let entries;
    try {
      entries = readdirSync(current);
    } catch {
      return;
    }
    for (const entry of entries) {
      const full = join(current, entry);
      let info;
      try {
        info = statSync(full);
      } catch {
        continue;
      }
      if (info.isDirectory()) {
        if (!SKIP_DIRS.has(entry)) walk(full);
        continue;
      }
      const dot = full.lastIndexOf(".");
      if (dot < 0 || !EXTENSIONS.has(full.slice(dot))) continue;
      // 用文件名判断测试（`test_*.py` 这类模式对整条路径不成立）。
      if (TEST_FILE.test(entry)) continue;
      files += 1;
      try {
        lines += readFileSync(full, "utf8").split("\n").length;
      } catch {
        /* 读不了就少算，不编造 */
      }
    }
  };
  walk(dir);
  return { files, lines };
}

let totalFiles = 0;
let totalLines = 0;
console.log("模块".padEnd(30) + "源文件".padStart(8) + "代码行".padStart(10));
for (const root of ROOTS) {
  const { files, lines } = count(root);
  totalFiles += files;
  totalLines += lines;
  console.log(root.padEnd(30) + String(files).padStart(8) + String(lines).padStart(10));
}
console.log("-".repeat(48));
console.log("合计".padEnd(30) + String(totalFiles).padStart(8) + String(totalLines).padStart(10));
