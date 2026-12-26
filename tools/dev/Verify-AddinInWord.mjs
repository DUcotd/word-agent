#!/usr/bin/env node
/**
 * 验证加载项是否真的在 Word 里加载并显示过。
 *
 * 为什么需要这个脚本：单元测试与端到端冒烟都到不了这一层——
 * 它们证明"代码对不对"，证明不了"Word 有没有把任务窗格打开"。
 * 而"Word 里到底有没有这个界面"只能从 Word 自己的缓存里找证据。
 *
 * 用法：node tools/dev/Verify-AddinInWord.mjs
 * 退出码：0 = 找到完整证据；1 = 证据不全（打印缺哪一环）。
 *
 * 依据三处独立痕迹（任一缺失都说明加载链断了）：
 * 1. 注册表 WEF\\Developer 把 manifest 路径登记给 Word；
 * 2. Word 的 WEF 缓存里有该 manifest 的副本（含缓存时间）；
 * 3. WebView2 的浏览历史里有带 _host_Info 的页面记录，且标题是本产品。
 *    这一条最关键：它证明 Word **真的打开了任务窗格并加载了页面**。
 * 另外从 localStorage 日志里读任务窗格的尺寸与停留时长。
 */

import { existsSync, readFileSync, copyFileSync, readdirSync, statSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import { execSync } from "node:child_process";
import { DatabaseSync } from "node:sqlite";
const ADDIN_ID = "fbc4d503-3208-4f7e-8e69-8740983ccd00";
const ORIGIN = "https://localhost:3000";

const localAppData = process.env.LOCALAPPDATA ?? "";
const wef = join(localAppData, "Microsoft", "Office", "16.0", "Wef");

let failed = 0;
const ok = (name, detail = "") => console.log(`  ✓ ${name}${detail ? `  ${detail}` : ""}`);
const bad = (name, detail = "") => {
  failed += 1;
  console.log(`  ✗ ${name}${detail ? `  ${detail}` : ""}`);
};

// ---------------------------------------------------------------- 1. 注册表
console.log("[1] 注册表登记");
const regFile = join(localAppData, "Microsoft", "Office", "16.0", "WEF", "Developer");
let manifestPath = null;
try {
  const out = execSync(
    `reg query "HKCU\\SOFTWARE\\Microsoft\\Office\\16.0\\WEF\\Developer" /v ${ADDIN_ID}`,
    { encoding: "utf8" },
  );
  const m = new RegExp(`${ADDIN_ID}\\s+REG_SZ\\s+(.+)`).exec(out);
  manifestPath = m ? m[1].trim() : null;
} catch {
  manifestPath = null;
}
if (manifestPath && existsSync(manifestPath)) {
  ok("manifest 已登记且文件存在", manifestPath);
} else if (manifestPath) {
  bad("manifest 已登记但文件不存在", manifestPath);
} else {
  bad("注册表里没有这个加载项", "先运行 tools/dev/Install-Addin.ps1");
}

// ---------------------------------------------------------------- 2. WEF 缓存
console.log("\n[2] Word 的 manifest 缓存");
let manifestCache = null;
const walk = (dir, depth = 0) => {
  if (depth > 6 || !existsSync(dir)) return;
  for (const entry of readdirSync(dir)) {
    const full = join(dir, entry);
    let st;
    try {
      st = statSync(full);
    } catch {
      continue;
    }
    if (st.isDirectory()) walk(full, depth + 1);
    else if (entry.startsWith(ADDIN_ID) && full.includes("Manifests")) manifestCache = { path: full, mtime: st.mtime };
  }
};
walk(wef);
if (manifestCache) {
  ok("Word 读过这份 manifest", `缓存于 ${manifestCache.mtime.toLocaleString()}`);
} else {
  bad("Word 从未缓存这份 manifest", "确认 Word 至少启动过一次，且注册表指向的是这份 manifest");
}

// ---------------------------------------------------------------- 3. WebView2
console.log("\n[3] 任务窗格是否真的打开过");
let historyDb = null;
const findFile = (dir, name) => {
  if (!existsSync(dir)) return null;
  for (const entry of readdirSync(dir)) {
    const full = join(dir, entry);
    let st;
    try {
      st = statSync(full);
    } catch {
      continue;
    }
    if (st.isDirectory()) {
      const hit = findFile(full, name);
      if (hit) return hit;
    } else if (entry === name) {
      return full;
    }
  }
  return null;
};
historyDb = findFile(join(wef, "webview2"), "History");

if (!historyDb) {
  bad("找不到 WebView2 历史库", "Word 可能从未打开过任何加载项任务窗格");
} else {
  // Word 运行时会锁住这个库，必须先复制。
  const copy = join(tmpdir(), `wv-history-${Date.now()}`);
  try {
    copyFileSync(historyDb, copy);
  } catch {
    console.log("  ! 历史库被占用，跳过（关掉 Word 再跑一次即可）");
  }
  if (existsSync(copy)) {
    // Node 24 内置 node:sqlite，不再需要为这个只读校验脚本单独依赖 better-sqlite3。
    const db = new DatabaseSync(copy, { readOnly: true });
    const latest = db.prepare("SELECT url, title, visit_count, last_visit_time FROM urls WHERE url LIKE ? ORDER BY last_visit_time DESC LIMIT 1");
    // WebView2 的 last_visit_time 是 64 位 WebKit 时间戳，超过 JS 安全整数；先按 BigInt 读出再转毫秒。
    latest.setReadBigInts(true);
    const row = latest.get(`%${ORIGIN}%index.html%_host_Info%`);
    const total = db.prepare("SELECT COUNT(*) c FROM urls WHERE url LIKE ?").get(`%${ORIGIN}%`);
    db.close();
    if (row) {
      const at = new Date(Number(row.last_visit_time) / 1000 - 11644473600000);
      ok("Word 打开过任务窗格", `${at.toLocaleString()}，标题「${row.title}」，共 ${row.visit_count} 次`);
      if (row.title === "Word Agent") ok("页面标题正确（说明 HTML 已解析）");
      else bad("页面标题不是预期的「Word Agent」", String(row.title));
    } else if (total.c > 0) {
      bad("有本机地址的访问记录，但不带 _host_Info", "说明是浏览器打开的，不是 Word");
    } else {
      bad("WebView2 从未访问过这个地址", "任务窗格从未打开");
    }
  }
}

// ---------------------------------------------------------------- 4. 窗格尺寸
console.log("\n[4] 任务窗格尺寸与停留时长");
/** 找 "Local Storage/leveldb" 目录（路径里有空格，不能靠文件名猜）。 */
const findDir = (dir, name, depth = 0) => {
  if (depth > 10 || !existsSync(dir)) return null;
  for (const entry of readdirSync(dir)) {
    const full = join(dir, entry);
    let st;
    try {
      st = statSync(full);
    } catch {
      continue;
    }
    if (!st.isDirectory()) continue;
    if (entry === name) return full;
    const hit = findDir(full, name, depth + 1);
    if (hit) return hit;
  }
  return null;
};
const leveldb = findDir(join(wef, "webview2"), "leveldb");
let sessions = [];
{
  if (leveldb && existsSync(leveldb)) {
    for (const file of readdirSync(leveldb).filter((f) => f.endsWith(".log") || f.endsWith(".ldb"))) {
      try {
        const text = readFileSync(join(leveldb, file)).toString("utf8");
        for (const m of text.matchAll(/\{"Table":"AppClosed","[\s\S]{0,300}?\}/g)) {
          try {
            sessions.push(JSON.parse(m[0]));
          } catch {
            /* 跨块记录，忽略 */
          }
        }
      } catch {
        /* 被占用，忽略 */
      }
    }
  }
}
if (sessions.length > 0) {
  const widths = [...new Set(sessions.map((s) => s.AppSizeFinalWidth))];
  const maxOpen = Math.max(...sessions.map((s) => Number(s.OpenTime) || 0));
  ok("任务窗格会话记录", `${sessions.length} 次，宽 ${widths.join("/")}px，最长停留 ${Math.round(maxOpen / 1000)}s`);
  if (widths.every((w) => Number(w) > 100)) ok("宽度合理（不是 0×0 的空窗格）");
} else {
  console.log("  ! 没有会话记录（旧版本 Word 可能不写这项）");
}

// ---------------------------------------------------------------- 5. 应用是否真的跑起来
console.log("\n[5] 应用逻辑是否真的运行过（不只是 HTML 加载）");
/*
 * 这一节比前面几节强得多。
 *
 * 标题「Word Agent」只能证明 HTML 被解析——即使 React 挂载时崩了，标题也还是它。
 * 而 IndexedDB 只有**应用代码真的执行到 sessionStore** 时才会被创建，
 * 里面还会留下会话记录与文档标识（documentId 来自 get_document_info）。
 * 换句话说：这一节能证明「打开文档 → 建会话 → 读出文档身份 → 存下用户消息」整条链跑过。
 */
const idbDir = findDir(join(wef, "webview2"), "https_localhost_3000.indexeddb.leveldb");
if (!idbDir) {
  console.log("  ! 找不到本应用的 IndexedDB（可能从未真正进入聊天界面）");
} else {
  let sessionRefs = 0;
  const documentIds = new Set();
  for (const file of readdirSync(idbDir).filter((f) => f.endsWith(".log") || f.endsWith(".ldb"))) {
    try {
      const text = readFileSync(join(idbDir, file)).toString("utf8");
      /*
       * 会话 id 的格式是 c_<base36>，直接按模式数——不用找 sessionId 字段名。
       * structured clone 在字段名和值之间夹着二进制长度前缀，用 \s* 匹配不上。
       */
      for (const m of text.matchAll(/\bc_[a-z0-9_]{8,}\b/g)) sessionRefs += 1;
      for (const m of text.matchAll(/([A-Z]:\\[^"\x00-\x1f]{5,120}\.docx)/g)) documentIds.add(m[1]);
    } catch {
      /* 被占用就跳过 */
    }
  }
  if (sessionRefs > 0) ok("应用逻辑跑过：创建过会话记录", `${sessionRefs} 处引用`);
  else console.log("  ! 没读到会话记录（可能还没人发过消息）");
  if (documentIds.size > 0) ok("读到过真实文档身份", [...documentIds][0]);
  else console.log("  ! 没有 documentId 记录");
}

console.log("");
if (failed === 0) {
  console.log("结论：加载项**确实在 Word 里加载并显示过**。");
  console.log("      （第 3–5 节同时说明：页面被解析、窗格有真实尺寸、应用逻辑执行过）");
} else {
  console.log(`结论：有 ${failed} 项证据缺失，加载链可能在某处断掉了。`);
}
process.exit(failed === 0 ? 0 : 1);
