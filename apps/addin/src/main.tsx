import React from "react";
import { createRoot } from "react-dom/client";
import { FluentProvider, webLightTheme, webDarkTheme } from "@fluentui/react-components";
import { App } from "./App.js";
import { bootstrapOffice } from "./office/host.js";
import "./styles.css";

const prefersDark = window.matchMedia?.("(prefers-color-scheme: dark)").matches ?? false;

/**
 * 首屏时间点：main 执行 → React 首次提交。
 * Phase 0 报告里的 first-paint 样本就取这个值，而不是 performance.timing，
 * 因为 WebView2 里 navigationStart 与实际可见时间差距很大。
 */
const shellStartedAt = performance.now();

/**
 * 在 React 挂载前先往 #root 里写一个加载提示。
 *
 * 为什么必须同步写：`bootstrapOffice()` 要等 Office.onReady，正常情况下几百毫秒，
 * 但用户可能在慢机器上、或 Office.js 从 CDN 拉取较慢。
 * 那段时间里 #root 是空的——用户看到的是纯白窗口，
 * 无法区分"正在加载"和"已经崩了"。
 *
 * 用内联样式而不是 CSS 类：这一步发生在样式表可能还没解析完的时候。
 */
function showBootShell(): void {
  const container = document.getElementById("root");
  if (!container) return;
  container.innerHTML = `
    <div style="display:flex;flex-direction:column;align-items:center;justify-content:center;height:100vh;gap:12px;font-family:system-ui,-apple-system,'Segoe UI',sans-serif;color:#616161;background:transparent">
      <div style="width:24px;height:24px;border:2px solid #d1d1d1;border-top-color:#0f6cbd;border-radius:50%;animation:wa-spin .8s linear infinite"></div>
      <div style="font-size:12px">正在连接 Word…</div>
    </div>
    <style>@keyframes wa-spin{to{transform:rotate(360deg)}}</style>
  `;
}

/**
 * 启动失败页。
 *
 * 为什么不用 alert：alert 在 WebView2 里会阻塞整个线程，
 * 用户关掉之前连复制错误信息都做不到。写在页面里可以选中复制。
 */
function showFatal(message: string, detail?: string): void {
  const container = document.getElementById("root");
  if (!container) return;
  const escape = (text: string): string =>
    text.replace(/[&<>"']/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[ch] ?? ch);
  container.innerHTML = `
    <div style="padding:20px;font-family:system-ui,-apple-system,'Segoe UI',sans-serif;color:#242424">
      <div style="font-size:14px;font-weight:600;margin-bottom:8px">加载项启动失败</div>
      <div style="font-size:12px;line-height:1.6;color:#b10e1c">${escape(message)}</div>
      ${detail ? `<pre style="margin-top:12px;font-size:11px;color:#616161;white-space:pre-wrap;word-break:break-word">${escape(detail)}</pre>` : ""}
      <div style="margin-top:16px;font-size:11px;color:#616161">
        可以关闭任务窗格后重新打开；如果反复失败，请到「诊断」标签页导出报告。
      </div>
    </div>
  `;
}

async function start(): Promise<void> {
  showBootShell();
  // Office.js 必须在 React 渲染前完成 onReady，否则首次 context.sync 会失败。
  const host = await bootstrapOffice();
  const container = document.getElementById("root");
  if (!container) {
    throw new Error("找不到 #root 容器");
  }
  // createRoot 要求容器是空的：加载提示是我们自己写的，必须先清掉。
  container.innerHTML = "";
  const root = createRoot(container);
  root.render(
    <React.StrictMode>
      <FluentProvider theme={prefersDark ? webDarkTheme : webLightTheme}>
        <App host={host} />
      </FluentProvider>
    </React.StrictMode>,
  );
  // 暴露给诊断页读取，避免把性能数据塞进 React 状态引起额外重渲染。
  (window as unknown as { __waFirstPaintMs?: number }).__waFirstPaintMs = Math.round(performance.now() - shellStartedAt);
}

void start().catch((error: unknown) => {
  showFatal((error as Error).message ?? String(error), (error as Error).stack);
});
