import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import { readFileSync, existsSync } from "node:fs";
import { resolve } from "node:path";

/**
 * Word 任务窗格只接受 https 源。
 *
 * 这里直接用 PFX 而不是 PEM：Windows PowerShell 5.1 的 RSACng 无法导出 PEM 私钥，
 * 而 Node 的 tls 原生支持 PKCS#12，用 PFX + 口令是最稳的路径。
 * 证书由 tools/dev/New-DevCert.ps1 生成；缺失时降级为 http，仅用于浏览器内调试。
 *
 * 注意：vitest 配置刻意放在独立的 vitest.config.ts。
 * 本包的 vitest 2.x 依赖 vite 5 的类型，而构建用 vite 6；
 * 若在这里写 test 字段，@vitejs/plugin-react(vite 6 类型) 会与 vite 5 类型冲突导致 tsc 报错。
 */
function devHttps() {
  const dir = resolve(__dirname, "../../certs");
  const pfxPath = resolve(dir, "localhost.pfx");
  if (existsSync(pfxPath)) {
    return { pfx: readFileSync(pfxPath), passphrase: "word-agent-dev" };
  }
  const certPath = resolve(dir, "localhost.pem");
  const keyPath = resolve(dir, "localhost-key.pem");
  if (existsSync(certPath) && existsSync(keyPath)) {
    return { cert: readFileSync(certPath), key: readFileSync(keyPath) };
  }
  return undefined;
}

export default defineConfig({
  plugins: [react()],
  base: "./",
  build: {
    outDir: "dist",
    sourcemap: true,
    rollupOptions: {
      input: {
        taskpane: resolve(__dirname, "index.html"),
        commands: resolve(__dirname, "commands.html"),
      },
      output: {
        /**
         * 把体积大且更新频率低的依赖拆到独立 chunk。
         *
         * 理由：Fluent UI 与 React 加起来占了主包的大头，但它们在产品迭代中几乎不变。
         * 拆出去之后，用户升级加载项时只需要重新下载业务代码那部分；
         * 同时首屏可以并行下载 vendor chunk，缩短冷启动。
         */
        manualChunks(id) {
          if (!id.includes("node_modules")) return undefined;
          if (id.includes("@fluentui")) return "fluent";
          if (id.includes("react-dom") || id.includes("/react/")) return "react";
          return "vendor";
        },
      },
    },
  },
  server: {
    port: 3000,
    strictPort: true,
    https: devHttps(),
    headers: { "Access-Control-Allow-Origin": "*" },
    /*
     * 内置 Skill 的 Markdown 资产随内核迁到 packages/engine/skills/，由 `?raw` 在构建期内联。
     * dev 模式下这些文件位于任务窗格根目录之外，必须显式允许读取仓库根（内含 packages 与 node_modules），
     * 否则 Vite 的 fs 严格模式会拒绝对 packages/engine/skills/*.md 的请求。
     */
    fs: {
      allow: [resolve(__dirname, "../..")],
    },
    /*
     * 把本地服务代理到同源。
     *
     * 为什么必须：任务窗格跑在 https://localhost:3000，而 Gateway / Bridge /
     * PDF Analyzer 都是 http://127.0.0.1:<port>。浏览器把"https 页面请求 http 地址"
     * 判为混合内容并直接拦截——请求根本没发出去，用户看到的是"连不上本地 Gateway"，
     * 而服务其实好好跑着。
     *
     * 走同源代理之后：请求变成 https://localhost:3000/__gw/health，
     * 没有混合内容、没有跨域预检，也不再受 Origin 白名单影响。
     */
    proxy: {
      "/__gw": {
        target: "http://127.0.0.1:5178",
        changeOrigin: false,
        rewrite: (path) => path.replace(/^\/__gw/, ""),
      },
      "/__bridge": {
        target: "http://127.0.0.1:5181",
        changeOrigin: false,
        rewrite: (path) => path.replace(/^\/__bridge/, ""),
      },
      "/__pdf": {
        target: "http://127.0.0.1:5180",
        changeOrigin: false,
        rewrite: (path) => path.replace(/^\/__pdf/, ""),
      },
    },
    watch: {
      /**
       * 忽略编辑器/工具写入时产生的临时文件。
       *
       * 实测事故：某些工具（含 agent 的文件写入）采用"写临时文件再重命名"的原子写，
       * 临时文件形如 .pages.ts.5740.xxxx.tmpdir/pages.ts.tmp。
       * Vite 的 chokidar 会去 watch 这些文件，而它们在被 rename 后立刻消失，
       * Windows 上就会抛 EBUSY 并让**整个 dev server 退出**——
       * 表现为"改了一行代码，开发服务器就没了"。
       */
      ignored: [
        "**/.*.tmpdir/**",
        "**/*.tmp",
        "**/node_modules/**",
        "**/dist/**",
      ],
    },
  },
});
