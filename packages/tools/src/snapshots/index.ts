/**
 * 加密快照存储的独立入口。
 *
 * 为什么单独一个入口而不是塞进主 barrel：这个模块依赖 node:fs / node:os / node:crypto，
 * 只服务于 Node 侧（Gateway、Benchmark、安装后的本地服务）。
 * 任务窗格是浏览器环境，一旦从主 barrel 间接引入它，Vite 打包就会失败。
 */

export * from "./encryptedSnapshotStore.js";
