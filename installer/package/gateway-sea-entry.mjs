/**
 * Gateway 的 SEA / bundle 入口。
 *
 * 为什么不直接用 apps/gateway/src/server.ts 当入口：server.ts 末尾有
 * `if (isEntryPoint())` 守卫，它靠 process.argv[1] 与 import.meta.url 比较来
 * 判断"是否被直接执行"。在 Node SEA 里 import.meta.url 指向的是注入后的 exe，
 * 两者永不相等，结果就是"进程正常退出、什么都没启动"——这种静默失败最难排查。
 * 因此 SEA 用这个显式入口，无条件启动服务。
 */
import { startServer } from "../../apps/gateway/dist/server.js";

startServer()
  .then(({ url }) => {
    process.stdout.write(`Word Agent Gateway listening on ${url}\n`);
  })
  .catch((error) => {
    process.stderr.write(`Gateway 启动失败：${error instanceof Error ? error.message : String(error)}\n`);
    process.exitCode = 1;
  });
