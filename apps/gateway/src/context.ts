/**
 * 请求上下文类型。
 *
 * 单独成文件是为了打断 server.ts ↔ routes/* 的导入环：路由只需要类型，
 * 而 server.ts 需要在运行时构造这些对象；把类型放在叶子模块，两边都能安全引用。
 */

import type { GatewayConfig } from "./config.ts";
import type { Logger } from "./logging/logger.ts";
import type { OpenAiCompatibleClient } from "./providers/openaiClient.ts";
import type { SecretStore } from "./providers/secrets.ts";
import type { ProviderStore } from "./providers/store.ts";
import type { SessionStore } from "./sessions/store.ts";
import type { TokenBucket } from "./limits/rateLimiter.ts";
import type { RequestRegistry } from "./limits/timeout.ts";

export interface GatewayContext {
  config: GatewayConfig;
  logger: Logger;
  providers: ProviderStore;
  secrets: SecretStore;
  sessions: SessionStore;
  registry: RequestRegistry;
  client: OpenAiCompatibleClient;
  limiter: TokenBucket | null;
  token: string;
  now: () => Date;
  /** 进程启动时间戳，/health 用它算 uptime。 */
  startedAt: number;
}
