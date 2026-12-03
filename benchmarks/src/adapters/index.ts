/**
 * 适配器工厂。
 *
 * 只注册真实宿主：任何"假目标"都不应出现在 benchmark 里，
 * 否则报告无法区分"真机通过"和"假目标通过"。
 */

import type { TargetAdapter } from "../types.ts";
import { WordHostAdapter } from "./wordHost.ts";

export type TargetName = "word-host";

export interface CreateAdapterOptions {
  baseUrl?: string;
  token?: string;
  fetchImpl?: typeof fetch;
}

/** 按名称创建适配器；未知名称直接抛错，避免静默降级到某个默认实现。 */
export function createAdapter(name: TargetName, options: CreateAdapterOptions = {}): TargetAdapter {
  switch (name) {
    case "word-host":
      return new WordHostAdapter(options);
    default:
      throw new Error(`未知的 benchmark 目标：${String(name)}`);
  }
}

export { WordHostAdapter };
