/**
 * 极简 i18n：中文优先，缺失 key 回退到中文。
 *
 * 为什么不用 i18next：任务窗格体积敏感（WebView2 冷启动预算 < 2s），
 * 而本项目只需要两种语言、无复数规则、无异步加载，手写 t() 足够且可单测。
 */
import { zhCN, type MessageKey } from "./zh-CN.js";
import { enUS } from "./en-US.js";

export type Locale = "zh-CN" | "en-US";
export type TranslateParams = Record<string, string | number>;

const DICTIONARIES: Record<Locale, Record<string, string>> = {
  "zh-CN": zhCN,
  "en-US": enUS,
};

/** 当前语言。UI 切换语言时调用 setLocale。 */
let currentLocale: Locale = "zh-CN";

export function setLocale(locale: Locale): void {
  currentLocale = locale;
}

export function getLocale(): Locale {
  return currentLocale;
}

/**
 * 取文案并替换 {name} 占位符。
 * 找不到 key 时：先用中文兜底，仍没有则返回 key 本身——绝不返回空串，
 * 因为空串会让 UI 出现"无标签按钮"这种难以定位的缺陷。
 */
export function translate(locale: Locale, key: MessageKey, params?: TranslateParams): string {
  const dict = DICTIONARIES[locale] ?? DICTIONARIES["zh-CN"];
  const template = dict[key] ?? zhCN[key] ?? key;
  if (!params) return template;
  return template.replace(/\{(\w+)\}/g, (match, name: string) => {
    const value = params[name];
    return value === undefined ? match : String(value);
  });
}

/** 绑定当前语言的 t()。组件里直接调用 t("chat.send")。 */
export function t(key: MessageKey, params?: TranslateParams): string {
  return translate(currentLocale, key, params);
}

/** 导出全部 key，用于测试"两种语言 key 集合一致"。 */
export const ALL_MESSAGE_KEYS = Object.keys(zhCN) as MessageKey[];
