/**
 * 设置域状态分片。
 *
 * 迁移前这里还维护一份当前 runMode，但没有任何组件读取它（运行模式由聊天面板本地状态决定）；
 * M3 删掉这份死状态，以及 Settings 里从未被读取的 runModeDefault；只保留真正持久且生效的设置。
 */
import type { Settings } from "../settings.js";
import type { AppAction, AppState } from "../store.js";

export interface SettingsSlice {
  settings: Settings;
}

export function reduceSettings(state: AppState, action: AppAction): AppState {
  switch (action.type) {
    case "settings/set":
      return { ...state, settings: action.settings };
    default:
      return state;
  }
}
