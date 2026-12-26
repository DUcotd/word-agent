/**
 * 对话域状态分片：消息列表、会话标识/列表、全局 busy 与横幅。
 *
 * 注意：`chat/load` 还要清掉上一轮的待批准计划/工具痕迹——那部分由 plan 分片响应同一动作完成。
 */
import type { AppAction, AppState, ChatEntry } from "../store.js";

export type Banner = { kind: "error" | "warning" | "info"; message: string };

export interface ChatSlice {
  chat: ChatEntry[];
  conversationId: string | null;
  conversationList: Array<{ id: string; title: string; updatedAt: string; messageCount: number }>;
  busy: boolean;
  banner: Banner | null;
}

export const initialChatState: ChatSlice = {
  chat: [],
  conversationId: null,
  conversationList: [],
  busy: false,
  banner: null,
};

export function reduceChat(state: AppState, action: AppAction): AppState {
  switch (action.type) {
    case "chat/add":
      return { ...state, chat: [...state.chat, action.entry] };
    case "chat/append":
      return {
        ...state,
        chat: state.chat.map((entry) =>
          entry.id === action.id ? { ...entry, content: entry.content + action.text } : entry,
        ),
      };
    case "chat/stream":
      return {
        ...state,
        chat: state.chat.map((entry) => (entry.id === action.id ? { ...entry, content: action.content } : entry)),
      };
    case "chat/finish":
      return {
        ...state,
        chat: state.chat.map((entry) =>
          entry.id === action.id
            ? {
                ...entry,
                streaming: false,
                content: action.content ?? entry.content,
                sources: action.sources ?? entry.sources,
                error: action.error ?? entry.error,
              }
            : entry,
        ),
      };
    case "chat/reset":
      return { ...state, chat: [] };
    case "chat/remove":
      return { ...state, chat: state.chat.filter((entry) => entry.id !== action.id) };
    case "chat/load":
      return { ...state, chat: action.entries };
    case "conversation/set":
      return { ...state, conversationId: action.conversationId };
    case "conversation/list":
      return { ...state, conversationList: action.list };
    case "busy/set":
      return { ...state, busy: action.busy };
    case "banner/set":
      return { ...state, banner: action.banner };
    default:
      return state;
  }
}
