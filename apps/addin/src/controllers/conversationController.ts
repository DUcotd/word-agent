/**
 * 历史会话控制器。
 *
 * 为什么单独成文件：ConversationList 之前直接 import sessionStore 并调用
 * listSessions / loadMessages / loadOperations / renameSession / deleteSession /
 * purgeAllSessions，组件既承担渲染又承担 IndexedDB 编排，DOM 测试只能连真库。
 * M3 把这些 I/O、存储结构到 store 动作的映射、以及“删除当前会话要清空聊天区”
 * 之类的联动全部收进这里；组件只负责显示与触发。
 *
 * 控制器方法返回 ConversationOutcome 而不是直接改组件 state：
 * - ok 决定组件是否关闭重命名输入框 / 清除确认对话框；
 * - notice 为 undefined 表示保持原提示不变，为 null 表示清除提示。
 * 这样“刷新成功不清空旧提示”“打开成功后清除提示”等既有行为保持不变。
 */
import type { Dispatch } from "react";
import { t } from "../i18n/index.js";
import {
  deleteSession,
  listSessions,
  loadMessages,
  loadOperations,
  purgeAllSessions,
  renameSession,
  type StoredMessage,
  type StoredOperation,
  type StoredSession,
} from "../state/sessionStore.js";
import type { AppAction, AppState, ChatEntry, OperationLogEntry } from "../state/store.js";

type AppDispatch = Dispatch<AppAction>;

/** 历史面板顶部的提示条（成功或失败）。 */
export interface ConversationNotice {
  kind: "success" | "error";
  text: string;
}

/** 一次历史操作的返回值：是否成功 + 需要展示/清除的提示。 */
export interface ConversationOutcome {
  ok: boolean;
  /** undefined = 保持原提示；null = 清除提示；对象 = 展示该提示。 */
  notice?: ConversationNotice | null;
}

/** IndexedDB 端口（测试可替换）。 */
export interface ConversationControllerDeps {
  listSessions: typeof listSessions;
  loadMessages: typeof loadMessages;
  loadOperations: typeof loadOperations;
  renameSession: typeof renameSession;
  deleteSession: typeof deleteSession;
  purgeAllSessions: typeof purgeAllSessions;
}

const defaultConversationDeps: ConversationControllerDeps = {
  listSessions,
  loadMessages,
  loadOperations,
  renameSession,
  deleteSession,
  purgeAllSessions,
};

/** 历史列表只保留展示需要的四个字段，不把 documentId 等内部字段带进 store。 */
export function toConversationListItems(sessions: StoredSession[]): AppState["conversationList"] {
  return sessions.map((s) => ({ id: s.id, title: s.title, updatedAt: s.updatedAt, messageCount: s.messageCount }));
}

/** 持久化消息 → 聊天区条目（保留 errorCode/errorMessage 的错误展示）。 */
export function toChatEntries(sessionId: string, messages: StoredMessage[]): ChatEntry[] {
  return messages.map((m, index) => ({
    id: `${sessionId}_${m.seq}_${index}`,
    role: m.role,
    content: m.content,
    createdAt: m.createdAt,
    ...(m.errorCode ? { error: { code: m.errorCode, message: m.errorMessage ?? "" } } : {}),
  }));
}

/**
 * 持久化操作记录 → 操作日志条目。
 *
 * 为什么必须逐字段映射而不是直接展开：StoredOperation 里 verificationPassed 是布尔值，
 * 而界面要的是 VerificationResult；缺字段时宁可保守（例如 undoAvailable 由 operationCount
 * 推导、verificationPassed === false 才显示失败），也不能把存储里的历史形状直接漏给 UI。
 */
export function toOperationLogEntries(operations: StoredOperation[]): OperationLogEntry[] {
  return operations.map((op) => ({
    txId: op.txId,
    planId: op.planId,
    status: op.status as OperationLogEntry["status"],
    startedAt: op.startedAt,
    ...(op.finishedAt ? { finishedAt: op.finishedAt } : {}),
    operationCount: op.operationCount,
    ...(op.undoSteps !== undefined ? { undoSteps: op.undoSteps } : {}),
    undoAvailable: op.operationCount > 0,
    ...(op.snapshotId ? { snapshotId: op.snapshotId } : {}),
    ...(op.snapshotDocumentId ? { snapshotDocumentId: op.snapshotDocumentId } : {}),
    ...(op.documentId ? { documentId: op.documentId } : {}),
    ...(op.documentVersion ? { documentVersion: op.documentVersion } : {}),
    ...(op.warnings ? { warnings: op.warnings } : {}),
    ...(op.partialWrite ? { partialWrite: true } : {}),
    ...(op.writeUncertain ? { writeUncertain: true } : {}),
    ...(op.changedTargets && op.changedTargets.length > 0 ? { changedTargets: op.changedTargets } : {}),
    ...(op.verificationPassed === false
      ? { verification: { passed: false, level: "content" as const, checks: [], warnings: [], rollbackRecommended: false } }
      : {}),
  }));
}

/** 历史会话面板的控制器接口。 */
export interface ConversationController {
  /** 进入面板时自动加载一次；失败保持空列表、不打断其它面板。 */
  loadInitial(dispatch: AppDispatch): Promise<void>;
  /** 手动刷新列表；失败时给出“读取历史失败”提示。 */
  refreshList(dispatch: AppDispatch): Promise<ConversationOutcome>;
  /** 打开一份历史会话：载入消息与操作记录，并切换当前会话 ID。 */
  open(dispatch: AppDispatch, id: string): Promise<ConversationOutcome>;
  /** 重命名并刷新列表；失败时保留输入框内容。 */
  rename(dispatch: AppDispatch, id: string, title: string): Promise<ConversationOutcome>;
  /** 删除会话；删除的是当前会话时清空聊天区与当前会话 ID。 */
  remove(dispatch: AppDispatch, id: string, currentConversationId: string | null): Promise<ConversationOutcome>;
  /** 一键清除全部历史（调用方需已完成二次确认）。 */
  purge(dispatch: AppDispatch): Promise<ConversationOutcome>;
  /** 新建会话：清空聊天区并解除当前会话绑定（不删除任何历史）。 */
  startNew(dispatch: AppDispatch): void;
}

/** 创建历史会话控制器；测试可注入假 IndexedDB 端口。 */
export function createConversationController(
  overrides: Partial<ConversationControllerDeps> = {},
): ConversationController {
  const d: ConversationControllerDeps = { ...defaultConversationDeps, ...overrides };

  const refreshList = async (dispatch: AppDispatch): Promise<ConversationOutcome> => {
    try {
      const list = await d.listSessions();
      dispatch({ type: "conversation/list", list: toConversationListItems(list) });
      return { ok: true };
    } catch (error) {
      return {
        ok: false,
        notice: { kind: "error", text: t("history.loadFailed", { message: (error as Error).message }) },
      };
    }
  };

  return {
    async loadInitial(dispatch) {
      try {
        const list = await d.listSessions();
        dispatch({ type: "conversation/list", list: toConversationListItems(list) });
      } catch {
        // 读取失败时列表保持为空，不阻断其他面板。
      }
    },

    refreshList,

    async open(dispatch, id) {
      try {
        const messages = await d.loadMessages(id);
        dispatch({ type: "chat/load", entries: toChatEntries(id, messages) });
        /*
         * 一并读回这份会话的操作记录。
         *
         * 用户点开一条历史会话，想看的不只是"当时聊了什么"，
         * 还有"当时改了文档的哪些地方、改对了没有"——
         * 而那部分在操作记录里，之前只存在于内存，关掉侧栏就没了。
         */
        try {
          const operations = await d.loadOperations(id);
          dispatch({ type: "log/load", entries: toOperationLogEntries(operations) });
        } catch {
          // 记录读失败不阻断会话打开：聊天内容才是用户此刻要看的。
        }
        dispatch({ type: "conversation/set", conversationId: id });
        return { ok: true, notice: null };
      } catch (error) {
        return {
          ok: false,
          notice: { kind: "error", text: t("history.openFailed", { message: (error as Error).message }) },
        };
      }
    },

    async rename(dispatch, id, title) {
      try {
        await d.renameSession(id, title);
        /*
         * 重命名本身成功后输入框即可关闭；列表刷新失败只提示“读取历史失败”，
         * 不能让已经生效的重命名看起来像失败了（因此这里 ok 仍为 true）。
         */
        const refreshed = await refreshList(dispatch);
        return { ok: true, ...(refreshed.notice ? { notice: refreshed.notice } : {}) };
      } catch (error) {
        return {
          ok: false,
          notice: { kind: "error", text: t("history.renameFailed", { message: (error as Error).message }) },
        };
      }
    },

    async remove(dispatch, id, currentConversationId) {
      try {
        await d.deleteSession(id);
        // 删掉的正是当前会话时，清空聊天区——否则用户还在看一份已经不存在的记录。
        if (currentConversationId === id) {
          dispatch({ type: "chat/reset" });
          dispatch({ type: "conversation/set", conversationId: null });
        }
        const refreshed = await refreshList(dispatch);
        return { ok: true, ...(refreshed.notice ? { notice: refreshed.notice } : {}) };
      } catch (error) {
        return {
          ok: false,
          notice: { kind: "error", text: t("history.deleteFailed", { message: (error as Error).message }) },
        };
      }
    },

    async purge(dispatch) {
      try {
        await d.purgeAllSessions();
        dispatch({ type: "chat/reset" });
        dispatch({ type: "conversation/set", conversationId: null });
        dispatch({ type: "conversation/list", list: [] });
        return { ok: true, notice: { kind: "success", text: t("history.purged") } };
      } catch (error) {
        return {
          ok: false,
          notice: { kind: "error", text: t("history.purgeFailed", { message: (error as Error).message }) },
        };
      }
    },

    startNew(dispatch) {
      dispatch({ type: "chat/reset" });
      dispatch({ type: "conversation/set", conversationId: null });
    },
  };
}

/** 生产环境共享的历史会话控制器。 */
export const conversationController: ConversationController = createConversationController();
