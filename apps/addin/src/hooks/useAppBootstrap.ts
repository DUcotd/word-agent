/**
 * 任务窗格启动 hook。
 *
 * 为什么用 hook 而不是把副作用留在 App.tsx：App 只负责“组合 + 渲染”，
 * 这里把 React 生命周期（挂载一次、卸载取消、依赖变化重跑）与 AppController 的
 * 纯编排接起来：
 * - 挂载：读设置 → 写宿主/占位会话 → 后台探测能力矩阵与撤销 API → 后台建立会话/快照/索引；
 * - 卸载：取消所有后台回调（通过闭包 cancelled 标志），避免已卸载组件派发旧结果；
 * - 返回给界面的事件回调（重建视图、撤销/重做后、快照恢复后、读取对话上下文、地图定位）。
 *
 * 所有 Office.js / localStorage / Word.run 调用都在 AppController 里；
 * 这个文件只依赖 React 与 store 的 dispatch/selector。
 */
import { useCallback, useEffect, useState } from "react";
import type { DocumentTurn } from "../agent/documentChat.js";
import { appController, type AppController } from "../controllers/appController.js";
import type { OfficeHostInfo } from "../office/host.js";
import { selectSessionTracker, useAppDispatch, useAppSelector } from "../state/store.js";

/** useAppBootstrap 暴露给 App 的状态与事件。 */
export interface AppBootstrap {
  /** 撤销/重做 API 是否同时可用；探测完成前为 false（失败关闭）。 */
  undoAvailable: boolean;
  /** 文档改动后重建快照与索引。 */
  rebuildDocumentView: () => Promise<void>;
  /** 撤销/重做后清计划并重建视图。 */
  handleAfterUndoRedo: () => Promise<void>;
  /** 从快照恢复后清计划、重置会话、重建视图并提示。 */
  handleAfterRestore: () => Promise<void>;
  /** 读取一轮对话所需的文档上下文（供 ChatPanel 的 readDocument 端口）。 */
  readChatDocument: (signal?: AbortSignal) => Promise<DocumentTurn>;
  /** 文档地图点击节点：定位到对应段落。 */
  revealDocumentNode: (anchorId: string) => Promise<void>;
}

/**
 * 启动任务窗格并返回界面需要的事件回调。
 *
 * @param host 宿主信息（由 main.tsx 在 Office.onReady 之后传入）
 * @param controller 启动控制器；测试可注入假实现，生产使用共享单例
 */
export function useAppBootstrap(
  host: OfficeHostInfo,
  controller: AppController = appController,
): AppBootstrap {
  const dispatch = useAppDispatch();
  const sessionTracker = useAppSelector(selectSessionTracker);
  /**
   * 撤销 API 是否可用。
   * 默认 false（失败关闭）：在探测完成前不让用户点一个可能什么都不做的按钮。
   */
  const [undoAvailable, setUndoAvailable] = useState(false);

  /*
   * 从存储里读回设置。
   *
   * 这一步之前**完全缺失**：INITIAL_STATE.settings 直接用了 DEFAULT_SETTINGS，
   * 而 loadSettings() 只在 OperationLog 里被调用过一次（只为拿 gatewayUrl）。
   *
   * 后果：用户填好的 Gateway 地址、token、Provider、模型，关掉 Word 再打开就没了。
   * 他每次都得重新填一遍，而界面从不提示"这些本来应该记住"。
   *
   * 只跑一次（空依赖）：后续的修改由设置面板 dispatch 到 store。
   */
  useEffect(() => {
    controller.loadSettings(dispatch);
  }, [controller, dispatch]);

  // 写入宿主信息、占位会话与连接问题横幅。
  useEffect(() => {
    controller.initHost(dispatch, host);
  }, [controller, dispatch, host]);

  // 后台探测要求集并建立能力矩阵（仅 Word 宿主；纯本地、零副作用）。
  useEffect(() => {
    if (!host.isWord) return;
    let cancelled = false;
    void controller.probeCapabilities(dispatch, host, () => cancelled);
    return () => {
      cancelled = true;
    };
  }, [controller, dispatch, host]);

  // 后台建立真实会话与索引：不阻塞首屏，失败只提示不白屏。
  useEffect(() => {
    if (!host.isWord) return;
    let cancelled = false;
    void controller.loadDocumentView(dispatch, host, () => cancelled);
    return () => {
      cancelled = true;
    };
  }, [controller, dispatch, host]);

  // 探测 Word 是否暴露 Document.undo/redo（WordApiDesktop 1.4）。
  // 只做 typeof 检查，不调用，因此对文档零副作用。
  useEffect(() => {
    if (!host.isWord) return;
    let cancelled = false;
    void controller.detectUndoSupport(host).then((available) => {
      if (!cancelled) setUndoAvailable(available);
    });
    return () => {
      cancelled = true;
    };
  }, [controller, host]);

  const rebuildDocumentView = useCallback(
    () => controller.rebuildDocumentView(dispatch, sessionTracker),
    [controller, dispatch, sessionTracker],
  );

  const handleAfterUndoRedo = useCallback(
    () => controller.afterUndoRedo(dispatch, sessionTracker),
    [controller, dispatch, sessionTracker],
  );

  const handleAfterRestore = useCallback(
    () => controller.afterRestore(dispatch, sessionTracker),
    [controller, dispatch, sessionTracker],
  );

  const readChatDocument = useCallback(
    (signal?: AbortSignal) => controller.readChatDocument(dispatch, host, sessionTracker, signal),
    [controller, dispatch, host, sessionTracker],
  );

  const revealDocumentNode = useCallback(
    (anchorId: string) => controller.revealDocumentNode(dispatch, anchorId),
    [controller, dispatch],
  );

  return {
    undoAvailable,
    rebuildDocumentView,
    handleAfterUndoRedo,
    handleAfterRestore,
    readChatDocument,
    revealDocumentNode,
  };
}
