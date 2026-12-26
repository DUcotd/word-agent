/**
 * 文档域状态分片：宿主信息、文档会话、能力矩阵、快照与运行时 tracker/index。
 *
 * 只负责本域动作；未命中动作原样返回 state（保持引用不变）。根 reducer 依次调用各分片。
 */
import type { CapabilityMatrix, DocumentSnapshot, NodeLookup, OfficeDocumentSession } from "@word-agent/protocol";
import type { OfficeHostInfo } from "../../office/host.js";
import type { DocumentSessionTracker } from "../../office/session.js";
import type { AppAction, AppState } from "../store.js";

export interface DocumentSlice {
  host: OfficeHostInfo | null;
  session: OfficeDocumentSession | null;
  capabilityMatrix: CapabilityMatrix | null;
  snapshot: DocumentSnapshot | null;
  snapshotWarnings: string[];
  sessionTracker: DocumentSessionTracker | null;
  documentIndex: NodeLookup | null;
}

export const initialDocumentState: DocumentSlice = {
  host: null,
  session: null,
  capabilityMatrix: null,
  snapshot: null,
  snapshotWarnings: [],
  sessionTracker: null,
  documentIndex: null,
};

export function reduceDocument(state: AppState, action: AppAction): AppState {
  switch (action.type) {
    case "host/set":
      return { ...state, host: action.host };
    case "session/set":
      return { ...state, session: action.session };
    case "capabilities/set":
      return { ...state, capabilityMatrix: action.matrix };
    case "snapshot/set":
      return { ...state, snapshot: action.snapshot, snapshotWarnings: action.warnings };
    case "runtime/set":
      return {
        ...state,
        sessionTracker: action.sessionTracker !== undefined ? action.sessionTracker : state.sessionTracker,
        documentIndex: action.documentIndex !== undefined ? action.documentIndex : state.documentIndex,
      };
    default:
      return state;
  }
}
