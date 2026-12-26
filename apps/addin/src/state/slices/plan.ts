/**
 * 计划与执行域状态分片：待批准计划、授权哈希、执行进度、工具痕迹、操作记录。
 */
import type { EditPlan } from "@word-agent/protocol";
import type { AppAction, AppState, OperationLogEntry, ToolTraceEntry } from "../store.js";

export interface PlanExecution {
  status: "idle" | "running" | "done" | "failed";
  message?: string;
  appliedCount?: number;
  undoSteps?: number;
  warnings?: string[];
  verificationFailures?: string[];
}

export interface PlanSlice {
  pendingPlan: EditPlan | null;
  approvedPlanHash: string | null;
  planExecution: PlanExecution | null;
  toolTrace: ToolTraceEntry[];
  operationLog: OperationLogEntry[];
}

export const initialPlanState: PlanSlice = {
  pendingPlan: null,
  approvedPlanHash: null,
  planExecution: null,
  toolTrace: [],
  operationLog: [],
};

export function reducePlan(state: AppState, action: AppAction): AppState {
  switch (action.type) {
    case "chat/load":
      // 载入历史会话时，上一轮现场（待批准计划/授权/执行结果/工具痕迹）必须一起清掉。
      return { ...state, pendingPlan: null, approvedPlanHash: null, planExecution: null, toolTrace: [] };
    case "plan/propose":
      // 新计划 = 旧授权失效，且旧执行结果必须清掉，否则绿色结果条会挂在新计划上。
      return { ...state, pendingPlan: action.plan, approvedPlanHash: null, planExecution: null };
    case "plan/approve":
      return { ...state, approvedPlanHash: action.planHash };
    case "plan/clear":
      return { ...state, pendingPlan: null, approvedPlanHash: null, planExecution: null };
    case "plan/execution":
      return { ...state, planExecution: action.patch };
    case "trace/clear":
      return { ...state, toolTrace: [] };
    case "trace/start":
      return { ...state, toolTrace: [...state.toolTrace, action.entry] };
    case "trace/finish":
      return {
        ...state,
        toolTrace: state.toolTrace.map((entry) =>
          entry.id === action.id
            ? {
                ...entry,
                status: action.status ?? (action.result.ok ? "ok" : "error"),
                result: action.result,
                durationMs: action.durationMs,
                ...(action.truncated ? { truncated: action.truncated } : {}),
                ...(action.injection ? { injection: action.injection } : {}),
              }
            : entry,
        ),
      };
    case "log/load":
      return { ...state, operationLog: action.entries };
    case "log/add":
      return { ...state, operationLog: [action.entry, ...state.operationLog] };
    case "log/update":
      return {
        ...state,
        operationLog: state.operationLog.map((entry) =>
          entry.txId === action.txId ? { ...entry, ...action.patch } : entry,
        ),
      };
    default:
      return state;
  }
}
