/** 任务窗格 ⇄ Gateway ⇄ Bridge 之间的事件与消息协议。 */

export type ChatRole = "system" | "user" | "assistant" | "tool";

export interface ChatMessage {
  role: ChatRole;
  content: string | ChatContentPart[];
  name?: string;
  toolCallId?: string;
  toolCalls?: ToolCall[];
}

export interface ChatContentPart {
  type: "text" | "image";
  text?: string;
  /** data URL，仅视觉输入使用。 */
  imageUrl?: string;
}

export interface ToolCall {
  id: string;
  name: string;
  arguments: string;
}

export type StreamEvent =
  | { type: "start"; requestId: string; model: string }
  | { type: "delta"; requestId: string; text: string }
  | { type: "tool-call"; requestId: string; call: ToolCall }
  | { type: "usage"; requestId: string; promptTokens: number; completionTokens: number }
  | { type: "error"; requestId: string; code: string; message: string; retryable: boolean }
  | { type: "done"; requestId: string; finishReason: string };

export interface ChatRequest {
  requestId: string;
  providerId: string;
  model: string;
  messages: ChatMessage[];
  tools?: { name: string; description: string; parameters: unknown }[];
  temperature?: number;
  maxTokens?: number;
  stream?: boolean;
  /** 供应商授权确认（数据外发）。 */
  vendorConsent?: boolean;
}

/** 本地桥健康检查响应。 */
export interface BridgeHealth {
  ok: boolean;
  version: string;
  wordVersion: string | null;
  wordBuild: string | null;
  staThread: boolean;
  uptimeMs: number;
  documentCount: number;
}

export interface BridgeSessionInfo {
  documentId: string;
  fullName: string | null;
  saved: boolean;
  readOnly: boolean;
  windowHwnd?: string;
  wordInstanceId: string;
  paragraphCount: number;
  fingerprint: string;
}

export type BridgeErrorCode =
  | "Unauthorized"
  | "AmbiguousDocument"
  | "DocumentNotFound"
  | "ComTimeout"
  | "WordBusy"
  | "InvalidRequest"
  | "Internal";

export interface BridgeError {
  code: BridgeErrorCode;
  message: string;
  detail?: unknown;
}
