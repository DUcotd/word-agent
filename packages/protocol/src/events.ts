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
  /**
   * 用户确认外发时**看到的目的地**（Provider 的 baseUrl）。
   *
   * 授权必须与目的地绑定：只给布尔值说不清"发给谁"，
   * 而用户换了一家服务商之后，旧的同意仍然会被当作有效——
   * 它其实从未覆盖过这个新地址。
   */
  vendorConsentTarget?: string;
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
  /** 文档在预览之后发生了变化：按旧下标写入会改错地方，必须重新预览。 */
  | "DocumentChanged"
  | "Internal";

export interface BridgeError {
  code: BridgeErrorCode;
  message: string;
  detail?: unknown;
}
