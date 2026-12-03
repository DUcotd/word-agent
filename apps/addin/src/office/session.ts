/**
 * OfficeDocumentSession 维护：三版本模型 + 轻量文档指纹。
 *
 * 为什么是三版本（见 development-plan 4.7.4 / 5.4）：
 * 当前事务自己的修改会改变文档，如果只用一个"版本"，AI 的合法写入会让后续步骤
 * 误判为外部变更并中止整个计划。因此 baseVersion（任务开始时）、
 * expectedCurrentVersion（本事务预期）、observedVersion（每次读回）必须分开维护，
 * 只有**无法归因于当前事务**的变化才触发暂停。
 */

import type { OfficeDocumentSession } from "@word-agent/protocol";
import { readDocumentFacts, runInWord } from "./host.js";
import type { DocumentFacts } from "./host.js";
import { hashText, sha256Hex } from "./hash.js";

/** 会话短 ID：任务窗格内唯一即可，不追求全局唯一。 */
function shortId(prefix: string): string {
  const rand = Math.random().toString(36).slice(2, 10);
  return `${prefix}_${rand}`;
}

/**
 * 文档指纹的计算输入。
 * 刻意只用"结构 + 首末段 + 样式集合"：全量读正文在 100 页文档上要几百毫秒，
 * 而指纹只需要能区分"文档是否换了/被大改"，不需要精确到每个字符。
 */
export interface DocumentFingerprintInput {
  paragraphCount: number;
  firstTextHash: string;
  lastTextHash: string;
  styleIds: string[];
}

/**
 * 文档级指纹：对 (段落数, 首段哈希, 末段哈希, 样式集合哈希) 组合哈希。
 * 与 @word-agent/intel 的 documentFingerprint 语义一致，用于与 COM 侧指纹对齐。
 */
export function documentFingerprint(input: DocumentFingerprintInput): string {
  const styleHash = sha256Hex([...input.styleIds].sort().join("\u0000"));
  return `sha256:${sha256Hex(
    [String(input.paragraphCount), input.firstTextHash, input.lastTextHash, styleHash].join("\u0001"),
  )}`;
}

/** 单次 sync 读取到的文档状态。 */
export interface DocumentState {
  paragraphCount: number;
  firstText: string;
  lastText: string;
  styleIds: string[];
  fullName: string | null;
  readOnly: boolean;
}

/**
 * 从 Word 读回一份可用于指纹计算的轻量状态。
 *
 * 这里**只碰 WordApi 1.1 的东西**（body.paragraphs），其余事实一律从 Office.context 取。
 *
 * 为什么：这段代码是"打开侧栏"的第一跳。它只要抛一次 GeneralException，
 * 后面所有降级（重试 / 最小快照 / 正文 XML）就一次都跑不到——
 * 用户看到的"已自动重试并降级，仍然失败"是彻头彻尾的假话。
 * 之前这里 load 了 fullName 与 isReadOnly，两者都是 WordApiDesktop 1.4
 * （仅 Windows 桌面版特定版本提供）；把它们换成 Office.context 之后，
 * 会话建立只依赖最老最稳的那一层 API。
 *
 * styleIds 一直是空数组：原先只 load 了 "items"，从未 load 每项的 nameLocal，
 * 读到的永远是 undefined。既然它从未真正参与过指纹，就不要为了它去
 * 遍历一次样式集合（中文 Word 的样式集合可达数千项，是最容易出问题的一步）。
 * 若将来真要按样式区分指纹，必须显式 load("nameLocal") 再取值。
 */
export async function readDocumentState(facts?: DocumentFacts): Promise<DocumentState> {
  const local = facts ?? readDocumentFacts();
  return runInWord(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items");
    await context.sync();

    const items = paragraphs.items;
    const count = items.length;
    let firstText = "";
    let lastText = "";
    if (count > 0) {
      items[0]!.load("text");
      items[count - 1]!.load("text");
      await context.sync();
      firstText = items[0]!.text ?? "";
      lastText = items[count - 1]!.text ?? "";
    }

    return {
      paragraphCount: count,
      firstText,
      lastText,
      styleIds: [],
      fullName: local.fullName,
      readOnly: local.readOnly,
    };
  });
}

/**
 * 会话状态机。所有写操作前必须满足：
 * observedVersion === expectedCurrentVersion 且 readOnly === false。
 */
export class DocumentSessionTracker {
  private session: OfficeDocumentSession;

  constructor(initial: OfficeDocumentSession) {
    this.session = { ...initial };
  }

  /**
   * 用当前文档状态新建会话（baseVersion = observedVersion = documentHash）。
   *
   * facts 可外部传入：宿主信息在启动时已经取过一次，没必要为了
   * fullName/readOnly 再进一次 Word.run。
   */
  static async create(facts?: DocumentFacts): Promise<DocumentSessionTracker> {
    const state = await readDocumentState(facts);
    const fingerprint = documentFingerprint({
      paragraphCount: state.paragraphCount,
      firstTextHash: hashText(state.firstText),
      lastTextHash: hashText(state.lastText),
      styleIds: state.styleIds,
    });
    const now = new Date().toISOString();
    return new DocumentSessionTracker({
      sessionId: shortId("s"),
      officeDocumentId: state.fullName ?? shortId("d"),
      documentHash: fingerprint,
      baseVersion: fingerprint,
      expectedCurrentVersion: fingerprint,
      observedVersion: fingerprint,
      fullName: state.fullName,
      readOnly: state.readOnly,
      lastValidatedAt: now,
    });
  }

  get current(): OfficeDocumentSession {
    return { ...this.session };
  }

  /** 每次 sync 后重算指纹。返回是否发生了变化，供 UI 提示"文档已变化"。 */
  async refresh(): Promise<{ session: OfficeDocumentSession; changed: boolean; previousVersion: string }> {
    const previousVersion = this.session.observedVersion;
    const state = await readDocumentState();
    const fingerprint = documentFingerprint({
      paragraphCount: state.paragraphCount,
      firstTextHash: hashText(state.firstText),
      lastTextHash: hashText(state.lastText),
      styleIds: state.styleIds,
    });
    this.session = {
      ...this.session,
      documentHash: fingerprint,
      observedVersion: fingerprint,
      fullName: state.fullName,
      readOnly: state.readOnly,
      lastValidatedAt: new Date().toISOString(),
    };
    return { session: this.current, changed: fingerprint !== previousVersion, previousVersion };
  }

  /**
   * 当前事务成功写入并验证后调用：把 expectedCurrentVersion 推进到 observedVersion。
   * 这正是"自身修改不应让计划失效"的实现点。
   */
  commitOwnChange(): OfficeDocumentSession {
    this.session = {
      ...this.session,
      expectedCurrentVersion: this.session.observedVersion,
      lastValidatedAt: new Date().toISOString(),
    };
    return this.current;
  }

  /** 开始新任务：baseVersion 与 expected 都对齐到当前 observed。 */
  beginTask(): OfficeDocumentSession {
    this.session = { ...this.session, baseVersion: this.session.observedVersion, expectedCurrentVersion: this.session.observedVersion };
    return this.current;
  }

  /**
   * 写前校验。返回 blocked 原因而不是抛异常，让调用方决定是提示用户还是拒绝执行。
   * 判定顺序与 Policy Engine 一致：只读 → 版本不一致。
   */
  checkWritable(): { ok: true } | { ok: false; code: "DocumentReadOnly" | "DocumentChanged"; message: string } {
    if (this.session.readOnly) {
      return { ok: false, code: "DocumentReadOnly", message: "当前文档为只读，无法写入" };
    }
    if (this.session.observedVersion !== this.session.expectedCurrentVersion) {
      return {
        ok: false,
        code: "DocumentChanged",
        message: `文档在计划执行期间发生变化（预期 ${this.session.expectedCurrentVersion}，实际 ${this.session.observedVersion}），请重新计划`,
      };
    }
    return { ok: true };
  }
}

/** 从 Office 宿主信息直接构造一个未验证的会话（UI 首屏用，后续 refresh 补全）。 */
export function createPlaceholderSession(input: {
  fullName: string | null;
  readOnly: boolean;
  documentHash?: string;
}): OfficeDocumentSession {
  const now = new Date().toISOString();
  const version = input.documentHash ?? "sha256:pending";
  return {
    sessionId: shortId("s"),
    officeDocumentId: input.fullName ?? shortId("d"),
    documentHash: version,
    baseVersion: version,
    expectedCurrentVersion: version,
    observedVersion: version,
    fullName: input.fullName,
    readOnly: input.readOnly,
    lastValidatedAt: now,
  };
}
