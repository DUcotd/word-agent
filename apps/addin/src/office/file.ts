/**
 * getFileAsync 切片收集。
 *
 * 为什么必须切片：Office.js 单次返回的 Slice 上限是 4MB，且同时最多两个 File 对象
 * 常驻内存（见 Office.File.closeAsync 的文档）。不主动 close 会让第二次导出直接失败。
 * 因此这里既做切片收集，也做超时/取消与强制关闭。
 */

import { normalizeOfficeError, OfficeCallError } from "./errors.js";

/** 导出的文件类型。Pdf 用于版面验证，Compressed 用于 docx 快照。 */
export type ExportFileType = "pdf" | "compressed";

export interface CollectFileOptions {
  /** 超时（毫秒）。大文档导出 PDF 可能超过 10s，默认给 30s。 */
  timeoutMs?: number;
  /** 取消信号。取消时仍会尝试 closeAsync，避免泄漏 File 句柄。 */
  signal?: AbortSignal;
  onProgress?: (done: number, total: number) => void;
}

export interface CollectedFile {
  kind: ExportFileType;
  data: Uint8Array;
  sliceCount: number;
  byteSize: number;
  durationMs: number;
}

function fileTypeOf(kind: ExportFileType): Office.FileType {
  return kind === "pdf" ? Office.FileType.Pdf : Office.FileType.Compressed;
}

/** 把 Slice.data（可能是 ArrayBuffer 或 number[]）统一成 Uint8Array。 */
export function toUint8Array(data: unknown): Uint8Array {
  if (data instanceof Uint8Array) return data;
  if (data instanceof ArrayBuffer) return new Uint8Array(data);
  if (Array.isArray(data)) return Uint8Array.from(data as number[]);
  if (data && typeof data === "object" && "byteLength" in (data as Record<string, unknown>)) {
    const view = data as ArrayBufferView;
    return new Uint8Array(view.buffer, view.byteOffset, view.byteLength);
  }
  throw new OfficeCallError("InvalidArgument", "无法识别的文件切片数据类型");
}

/** 拼接多个切片。 */
export function concatSlices(slices: Uint8Array[]): Uint8Array {
  const total = slices.reduce((sum, s) => sum + s.byteLength, 0);
  const out = new Uint8Array(total);
  let offset = 0;
  for (const slice of slices) {
    out.set(slice, offset);
    offset += slice.byteLength;
  }
  return out;
}

function getSliceAsync(file: Office.File, index: number): Promise<Office.Slice> {
  return new Promise((resolve, reject) => {
    try {
      file.getSliceAsync(index, (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
        else reject(new OfficeCallError("GeneralException", `读取切片 ${index} 失败：${result.error?.message ?? "未知错误"}`));
      });
    } catch (error) {
      reject(error);
    }
  });
}

function closeFileAsync(file: Office.File): Promise<void> {
  return new Promise((resolve) => {
    try {
      file.closeAsync(() => resolve());
    } catch {
      resolve();
    }
  });
}

/**
 * 导出当前文档为 PDF 或 Compressed(docx)，收集全部切片。
 *
 * 失败时一定 closeAsync：否则 Word 会认为还有两个文件对象被占用，
 * 后续任何导出都会以 "more than two documents" 失败——这类问题在诊断页上极难定位。
 */
export async function collectDocumentFile(
  kind: ExportFileType,
  options: CollectFileOptions = {},
): Promise<CollectedFile> {
  const timeoutMs = options.timeoutMs ?? 30_000;
  const startedAt = Date.now();

  if (options.signal?.aborted) {
    throw new OfficeCallError("RequestAborted", "导出已被取消");
  }

  let file: Office.File | null = null;
  try {
    file = await new Promise<Office.File>((resolve, reject) => {
      const timer = setTimeout(() => reject(new OfficeCallError("Timeout", `getFileAsync 超时（${timeoutMs}ms）`)), timeoutMs);
      const onAbort = () => {
        clearTimeout(timer);
        reject(new OfficeCallError("RequestAborted", "导出已被取消"));
      };
      options.signal?.addEventListener("abort", onAbort, { once: true });
      try {
        Office.context.document.getFileAsync(fileTypeOf(kind), (result) => {
          clearTimeout(timer);
          options.signal?.removeEventListener("abort", onAbort);
          if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
          else {
            const code = result.error?.code;
            reject(
              new OfficeCallError(
                code === undefined ? "GeneralException" : "GeneralException",
                `getFileAsync(${kind}) 失败：${result.error?.message ?? "未知错误"}`,
                String(code ?? ""),
              ),
            );
          }
        });
      } catch (error) {
        clearTimeout(timer);
        options.signal?.removeEventListener("abort", onAbort);
        reject(error);
      }
    });

    const sliceCount = file.sliceCount;
    const slices: Uint8Array[] = [];
    for (let i = 0; i < sliceCount; i += 1) {
      if (options.signal?.aborted) {
        throw new OfficeCallError("RequestAborted", "导出在切片读取过程中被取消");
      }
      const slice = await getSliceAsync(file, i);
      slices.push(toUint8Array(slice.data));
      options.onProgress?.(i + 1, sliceCount);
    }

    const data = concatSlices(slices);
    return {
      kind,
      data,
      sliceCount,
      byteSize: data.byteLength,
      durationMs: Date.now() - startedAt,
    };
  } catch (error) {
    const normalized = normalizeOfficeError(error);
    if (error instanceof OfficeCallError) throw error;
    throw new OfficeCallError(normalized.code, normalized.message, normalized.detail);
  } finally {
    // 无论成功失败都要释放：Word 同时最多允许两个 File 对象。
    if (file) await closeFileAsync(file);
  }
}

/**
 * 统计 PDF 页数（不依赖 PDF 库）。
 *
 * 为什么手写：任务窗格不允许引入 PDF 解析库（体积 + 许可），而 Phase 0 只需要页数。
 * 用 `/Type /Page` 计数是常见做法，但会漏掉对象流压缩的 PDF，因此同时统计
 * `/Count` 兜底；两者不一致时取较大值并在报告里标注"待 PyMuPDF 复核"。
 */
export function countPdfPages(data: Uint8Array): number | null {
  const text = new TextDecoder("latin1").decode(data);
  let pageObjects = 0;
  const pageRe = /\/Type\s*\/Page[^s]/g;
  while (pageRe.exec(text) !== null) pageObjects += 1;

  let declaredCount = 0;
  const countRe = /\/Type\s*\/Pages[\s\S]{0,200}?\/Count\s+(\d+)/g;
  let m: RegExpExecArray | null;
  while ((m = countRe.exec(text)) !== null) {
    declaredCount = Math.max(declaredCount, Number(m[1]));
  }

  const best = Math.max(pageObjects, declaredCount);
  return best > 0 ? best : null;
}

/** 判断 Compressed 快照是否是合法 zip（docx 的 PK 头）。 */
export function looksLikeDocx(data: Uint8Array): boolean {
  return data.byteLength > 4 && data[0] === 0x50 && data[1] === 0x4b;
}

/** 在 zip 中央目录里找条目名，用于检查快照是否真的带上了图片/批注等部件。 */
export function listZipEntries(data: Uint8Array): string[] {
  const text = new TextDecoder("latin1").decode(data);
  const names: string[] = [];
  const re = /(word\/[A-Za-z0-9_\-./]+\.(?:xml|rels|bin))/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    if (!names.includes(m[1]!)) names.push(m[1]!);
  }
  return names;
}
