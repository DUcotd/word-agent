/**
 * 最后一级读取：绕开 Word 对象模型，直接取 .docx 字节。
 *
 * 为什么需要：`body.paragraphs` 与 `body.getOoxml()` 都走 Office.js 的 OOXML 对象模型，
 * 当那个模型在这份文档上罢工时（GeneralException），它们会一起失败。
 * `Office.context.document.getFileAsync` 走的是**完全不同的通道**——
 * 由 WEF 直接把 .docx 切成若干片传过来，不经过任何 Word 对象。
 *
 * 代价是要自己解 ZIP。WebView2 是 Chromium，自带 `DecompressionStream("deflate-raw")`，
 * 因此不需要引入任何压缩库。
 *
 * 这条路径只在前面四级全部失败后才跑，所以它慢一点没关系：
 * 它存在的意义是"能不能用"，而不是"有多快"。
 */

/** ZIP 中央目录里的一个条目。 */
interface ZipEntry {
  name: string;
  method: number;
  compressedSize: number;
  localHeaderOffset: number;
}

const EOCD_SIGNATURE = 0x06054b50;
const CENTRAL_SIGNATURE = 0x02014b50;
const LOCAL_SIGNATURE = 0x04034b50;

function viewOf(bytes: Uint8Array): DataView {
  return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}

/**
 * 从尾部找中央目录结束标记。
 *
 * 注释最长 65535 字节，所以只需要看最后 65557 字节——
 * 不必遍历整个文件（大文档上这个差别很明显）。
 */
function findEndOfCentralDirectory(view: DataView): number {
  const maxScan = Math.min(view.byteLength, 65557);
  for (let offset = maxScan - 4; offset >= 0; offset -= 1) {
    if (view.getUint32(offset, true) === EOCD_SIGNATURE) return offset;
  }
  return -1;
}

/** 解析中央目录，返回全部条目。损坏或截断时返回空数组，由调用方报"找不到条目"。 */
export function listZipEntries(bytes: Uint8Array): ZipEntry[] {
  if (bytes.byteLength < 22) return [];
  const view = viewOf(bytes);
  const eocd = findEndOfCentralDirectory(view);
  if (eocd < 0) return [];
  const count = view.getUint16(eocd + 10, true);
  let cursor = view.getUint32(eocd + 16, true);
  const entries: ZipEntry[] = [];
  for (let i = 0; i < count; i += 1) {
    if (cursor + 46 > view.byteLength) break;
    if (view.getUint32(cursor, true) !== CENTRAL_SIGNATURE) break;
    const method = view.getUint16(cursor + 10, true);
    const compressedSize = view.getUint32(cursor + 20, true);
    const nameLength = view.getUint16(cursor + 28, true);
    const extraLength = view.getUint16(cursor + 30, true);
    const commentLength = view.getUint16(cursor + 32, true);
    const localHeaderOffset = view.getUint32(cursor + 42, true);
    const nameBytes = bytes.subarray(cursor + 46, cursor + 46 + nameLength);
    const name = new TextDecoder().decode(nameBytes);
    entries.push({ name, method, compressedSize, localHeaderOffset });
    cursor += 46 + nameLength + extraLength + commentLength;
  }
  return entries;
}

/** 用浏览器/Node 都自带的 DecompressionStream 解 raw deflate。 */
async function inflateRaw(data: Uint8Array): Promise<Uint8Array> {
  /*
   * 复制一份到独立的 ArrayBuffer 再交给 Blob。
   * 直接传 subarray 会让 TS 把底层缓冲推断成 ArrayBufferLike（可能是 SharedArrayBuffer），
   * 而 BlobPart 只接受 ArrayBuffer——这是类型层面的限制，不是运行时问题，
   * 但复制一份也让这段代码对"原始字节被复用"免疫。
   */
  const copy = new Uint8Array(data.byteLength);
  copy.set(data);
  const stream = new Blob([copy]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  const buffer = await new Response(stream).arrayBuffer();
  return new Uint8Array(buffer);
}

/** 取出 ZIP 里指定名字的条目内容；不存在或解压失败返回 null。 */
export async function readZipEntry(bytes: Uint8Array, name: string): Promise<Uint8Array | null> {
  const entry = listZipEntries(bytes).find((candidate) => candidate.name === name);
  if (!entry) return null;
  const view = viewOf(bytes);
  const local = entry.localHeaderOffset;
  if (local + 30 > view.byteLength) return null;
  if (view.getUint32(local, true) !== LOCAL_SIGNATURE) return null;
  const nameLength = view.getUint16(local + 26, true);
  const extraLength = view.getUint16(local + 28, true);
  const start = local + 30 + nameLength + extraLength;
  const raw = bytes.subarray(start, start + entry.compressedSize);
  if (entry.method === 0) return raw;
  if (entry.method !== 8) return null;
  try {
    return await inflateRaw(raw);
  } catch {
    return null;
  }
}

/** 从 .docx 字节里取出正文 XML。 */
export async function readDocumentXmlFromDocx(bytes: Uint8Array): Promise<string | null> {
  const xml = await readZipEntry(bytes, "word/document.xml");
  if (!xml) return null;
  return new TextDecoder().decode(xml);
}

/** 单次传输的分片大小：Office.js 允许 0–4MB，取上限以减少往返。 */
const SLICE_SIZE = 4 * 1024 * 1024;

function base64ToBytes(base64: string): Uint8Array {
  const binary = atob(base64);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) out[i] = binary.charCodeAt(i);
  return out;
}

/**
 * 用 Common API 取整份 .docx。
 *
 * 注意 file.closeAsync 必须调用，否则 Office 会一直占着临时文件；
 * 失败路径也必须关，所以放在 finally 里。
 */
export async function readDocxBytes(): Promise<Uint8Array> {
  const file = await new Promise<Office.File>((resolve, reject) => {
    try {
      Office.context.document.getFileAsync(
        Office.FileType.Compressed,
        { sliceSize: SLICE_SIZE },
        (result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
          else reject(new Error(result.error?.message ?? "getFileAsync 失败"));
        },
      );
    } catch (error) {
      reject(error instanceof Error ? error : new Error(String(error)));
    }
  });

  try {
    const chunks: Uint8Array[] = [];
    for (let index = 0; index < file.sliceCount; index += 1) {
      const slice = await new Promise<string>((resolve, reject) => {
        file.getSliceAsync(index, (result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded) resolve(String(result.value.data ?? ""));
          else reject(new Error(result.error?.message ?? "getSliceAsync 失败"));
        });
      });
      chunks.push(base64ToBytes(slice));
    }
    const total = chunks.reduce((sum, chunk) => sum + chunk.byteLength, 0);
    const out = new Uint8Array(total);
    let offset = 0;
    for (const chunk of chunks) {
      out.set(chunk, offset);
      offset += chunk.byteLength;
    }
    return out;
  } finally {
    await new Promise<void>((resolve) => {
      try {
        file.closeAsync(() => resolve());
      } catch {
        resolve();
      }
    });
  }
}

/** 直接从 .docx 字节里取出正文 XML（供索引降级使用）。 */
export async function readMainDocumentXml(): Promise<string> {
  const bytes = await readDocxBytes();
  const xml = await readDocumentXmlFromDocx(bytes);
  if (xml === null) throw new Error("docx 里找不到 word/document.xml");
  return xml;
}

/** 解码 XML 实体。段落文本与表格文本共用，避免两处转义规则不一致。 */
function decodeXmlText(raw: string): string {
  return raw
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

/** 一个段落片段的解析结果。 */
function parseParagraphFragment(fragment: string): { styleId: string | null; text: string } {
  const styleId = /<w:pStyle w:val="([^"]+)"/.exec(fragment)?.[1] ?? null;
  const text = decodeXmlText(
    [...fragment.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)].map((part) => part[1] ?? "").join(""),
  );
  return { styleId, text };
}

/**
 * 从 OOXML 片段里按 <w:p> 切出段落。
 *
 * 与 `body.getOoxml()` 的输出、`word/document.xml` 的内容都兼容：
 * 两者都用同一个 `<w:p>` 结构，因此共用一份解析，避免两条路径产生不一致的锚点。
 */
export function paragraphsFromDocumentXml(xml: string): Array<{ styleId: string | null; text: string }> {
  return [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>|<w:p\/>/g)].map((match) => parseParagraphFragment(match[0]));
}

/** 从 XML 里能读到的结构统计。降级索引靠它把"未统计"变成真实数字。 */
export interface DocumentXmlAnalysis {
  paragraphs: Array<{ styleId: string | null; text: string }>;
  /** 表格：每张表一个节点，text 是该表全部单元格文字拼接（够搜索，不够逐格定位）。 */
  tables: Array<{ text: string; rowCount: number }>;
  /** 域：fldSimple 与 fldChar/instrText 两种写法都算。 */
  fields: string[];
  /** 书签名。 */
  bookmarks: string[];
  /** 分节数（w:sectPr 出现次数；正文至少一节）。 */
  sectionCount: number;
}

/**
 * 从 OOXML 里解析出段落之外的**结构信息**。
 *
 * 为什么需要：降级索引之前只有段落，于是"表格/域/书签/分节"一律是 0。
 * 而 0 会被模型读成"文档里没有表格"——它不会知道那是"这次没统计"。
 * 这些信息本来就在同一份 XML 里，多解析一次几乎没有成本。
 *
 * 边界（必须如实告知）：表格只给出整表文字与行数，给不出单元格坐标；
 * 域只给出代码文本，给不出域结果。需要精确数据仍要走 inspect_table / COM。
 */
export function analyzeDocumentXml(xml: string): DocumentXmlAnalysis {
  const paragraphs = paragraphsFromDocumentXml(xml);

  const tables = [...xml.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>/g)].map((match) => {
    const fragment = match[0];
    const text = decodeXmlText(
      [...fragment.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)].map((part) => part[1] ?? "").join(" "),
    ).replace(/\s+/g, " ").trim();
    const rowCount = (fragment.match(/<w:tr[ >]/g) ?? []).length;
    return { text, rowCount };
  });

  const fields: string[] = [];
  for (const match of xml.matchAll(/<w:fldSimple[^>]*w:instr="([^"]*)"/g)) fields.push(decodeXmlText(match[1] ?? ""));
  for (const match of xml.matchAll(/<w:instrText[^>]*>([\s\S]*?)<\/w:instrText>/g)) fields.push(decodeXmlText(match[1] ?? ""));

  const bookmarks: string[] = [];
  for (const match of xml.matchAll(/<w:bookmarkStart[^>]*w:name="([^"]*)"/g)) {
    const name = decodeXmlText(match[1] ?? "");
    // _GoBack 之类是 Word 自己插的内部书签，对用户没有意义。
    if (name.length > 0 && !name.startsWith("_")) bookmarks.push(name);
  }

  /*
   * 正文末尾一定有一个 w:sectPr；段落级 w:pPr/w:sectPr 表示分节符。
   *
   * 必须同时匹配自闭合形式 <w:sectPr/>：Word 在"没有页面设置覆盖"时
   * 就是这么写的，而漏掉它会让分节数少算一节。
   */
  const sectionCount = Math.max(1, (xml.match(/<w:sectPr[\s/>]/g) ?? []).length);

  return { paragraphs, tables, fields, bookmarks, sectionCount };
}
