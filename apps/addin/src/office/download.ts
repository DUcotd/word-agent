/**
 * 把二进制数据交给浏览器下载。
 *
 * 为什么不用 data URL：导出的 PDF 动辄几十 MB，转 base64 会让内存翻三倍，
 * 且部分 WebView2 版本对超长 data URL 直接失败。Blob + objectURL 是稳妥做法。
 *
 * 任务窗格是 WebView2，会走系统下载流程（默认落到用户的下载目录）。
 */

/** 触发下载。返回是否成功（失败通常是因为浏览器拦截或内存不足）。 */
export function downloadBytes(data: Uint8Array, fileName: string, mimeType: string): boolean {
  try {
    // 复制到独立的 ArrayBuffer：某些 WebView2 版本不接受带 offset 的视图。
    const buffer = data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength) as ArrayBuffer;
    const blob = new Blob([buffer], { type: mimeType });
    const url = URL.createObjectURL(blob);

    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = fileName;
    anchor.rel = "noopener";
    anchor.style.display = "none";
    document.body.appendChild(anchor);
    anchor.click();
    document.body.removeChild(anchor);

    // 延迟释放：立刻 revoke 会让部分浏览器的下载中断。
    setTimeout(() => URL.revokeObjectURL(url), 60_000);
    return true;
  } catch {
    return false;
  }
}

/**
 * Uint8Array → base64。
 *
 * 为什么不用 btoa(String.fromCharCode(...bytes))：展开运算符会把整个数组
 * 推进调用栈，几十 MB 的 PDF 直接 RangeError: Maximum call stack size exceeded。
 * 这里分块处理，每块 0x8000 字节（远低于任何引擎的参数上限）。
 *
 * 也不用 FileReader：它是异步的，而调用方（PDF 分析）需要同步拿到字符串
 * 才能构造请求体，异步化只会让调用链多一层无意义的 Promise。
 */
export function bytesToBase64(data: Uint8Array): string {
  const CHUNK = 0x8000;
  let binary = "";
  for (let offset = 0; offset < data.length; offset += CHUNK) {
    const slice = data.subarray(offset, offset + CHUNK);
    binary += String.fromCharCode.apply(null, slice as unknown as number[]);
  }
  return btoa(binary);
}

/**
 * base64 → Uint8Array。
 *
 * 与 bytesToBase64 配对：快照走 HTTP 传输，两端都要能互转。
 * 同样不用 atob + 展开运算符，避免大文件爆栈。
 */
export function base64ToBytes(input: string): Uint8Array {
  const binary = atob(input);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) out[i] = binary.charCodeAt(i);
  return out;
}

/** 触发文本下载（例如诊断报告 JSON）。 */
export function downloadText(text: string, fileName: string, mimeType = "application/json"): boolean {
  return downloadBytes(new TextEncoder().encode(text), fileName, mimeType);
}
