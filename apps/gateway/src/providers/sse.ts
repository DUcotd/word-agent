/**
 * 最小 SSE 解析器（纯逻辑，无 I/O）。
 *
 * 为什么自己写：上游可能一次发送多条 data 行、也可能把一条 JSON 拆在多个 chunk 里，
 * 直接对 chunk 做 split("\n") 会在边界处丢事件；这里按 SSE 规范以空行分隔事件。
 */

/**
 * 把字节流切分成 SSE 事件，逐个产出 data 字段（多行用 \n 连接）。
 * 同时接受同步与异步可迭代对象：上游流是异步的，测试与重放通常是数组。
 */
export async function* parseSseData(
  source: AsyncIterable<Uint8Array | string> | Iterable<Uint8Array | string>,
): AsyncGenerator<string, void, undefined> {
  const decoder = new TextDecoder();
  let buffer = "";
  let dataLines: string[] = [];

  const flushEvent = function* (): Generator<string> {
    if (dataLines.length === 0) return;
    const payload = dataLines.join("\n");
    dataLines = [];
    yield payload;
  };

  for await (const chunk of source) {
    buffer += typeof chunk === "string" ? chunk : decoder.decode(chunk, { stream: true });
    let index = buffer.search(/\r\n|\n|\r/);
    while (index >= 0) {
      const line = buffer.slice(0, index);
      const separatorLength = buffer.startsWith("\r\n", index) ? 2 : 1;
      buffer = buffer.slice(index + separatorLength);
      if (line === "") {
        yield* flushEvent();
      } else if (!line.startsWith(":")) {
        const colon = line.indexOf(":");
        const field = colon === -1 ? line : line.slice(0, colon);
        let value = colon === -1 ? "" : line.slice(colon + 1);
        if (value.startsWith(" ")) value = value.slice(1);
        if (field === "data") dataLines.push(value);
      }
      index = buffer.search(/\r\n|\n|\r/);
    }
  }
  // 上游没有以空行收尾时，最后一段仍是有效事件。
  buffer += decoder.decode();
  if (buffer.length > 0) {
    const line = buffer.replace(/\r$/, "");
    if (line.startsWith("data:")) dataLines.push(line.slice(5).replace(/^ /, ""));
  }
  yield* flushEvent();
}
