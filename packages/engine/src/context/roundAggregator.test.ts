import { describe, expect, it } from "vitest";
import { RoundAggregator, toGatewayTools } from "./roundAggregator.js";

/**
 * 这组测试守的是"工具调用参数分片拼接"这个最容易出错的地方：
 * OpenAI 兼容协议的 arguments 是按 delta 一片片到的，
 * 任何"整段替换"的实现都会得到残缺 JSON，导致工具调用全部失败。
 */

const base = { requestId: "r1" };

describe("RoundAggregator", () => {
  it("累积文本增量", () => {
    const agg = new RoundAggregator();
    agg.accept({ ...base, type: "delta", text: "你好" });
    agg.accept({ ...base, type: "delta", text: "世界" });
    expect(agg.finish().text).toBe("你好世界");
  });

  it("拼接同一工具调用的参数分片", () => {
    const agg = new RoundAggregator();
    agg.accept({ ...base, type: "tool-call", call: { id: "c1", name: "format_text", arguments: '{"anchorIds":' } });
    agg.accept({ ...base, type: "tool-call", call: { id: "c1", name: "", arguments: '["p_1"],' } });
    agg.accept({ ...base, type: "tool-call", call: { id: "c1", name: "", arguments: '"format":{"bold":true}}' } });

    const result = agg.finish();
    expect(result.toolCalls).toHaveLength(1);
    expect(result.toolCalls[0]!.name).toBe("format_text");
    expect(JSON.parse(result.toolCalls[0]!.arguments)).toEqual({ anchorIds: ["p_1"], format: { bold: true } });
  });

  it("区分同一轮内的多个工具调用", () => {
    const agg = new RoundAggregator();
    agg.accept({ ...base, type: "tool-call", call: { id: "c1", name: "get_document_info", arguments: "{}" } });
    agg.accept({ ...base, type: "tool-call", call: { id: "c2", name: "search_text", arguments: '{"query":"引言"}' } });

    const result = agg.finish();
    expect(result.toolCalls).toHaveLength(2);
    expect(result.toolCalls.map((c) => c.name)).toEqual(["get_document_info", "search_text"]);
  });

  it("忽略没有名字的调用", () => {
    const agg = new RoundAggregator();
    agg.accept({ ...base, type: "tool-call", call: { id: "c1", name: "", arguments: "{}" } });
    expect(agg.finish().toolCalls).toHaveLength(0);
  });

  it("记录结束原因", () => {
    const agg = new RoundAggregator();
    agg.accept({ ...base, type: "done", finishReason: "tool_calls" });
    expect(agg.finish().finishReason).toBe("tool_calls");
  });

  it("没有工具调用时返回空数组而不是 undefined", () => {
    const agg = new RoundAggregator();
    agg.accept({ ...base, type: "delta", text: "纯文本回复" });
    const result = agg.finish();
    expect(result.toolCalls).toEqual([]);
    expect(result.text).toBe("纯文本回复");
  });
});

describe("toGatewayTools", () => {
  it("把 inputSchema 映射为 parameters", () => {
    const tools = toGatewayTools([{ name: "t", description: "d", inputSchema: { type: "object" } }]);
    expect(tools).toEqual([{ name: "t", description: "d", parameters: { type: "object" } }]);
  });
});
