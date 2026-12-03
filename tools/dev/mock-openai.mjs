#!/usr/bin/env node
/**
 * 最小 OpenAI 兼容 mock 上游，用于验证 Gateway → 上游 的完整链路。
 *
 * 为什么需要它：验证聊天链路不需要真实 API Key，但也不能只测 gateway 内部函数——
 * 必须真的走一遍 HTTP + SSE，才能确认"用户按文档操作能否跑通"。
 * 这个 mock 只回固定的流式文本，不涉及任何真实模型。
 */
import { createServer } from "node:http";

const port = Number(process.argv[2] ?? 5799);

const server = createServer((req, res) => {
  if (req.method === "GET" && req.url === "/v1/models") {
    res.writeHead(200, { "Content-Type": "application/json" });
    res.end(JSON.stringify({ object: "list", data: [{ id: "mock-model", object: "model" }] }));
    return;
  }

  if (req.method === "POST" && req.url === "/v1/chat/completions") {
    let body = "";
    req.on("data", (c) => (body += c));
    req.on("end", () => {
      res.writeHead(200, {
        "Content-Type": "text/event-stream",
        "Cache-Control": "no-cache",
        Connection: "keep-alive",
      });
      const send = (obj) => res.write(`data: ${JSON.stringify(obj)}\n\n`);
      const id = "chatcmpl-mock";
      const model = "mock-model";
      for (const piece of ["你好", "，", "这是", "mock", " 上游的", "流式", "回复。"]) {
        send({ id, object: "chat.completion.chunk", model, choices: [{ index: 0, delta: { content: piece }, finish_reason: null }] });
      }
      send({ id, object: "chat.completion.chunk", model, choices: [{ index: 0, delta: {}, finish_reason: "stop" }] });
      res.write("data: [DONE]\n\n");
      res.end();
    });
    return;
  }

  res.writeHead(404).end();
});

server.listen(port, "127.0.0.1", () => console.log("mock upstream on " + port));
