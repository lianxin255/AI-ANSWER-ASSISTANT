// OpenAI 兼容的模拟 AI：只实现 /chat/completions。
// 按 prompt 内容区分「分析页面结构」和「回答题目」两类请求：
//   分析结果由用例给字面量对象；答题结果按用例给的队列依次返回。
import http from "node:http";
import { note } from "./harness.mjs";

const ANALYZE_MARKER = "识别所有题目的结构";

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function readBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    req.on("data", (chunk) => chunks.push(chunk));
    req.on("end", () => resolve(Buffer.concat(chunks).toString("utf8")));
    req.on("error", reject);
  });
}

function send(res, status, payload) {
  const body = JSON.stringify(payload);
  res.writeHead(status, { "Content-Type": "application/json", "Content-Length": Buffer.byteLength(body) });
  res.end(body);
}

/** 从答题 prompt 里取出「题目：」这一行（断言「这次请求问的是哪道题」用） */
export function questionOf(request) {
  const match = (request.prompt || "").match(/题目：([^\n]*)/);
  return match ? match[1].trim() : "";
}

export async function startMockAi() {
  const state = { analyze: null, answers: [], delayMs: 0, failNext: false };
  const requests = [];

  async function handle(req, res) {
    const body = await readBody(req);
    const payload = JSON.parse(body || "{}");
    const messages = Array.isArray(payload.messages) ? payload.messages : [];
    const system = messages.find((m) => m.role === "system")?.content || "";
    const user = [...messages].reverse().find((m) => m.role === "user")?.content || "";

    const kind = system.includes("结构分析") || user.includes(ANALYZE_MARKER) ? "analyze" : "answer";
    requests.push({
      kind,
      model: payload.model,
      auth: req.headers.authorization || "",
      prompt: user,
    });

    if (kind === "analyze") {
      note(`模拟 AI 收到分析请求（model=${payload.model}）`);
    } else {
      note(`模拟 AI 收到第 ${requests.filter((r) => r.kind === "answer").length} 个答题请求：${questionOf(requests.at(-1))}`);
    }

    if (kind === "analyze" && !state.analyze) {
      note("模拟 AI 拒绝了分析请求：用例没有设置分析结果");
      return send(res, 500, { error: { message: "用例没有设置分析结果" } });
    }
    if (kind === "answer" && state.failNext) {
      state.failNext = false;
      note("模拟 AI 按要求让这一次答题请求失败");
      return send(res, 500, { error: { message: "用例要求这次失败" } });
    }

    let item = null;
    if (kind === "answer") {
      item = state.answers.shift() || null;
      await sleep(state.delayMs + ((item && item.delayMs) || 0));
      if (!item || item.fail) {
        const reason = item && item.fail ? "用例要求这一题失败" : "答题队列已用完";
        note(`模拟 AI 拒绝了答题请求：${reason}`);
        return send(res, 500, { error: { message: reason } });
      }
    }

    const content = JSON.stringify(kind === "analyze" ? state.analyze : item);
    send(res, 200, {
      id: "chatcmpl-mock",
      object: "chat.completion",
      created: Math.floor(Date.now() / 1000),
      model: payload.model,
      choices: [{ index: 0, message: { role: "assistant", content }, finish_reason: "stop" }],
      usage: { prompt_tokens: 1, completion_tokens: 1, total_tokens: 2 },
    });
  }

  const server = http.createServer((req, res) => {
    handle(req, res).catch((error) => {
      note(`模拟 AI 处理请求出错：${error.message}`);
      send(res, 400, { error: { message: error.message } });
    });
  });
  await new Promise((resolve) => server.listen(0, "127.0.0.1", resolve));
  const { port } = server.address();

  return {
    url: `http://127.0.0.1:${port}/v1`,
    requests,

    /** 分析页面结构时「模型」返回的内容（字面量对象） */
    setAnalyze(result) {
      state.analyze = result;
    },

    /** 答题结果队列，按答题请求的先后依次取用。
     *  每项是手写的答案对象；额外可用 delayMs（这一次请求的延迟）和 fail（让这次请求报错）。 */
    setAnswers(list) {
      state.answers = [...list];
    },

    /** 之后每次答题请求都延迟多少毫秒 */
    setDelay(ms) {
      state.delayMs = ms;
    },

    /** 下一次答题请求返回错误 */
    failNextAnswer() {
      state.failNext = true;
    },

    async close() {
      server.closeAllConnections();
      await new Promise((resolve) => server.close(resolve));
    },
  };
}
